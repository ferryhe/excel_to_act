import hashlib
import json
from pathlib import Path
import runpy
import subprocess
import sys
from types import SimpleNamespace

import pytest

from excel_to_act.steps import batch_probe, calculation_batch
from test_calculation_parallel import _write_standalone


_PERFORMANCE_SCRIPTS = (Path(__file__).resolve().parents[1] / ".agents" / "skills"
                        / "excel-model-performance" / "scripts")


def _probe(monkeypatch, tmp_path, workers, model, requests):
    source, destination = tmp_path / "requests.json", tmp_path / "results.json"
    source.write_text(json.dumps(requests), encoding="utf-8")
    with monkeypatch.context() as patch:
        patch.setitem(sys.modules, "model", model)
        patch.setattr(sys, "path", sys.path[:])
        patch.setattr(sys, "argv", ["batch_probe.py", str(tmp_path), str(source),
                                     str(destination), str(workers)])
        batch_probe.main()
    return json.loads(destination.read_bytes())


def _requests(count):
    return [dict(case_id=str(i), inputs={}, external_data={}) for i in range(count)]


def _row(cell_count):
    return dict(status="pass", targets={"Output": 42}, formula_count=cell_count,
                cells={f"A{i}": i for i in range(cell_count)})


@pytest.mark.parametrize("workers,api_ms,scope", [
    (0, 6, "serial_api_cumulative"), (1, 5, "batch_api"), (2, 5, "batch_api"),
])
def test_probe_times_only_model_api(monkeypatch, tmp_path, workers, api_ms, scope):
    requests, row = _requests(3), _row(1)
    digest, write_text = batch_probe._digest, Path.write_text

    def run(digest_ms):
        elapsed = 0

        def delay(ms, result):
            nonlocal elapsed
            elapsed += ms
            return result

        def batch(rows, *, include_cells, workers, stats):
            assert include_cells and workers > 0
            return delay(5, [dict(case_id=q["case_id"], **row) for q in rows])

        def write(path, *args, **kwargs):
            result = write_text(path, *args, **kwargs)
            return delay(11, result) if path.name == "results.json" else result

        with monkeypatch.context() as patch:
            patch.setattr(batch_probe, "time", SimpleNamespace(perf_counter=lambda: elapsed / 1000))
            patch.setattr(batch_probe, "_digest", lambda item: delay(digest_ms, digest(item)))
            patch.setattr(Path, "write_text", write)
            model = SimpleNamespace(run_model=lambda *_: delay(2, row), run_batch=batch)
            result = _probe(patch, tmp_path, workers, model, requests)
        return result, elapsed

    first, start_to_file = run(0)
    second, delayed_to_file = run(100)
    assert [first["seconds"], second["seconds"]] == pytest.approx([api_ms / 1000] * 2)
    assert start_to_file == api_ms + 11
    assert delayed_to_file == start_to_file + 300
    assert first["timer_scope"] == second["timer_scope"] == scope
    assert first["hashes"] == second["hashes"]


def test_probe_streams_large_serial_results(monkeypatch, tmp_path):
    requests, row = _requests(12), _row(10_000)
    calls = summaries = 0
    digest = batch_probe._digest

    def serial(*_):
        nonlocal calls
        assert calls == summaries
        calls += 1
        return row

    def summarize(item):
        nonlocal summaries
        summaries += 1
        return digest(item)

    def batch(rows, **_):
        return [dict(case_id=q["case_id"], **row) for q in rows]

    monkeypatch.setattr(batch_probe, "_digest", summarize)
    model = SimpleNamespace(run_model=serial, run_batch=batch)
    serial_result = _probe(monkeypatch, tmp_path, 0, model, requests)
    assert calls == summaries == 12
    batch_result = _probe(monkeypatch, tmp_path, 1, model, requests)
    assert serial_result["hashes"] == batch_result["hashes"]
    assert serial_result["outputs"] == batch_result["outputs"] == 12


@pytest.mark.parametrize("alter", ["missing", "reordered", "targets", "cells"])
def test_probe_rejects_an_incomplete_case(monkeypatch, tmp_path, alter):
    requests = _requests(3)

    def batch(rows, **_):
        cases = [dict(case_id=q["case_id"], **_row(1)) for q in rows]
        if alter == "missing":
            return cases[:-1]
        if alter == "reordered":
            return cases[::-1]
        cases[-1][alter] = {}
        return cases

    with pytest.raises(ValueError, match="shorter|Incomplete or reordered"):
        _probe(monkeypatch, tmp_path, 1, SimpleNamespace(run_batch=batch), requests)
    assert not (tmp_path / "results.json").exists()


def test_generated_model_probe_runs_in_isolated_python(tmp_path, monkeypatch):
    folder = tmp_path / "bundle"
    folder.mkdir()
    requests = _write_standalone(folder, compact=True)
    requests.pop()  # Last fixture runs a failing driver.
    source = tmp_path / "requests.json"
    source.write_text(json.dumps(requests), encoding="utf-8")

    poison = tmp_path / "env"
    poison.mkdir()
    (poison / "subprocess.py").write_text("raise AssertionError('PYTHONPATH leaked')", encoding="utf-8")
    monkeypatch.setenv("PYTHONPATH", str(poison))
    run = calculation_batch.subprocess.run

    def isolated(command, **kwargs):
        assert command[1:4] == ["-I", "-B", "-S"]
        return run(command, **kwargs)

    monkeypatch.setattr(calculation_batch, "subprocess", SimpleNamespace(run=isolated))
    serial, one, two = [calculation_batch._invoke(folder, source, workers) for workers in (0, 1, 2)]
    assert serial["hashes"] == one["hashes"] == two["hashes"]
    assert serial["outputs"] == one["outputs"] == two["outputs"] == len(requests)
    assert serial["timer_scope"] == "serial_api_cumulative"
    assert one["timer_scope"] == two["timer_scope"] == "batch_api"


def test_cold_benchmark_excludes_teardown_after_writing_outputs(tmp_path, monkeypatch):
    benchmark = runpy.run_path(str(_PERFORMANCE_SCRIPTS / "benchmark.py"))["main"]
    folder = tmp_path / "bundle"
    folder.mkdir()
    (folder / "model.py").touch()
    (folder / "manifest.json").write_text('{"scope":"exploratory","files":{}}', encoding="utf-8")
    source, output = tmp_path / "requests.json", tmp_path / "cold"
    source.write_text(json.dumps(_requests(3)), encoding="utf-8")
    script = str(_PERFORMANCE_SCRIPTS / "benchmark.py")
    args = [script, str(folder), str(source), str(output), "--mode", "batch", "--workers", "2", "--cold"]
    now = 10.0
    write_text = Path.write_text

    def write(path, *args, **kwargs):
        nonlocal now
        result = write_text(path, *args, **kwargs)
        if path.name == "timing.json":
            now += 0.125
        return result

    def batch(requests, **_):
        nonlocal now
        now += 0.05
        return [dict(case_id=q["case_id"], **_row(1)) for q in requests]

    def child(command, *, check):
        nonlocal now
        assert check and command[1:5] == ["-I", "-B", "-S", script]
        now += 0.025
        with monkeypatch.context() as patch:
            patch.setattr(sys, "argv", command[4:])
            patch.setattr(sys, "path", sys.path[:])
            patch.setitem(sys.modules, "model", SimpleNamespace(run_batch=batch))
            benchmark()
        now += 0.4

    monkeypatch.setattr(sys, "argv", args)
    monkeypatch.setattr(sys, "orig_argv", [sys.executable, "-I", "-B", "-S", *args])
    monkeypatch.setitem(benchmark.__globals__, "time", SimpleNamespace(perf_counter=lambda: now))
    monkeypatch.setitem(benchmark.__globals__, "subprocess", SimpleNamespace(run=child))
    monkeypatch.setattr(Path, "write_text", write)
    benchmark()

    result = json.loads((output / "cold_timing.json").read_bytes())
    assert result["timer_scope"] == "process_end_to_end"
    assert result["seconds"] == pytest.approx(0.2)
    assert now == pytest.approx(10.6)
    assert json.loads((output / "timing.json").read_bytes())["model_manifest_sha256"] is None
    assert {path.name for path in output.iterdir()} == {"cold_timing.json", "results.json", "timing.json"}


def test_benchmark_records_and_compares_full_replay(tmp_path):
    folder = tmp_path / "bundle"
    folder.mkdir()
    requests = _write_standalone(folder, compact=True)
    requests.pop()
    source = tmp_path / "request.json"
    source.write_text(json.dumps(requests), encoding="utf-8")
    compare = runpy.run_path(str(_PERFORMANCE_SCRIPTS / "compare_runs.py"))["compare"]

    def run(name, mode, workers, *options):
        output = tmp_path / name
        subprocess.run([sys.executable, "-I", "-B", "-S", str(_PERFORMANCE_SCRIPTS / "benchmark.py"),
                        str(folder), str(source), str(output), "--mode", mode, "--workers", str(workers),
                        *options], check=True, timeout=60)
        return output, json.loads((output / "timing.json").read_bytes())

    serial, single = run("serial", "single", 1)
    one, batch_one = run("one", "batch", 1)
    two, batch_two = run("two", "batch", 2)
    compact, compact_timing = run("compact", "compact", 1, "--repeat", "1")
    cold, cold_api = run("cold", "batch", 2, "--cold")
    cold_time = json.loads((cold / "cold_timing.json").read_bytes())
    assert cold_time["timer_scope"] == "process_end_to_end"
    assert cold_time["seconds"] > cold_api["first_seconds"] and len(cold_api["seconds"]) == 1
    assert compact_timing["timer_scope"] == "batch_api" and compact_timing["evidence_level"] == "compact"
    assert single["timer_scope"] == "serial_api_cumulative"
    assert batch_one["timer_scope"] == batch_two["timer_scope"] == "batch_api"
    assert single["results_sha256"] == batch_one["results_sha256"] == batch_two["results_sha256"]
    assert single["results_sha256"] == cold_api["results_sha256"]
    assert single["model_manifest_sha256"] == hashlib.sha256((folder / "model_manifest.json").read_bytes()).hexdigest()
    assert single["inputs_sha256"] == hashlib.sha256(source.read_bytes()).hexdigest()
    assert batch_two["first_seconds"] == batch_two["seconds"][0]
    assert len(batch_two["seconds"]) == len(batch_two["sample_stats"]) == 6
    assert batch_two["warm_range"] == [min(batch_two["seconds"][1:]), max(batch_two["seconds"][1:])]
    assert batch_two["sample_stats"][0]["request_reuses"] == 0
    assert all(sample["workers_used"] == 1 for sample in batch_one["sample_stats"])
    assert all(1 <= sample["workers_used"] <= 2 for sample in batch_two["sample_stats"])
    assert compare(serial, one)["comparison"] == "serial_api_cumulative_vs_batch_api"
    assert compare(one, two)["comparison"] == "batch_api_vs_batch_api"
    assert compare(serial, two)["warm_speedup"] == single["warm_median"] / batch_two["warm_median"]
    assert not compare(serial, compact)["timing_comparable"]
    assert not compare(serial, cold)["timing_comparable"]

    metadata_path = two / "timing.json"
    for fields in ({"timer_scope": None}, {"timer_scope": "process_end_to_end"},
                   {"model_manifest_sha256": "other"}, {"model_sha256": "other"},
                   {"environment": {"machine": "another-host"}}, {"seconds": batch_two["seconds"][:-1]},
                   {"sample_stats": []}, {"inputs_bytes": batch_two["inputs_bytes"] + 1},
                   {"seconds": [0] * 6}, {"results_sha256": "other"}):
        metadata_path.write_text(json.dumps({**batch_two, **fields}), encoding="utf-8")
        result = compare(serial, two)
        assert not result["timing_comparable"] and "warm_speedup" not in result
    metadata_path.write_text(json.dumps(batch_two), encoding="utf-8")

    legacy = {k: v for k, v in single.items() if k not in {"timer_scope", "evidence_level"}}
    (serial / "timing.json").write_text(json.dumps(legacy), encoding="utf-8")
    assert not compare(serial, two)["timing_comparable"]
    (serial / "timing.json").write_text(json.dumps(single), encoding="utf-8")

    results_path = two / "results.json"
    altered = json.loads(results_path.read_bytes())
    altered[-1]["targets"]["Answer"] += 1
    results_path.write_text(json.dumps(altered), encoding="utf-8")
    with pytest.raises(ValueError, match="Result drift"):
        compare(serial, two)
