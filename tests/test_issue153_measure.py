import json
import subprocess
import sys

import pytest

from excel_to_act.steps.step4.selector_hybrid import write_selector_hybrid
from excel_to_act.steps.step4.selector_model import write_selector_model
from tools.research.issue153 import measure
from tools.research.issue153.fixtures import b_reference, prepare
from tools.research.issue153.measure import run, verify
from tools.research.issue153.protocol import Difference, file_sha, json_line, read_rows, write_rows


def test_actual_public_entrypoints_and_timing_records(tmp_path):
    fixtures = tmp_path / "fixtures"
    prepare(fixtures)
    for case in ("A", "B", "C"):
        output = tmp_path / case
        report = run(fixtures, case, output)
        assert report["qualified"]
        assert report["cold"]["candidate"]["count"] == 6
        assert report["resident"]["baseline"]["repeat_count"] == 5
        assert report["resident"]["candidate"]["repeat_count"] == 5
        assert report["checks"]["baseline"]["cold-1"]["checked"] == {"A": 6264, "B": 150, "C": 20}[case]
        assert report["checks"]["candidate"]["cold-2"]["method"] == "verified_shard_digest"
        cold = output / "cold-baseline-1/1.jsonl"
        assert cold.read_bytes().strip()
        assert verify(fixtures, case, output)["qualified"]
        if case == "B":
            rounds = output / "cold.jsonl"
            original = rounds.read_bytes()
            observations = [json.loads(line) for line in original.splitlines()]
            observations[1]["execution"]["processes"] = 4
            rounds.write_text("".join(json.dumps(row) + "\n" for row in observations), encoding="utf-8")
            forged = verify(fixtures, case, output)
            assert not forged["qualified"]
            assert forged["first_difference"]["field"] == "raw receipt execution"
            rounds.write_bytes(original)
            receipt = output / "cold-baseline-1/process.json"
            original = receipt.read_bytes()
            boot = json.loads(original)
            start, end = boot["interval"]
            for window in ([float("nan"), end], [end, start]):
                boot["interval"] = window
                receipt.write_text(json.dumps(boot), encoding="utf-8")
                invalid = verify(fixtures, case, output)
                assert invalid["record"] == ["baseline", "cold", 1]
                assert invalid["first_difference"]["field"] == "cold process interval"
            receipt.write_bytes(original)
            resident_api = output / "resident-baseline/api.jsonl"
            saved = resident_api.read_bytes()
            api = list(read_rows(resident_api))
            start, end = api[0]["interval"]
            process_start = json.loads((output / "resident-baseline/process.json").read_bytes())["interval"][0]
            for window in ([float("nan"), end], [start, start], [process_start - 1, end]):
                api[0]["interval"] = window
                resident_api.write_text("".join(json.dumps(row) + "\n" for row in api), encoding="utf-8")
                invalid = verify(fixtures, case, output)
                assert invalid["record"] == ["baseline", "resident", 1]
                assert invalid["first_difference"]["field"] == "resident API interval"
            api[0]["interval"] = [start, end]
            api[0]["phase_ns"]["api"] = int((end - start + 1) * 1e9)
            resident_api.write_bytes(b"".join(map(json_line, api)))
            invalid = verify(fixtures, case, output)
            assert invalid["record"] == ["baseline", "resident", 1]
            assert invalid["first_difference"]["field"] == "resident API time"
            resident_api.write_bytes(saved)
            assert report["resident"]["baseline"]["first_seconds"] == next(
                read_rows(resident_api))["phase_ns"]["api"] / 1e9
            assert "file reads" in report["scopes"]["output_read_and_digest_seconds"]
        if case == "A":
            assert next(read_rows(output / "cold.jsonl"))["counts"]["failures"] == 0
        lines = cold.read_bytes().splitlines(keepends=True)
        cold.write_bytes(b"".join([lines[1], lines[0], *lines[2:]]))
        failed = verify(fixtures, case, output)
        assert not failed["qualified"]
        assert failed["first_difference"]["position"] >= 1


@pytest.fixture(scope="module")
def generated_fixtures(tmp_path_factory):
    root = tmp_path_factory.mktemp("issue153_r1") / "source"
    prepare(root)
    return root


@pytest.mark.parametrize("backend", ["selector_hybrid", "selector_python"])
def test_real_selector_artifact_rejects_equal_value_targets_out_of_order(generated_fixtures, tmp_path, backend):
    from shutil import copytree

    fixtures = tmp_path / "fixture"
    copytree(generated_fixtures, fixtures)
    manifest_path = fixtures / "manifest.json"
    manifest = json.loads(manifest_path.read_bytes())
    case = manifest["B"]
    order = case["contract"]["targets"][:]
    index = order.index("Results!W12")
    order[index], order[index + 1] = order[index + 1], order[index]
    selectors = [1, 3, 4, 7, 9, 1]
    assert all(b_reference(n)[index] == b_reference(n)[index + 1] for n in selectors)
    folder = fixtures / "B"
    wrong = folder / "wrong"
    args = (case["contract"]["selector"], order, 1, 9)
    if backend == "selector_hybrid":
        write_selector_hybrid(folder / "source.xlsx", wrong, *args)
        entry = "wrong/batch.py"
    else:
        wrong.mkdir()
        write_selector_model(folder / "source.xlsx", wrong / "selector.py", *args)
        entry = "wrong/selector.py"
    case["adapters"][backend].update(entry=entry, files={
        path.relative_to(folder).as_posix(): file_sha(path) for path in sorted(wrong.iterdir())})
    manifest_path.write_bytes(json_line(manifest))
    destination = tmp_path / "run"
    with pytest.raises(Difference) as failure:
        run(fixtures, "B", destination)
    assert failure.value.detail["field"] == f"{backend} target column {index + 1}"
    assert failure.value.detail["expected"] == "Results!W12"
    assert failure.value.detail["actual"] == "Results!X12"
    assert not destination.exists()


@pytest.mark.parametrize(("order", "status"), [
    ([9, 1, 7, 4, 5, 6, 3, 8, 2], "full"),
    ([9, 9, 7, 4, 5, 6, 3, 8, 2], "sample_only"),
    ([9, 7, 1], "sample_only"),
])
def test_coverage_retains_actual_checked_scope_in_cli(
        generated_fixtures, tmp_path, order, status):
    from shutil import copytree

    fixtures = tmp_path / "fixture"
    copytree(generated_fixtures, fixtures)
    manifest_path = fixtures / "manifest.json"
    manifest = json.loads(manifest_path.read_bytes())
    folder = fixtures / "B"
    write_rows(folder / "new-requests.jsonl", order)
    write_rows(folder / "new-reference.jsonl", (b_reference(n) for n in order))
    for field in ("requests", "reference"):
        manifest["B"][field].update(path=f"new-{field}.jsonl",
                                    sha256=file_sha(folder / f"new-{field}.jsonl"))
    manifest_path.write_bytes(json_line(manifest))
    destination = tmp_path / "run"
    report = run(fixtures, "B", destination)
    assert report["qualified"]
    expected = {"status": status, "verified_rows_per_round": len(order),
                "verified_metrics_per_round": len(order) * 25, "declared_full_rows": 9,
                "declared_full_metrics": 225, "full_scale_verified": status == "full"}
    assert report["coverage"] == expected
    assert json.loads((destination / "report.json").read_bytes())["coverage"] == expected
    cli = subprocess.run([sys.executable, "-B", "-m", "tools.research.issue153.measure", "verify",
                          str(fixtures), "B", str(destination)], capture_output=True, check=True)
    assert json.loads(cli.stdout)["coverage"] == expected


def test_actual_cold_launch_groups_cannot_pass_as_alternating(generated_fixtures, tmp_path, monkeypatch):
    execute = measure._execute
    grouped = {}

    def execute_grouped(folder, manifest, backend, mode, out, repeats, cpu_ids, timeout):
        if repeats != 1:
            return execute(folder, manifest, backend, mode, out, repeats, cpu_ids, timeout)
        if not grouped:
            for side, adapter in zip(("baseline", "candidate"), measure.DEFAULTS["B"], strict=True):
                for round_no in range(1, 7):
                    name = f"cold-{side}-{round_no}"
                    grouped[name] = execute(folder, manifest, adapter, mode, out.parent / name,
                                            repeats, cpu_ids, timeout)
        return grouped[out.name]

    monkeypatch.setattr(measure, "_execute", execute_grouped)
    output = tmp_path / "grouped"
    report = run(generated_fixtures, "B", output, cpu_ids=measure._affinity()[0][:1])
    assert grouped["cold-baseline-6"][0]["interval"][1] <= grouped["cold-candidate-1"][0]["interval"][0]
    assert not report["qualified"]
    assert report["record"] == ["baseline", "cold", 2]
    assert report["first_difference"]["field"] == "cold process order"


def test_require_device_keeps_failed_round_evidence(generated_fixtures, tmp_path, monkeypatch):
    monkeypatch.setenv("CUDA_VISIBLE_DEVICES", "-1")
    output = tmp_path / "required"
    report = run(generated_fixtures, "B", output, mode="require-device", device_budget="RTX 5080")
    assert not report["qualified"]
    assert report["record"] == ["candidate", "cold", 1]
    assert report["failure"]["backend"] == "selector_hybrid"
    assert report["failure"]["reason"] == "cuda_unavailable"
    raw = list(read_rows(output / "cold.jsonl"))[1]
    execution = raw["execution"]
    assert execution["requested"] == "require-device"
    assert execution["actual"] == "unobserved"
    assert execution["failures"] == raw["counts"]["failures"] == 1
    assert execution["device_rows"] == 0 and execution["device_targets"] == []
    assert (output / report["failure"]["process_log"]).is_file()


def test_parent_keeps_known_failure_when_child_does_not_write_receipt(generated_fixtures, tmp_path):
    output = tmp_path / "timeout"
    report = run(generated_fixtures, "B", output, timeout=0.001)
    assert not report["qualified"]
    assert report["record"] == ["baseline", "cold", 1]
    assert report["failure"]["reason"] == "timeout"
    record = next(read_rows(output / "cold.jsonl"))
    assert record["execution"]["requested"] == "cpu"
    assert record["execution"]["actual"] == "unobserved"
    assert record["execution"]["device_rows"] is None
    assert record["counts"]["failures"] == 1
    assert record["phase_ns"]["after_output_until_exit"] is None
    assert record["resources"]["device_to_host_bytes"] is None
    assert not (output / "cold-baseline-1/api.jsonl").exists()


def test_auto_cpu_fallback_remains_qualified(generated_fixtures, tmp_path):
    output = tmp_path / "auto"
    report = run(generated_fixtures, "B", output, mode="auto", device_budget="RTX 5080")
    assert report["qualified"]
    candidate = list(read_rows(output / "cold.jsonl"))[1]
    assert candidate["execution"]["actual"] == "cpu"
    assert candidate["counts"]["failures"] == 0 and candidate["counts"]["fallback_rows"] == 6
    assert candidate["execution"]["shards"][0]["reason"] == "small_batch"


@pytest.mark.parametrize(("variant", "field"), [
    ("hybrid_source", "selector_hybrid source sha256"),
    ("hybrid_plan", "selector_hybrid ordered plan sha256"),
    ("python_source", "selector_python ordered source"),
])
def test_real_selector_artifact_rejects_out_of_sample_source_changes(
        generated_fixtures, tmp_path, variant, field):
    from contextlib import closing
    from shutil import copytree

    from openpyxl import load_workbook

    fixtures = tmp_path / "fixture"
    copytree(generated_fixtures, fixtures)
    manifest_path = fixtures / "manifest.json"
    manifest = json.loads(manifest_path.read_bytes())
    case = manifest["B"]
    folder = fixtures / "B"
    source = folder / "other.xlsx"
    with closing(load_workbook(folder / "source.xlsx")) as book:
        cell = book["Results"]["E12"]
        cell.value = f"=IF(B5=2,999,{cell.value.removeprefix('=')})"
        book.save(source)
    assert 2 not in read_rows(folder / case["requests"]["path"])
    bad = folder / "wrong-source"
    args = (case["contract"]["selector"], case["contract"]["targets"], 1, 9)
    if variant == "python_source":
        bad.mkdir()
        write_selector_model(source, bad / "selector.py", *args)
        adapter, entry = "selector_python", "wrong-source/selector.py"
    else:
        write_selector_hybrid(source, bad, *args)
        adapter, entry = "selector_hybrid", "wrong-source/batch.py"
    case["adapters"][adapter].update(entry=entry, files={
        path.relative_to(folder).as_posix(): file_sha(path) for path in sorted(bad.iterdir())})
    if variant == "hybrid_plan":
        case["source"] = {"path": source.name, "sha256": file_sha(source)}
    manifest_path.write_bytes(json_line(manifest))
    target = tmp_path / "run"
    with pytest.raises(Difference) as failure:
        run(fixtures, "B", target)
    assert failure.value.detail["field"] == field
    assert failure.value.detail["expected"] != failure.value.detail["actual"]
    assert not target.exists()


def test_resident_verification_rejects_two_reordered_real_receipts(generated_fixtures, tmp_path, monkeypatch):
    execute = measure._execute
    original = []

    def execute_with_reordered_receipts(folder, manifest, backend, mode, out, repeats, cpu_ids, timeout):
        boot, api, samples = execute(folder, manifest, backend, mode, out, repeats, cpu_ids, timeout)
        if out.name == "resident-baseline":
            original.extend(api[:2])
            api[0], api[1] = api[1], api[0]
            (out / "api.jsonl").write_bytes(b"".join(map(json_line, api)))
        return boot, api, samples

    monkeypatch.setattr(measure, "_execute", execute_with_reordered_receipts)
    output = tmp_path / "reordered"
    run(generated_fixtures, "B", output)
    assert original[0]["interval"][1] <= original[1]["interval"][0]
    assert original[0]["pid"] == original[1]["pid"]
    checked = subprocess.run([sys.executable, "-B", "-m", "tools.research.issue153.measure", "verify",
                              str(generated_fixtures), "B", str(output)], capture_output=True, check=False)
    report = json.loads(checked.stdout)
    assert checked.returncode == 1
    assert report["record"] == ["baseline", "resident", 2]
    assert report["first_difference"]["field"] == "resident API order"


def test_rust_cold_unobserved_stages_are_not_zero():
    boot = {"pid": 42, "interval": [10.0, 11.25], "returncode": 0, "duration": 1.25,
            "native_output_bytes": 12, "space_baseline_free_bytes": 1500, "space_after_free_bytes": 1488}
    record = measure._scope(boot, measure._native_api(boot), [], {}, "baseline",
                            "selector_rust", "cold", 1, "cold-baseline-1/1.jsonl")
    assert record["host_seconds"] == 1.25
    for phase in ("startup_import_and_model", "after_output_until_exit"):
        assert record["phase_ns"][phase] is None
        assert record["missing"][phase]


def test_output_readback_separates_digest_and_independent_comparison(generated_fixtures, tmp_path):
    folder, manifest = measure.dataset(generated_fixtures, "B")
    expected = [b_reference(n) for n in read_rows(folder / manifest["requests"]["path"])]
    first_output = tmp_path / "output.jsonl"
    write_rows(first_output, expected)
    record = {"output": first_output.name, "output_bytes": first_output.stat().st_size, "side": "baseline",
              "backend": "selector_python",
              "context": {"requests_sha256": "requests", "reference_sha256": "reference",
                          "contract_sha256": "contract", "artifact_sha256": {"baseline": "artifact"}}}
    trust = {}
    first = measure._verify_output(record, folder, manifest, tmp_path, trust)
    cached = measure._verify_output(record, folder, manifest, tmp_path, trust)
    expected[0][2] += 5e-7
    changed_output = tmp_path / "changed.jsonl"
    write_rows(changed_output, expected)
    record.update(output=changed_output.name, output_bytes=changed_output.stat().st_size)
    changed = measure._verify_output(record, folder, manifest, tmp_path, trust)
    assert first["method"] == changed["method"] == "independent_full"
    assert cached["method"] == "verified_shard_digest"
    for check in (first, cached, changed):
        assert 0 <= check["output_read_and_digest_seconds"] <= check["output_readback_seconds"]
    for check in (first, changed):
        assert check["independent_reference_checked"]
        assert 0 <= check["independent_reference_check_seconds"] <= check["output_readback_seconds"]
    assert cached["independent_reference_checked"] is False
    assert cached["independent_reference_check_seconds"] is None


def test_verify_cli_reports_missing_round_identity(generated_fixtures, tmp_path):
    output = tmp_path / "run"
    assert run(generated_fixtures, "B", output)["qualified"]
    cold = output / "cold.jsonl"
    rows = list(read_rows(cold))
    expected = {"side": "candidate", "scope": "cold", "round": 1}
    command = [sys.executable, "-B", "-m", "tools.research.issue153.measure", "verify",
               str(generated_fixtures), "B", str(output)]
    for field in ("round", "side", "scope"):
        missing = rows[1].copy()
        del missing[field]
        cold.write_bytes(b"".join(map(json_line, [rows[0], missing, *rows[2:]])))
        checked = subprocess.run(command, capture_output=True, check=False)
        assert checked.returncode == 1
        assert checked.stdout, checked.stderr.decode()
        report = json.loads(checked.stdout)
        assert report["qualified"] is False
        identity = {key: value if key != field else None for key, value in expected.items()}
        assert report["record"] == [identity[key] for key in ("side", "scope", "round")]
        assert report["first_difference"] == {
            "position": 2, "field": "round order",
            "expected": ["candidate", 1, "cold"],
            "actual": [identity[key] for key in ("side", "round", "scope")],
        }
