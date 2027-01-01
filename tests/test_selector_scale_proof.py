"""Public selector proof and capacity regressions with scalar references."""
import importlib.util
import json
import shutil
import subprocess
import sys

from openpyxl import Workbook
import pytest

from excel_to_act.steps.step4.selector_evidence import prepare_selector_evidence, selector_preflight
from excel_to_act.steps.step4.selector_model import write_selector_model


def _sheet(path, lower, minor, stride):
    book = Workbook()
    sheet = book.active
    sheet.title = "Shipping"
    sheet["A1"] = lower
    minor_cell, major_cell = ("B3", "C3") if minor == "P" else ("C3", "B3")
    sheet[minor_cell] = f"=MOD(A1-{lower},{stride})+1"
    sheet[major_cell] = f"=(A1-{lower}-{minor_cell}+1)/{stride}+1"
    sheet["B4"], sheet["C4"] = "=B3*2", "=C3*3"
    sheet["D4"] = "=B4+C4"
    book.save(path)
    book.close()


def _inputs(tmp_path, p, s, count, *, lower=31, minor="P"):
    source = tmp_path / "shipping.xlsx"
    _sheet(source, lower, minor, p if minor == "P" else s)
    args = ("Shipping!A1", ["Shipping!B4", "Shipping!C4", "Shipping!D4"], lower, lower + count - 1)
    declaration = {
        "source": "public shipping reference",
        "axes": {"P": {"position": "Shipping!B3", "size": p},
                 "S": {"position": "Shipping!C3", "size": s}},
        "mapping": {"quotient_remainder": minor}, "lookups": {},
    }
    return source, args, declaration


@pytest.mark.parametrize("p,s,count,minor", [
    (100_000, 1, 99_999, "P"), (100_000, 1, 100_000, "P"), (100_001, 2, 100_001, "P"),
    (1_000_000, 100, 100_000_000, "S"), (1_000_000, 1000, 1_000_000_000, "P"),
    (1, 31, 17, "P"), (31, 1, 17, "S"),
])
def test_compact_proof_never_materializes_cartesian_coordinates(tmp_path, monkeypatch, p, s, count, minor):
    from excel_to_act.steps.step4 import selector_evidence

    def no_grid(*_):
        raise AssertionError("compact proof expanded the request grid")

    monkeypatch.setattr(selector_evidence, "_grid_rows", no_grid)
    source, args, declaration = _inputs(tmp_path, p, s, count, minor=minor)
    phases = []
    receipt = prepare_selector_evidence(source, *args, declaration, budget_trace=phases.append)
    _, constraints = selector_preflight(source, *args, receipt)
    proof = constraints["scope"]["coordinate_proof"]
    assert receipt["schema_version"] == "step5.selector_evidence.v2"
    assert proof["method"] == "exact_binary64_quotient_remainder"
    assert proof["evaluated_ordinals"] == proof["materialized_coordinates"] == 0
    assert len(json.dumps(receipt)) < 2500
    assert {report["phase"] for report in phases} == {"bind", "coordinates and dependencies", "evidence serialization"}
    assert all(report["decision"]["reason"] == "admitted" for report in phases)


def test_compact_proof_rejects_inexact_binary64_before_generation(tmp_path):
    from openpyxl import load_workbook

    source, args, declaration = _inputs(tmp_path, 5, 10, 25)
    book = load_workbook(source)
    book.active["B3"] = "=MOD((A1+9007199254740992)-9007199254740992-31,5)+1"
    book.save(source)
    book.close()
    with pytest.raises(ValueError, match="exact arithmetic"):
        prepare_selector_evidence(source, *args, declaration)


def test_compact_proof_checks_budget_before_binding(tmp_path, monkeypatch):
    from excel_to_act.steps.step4 import selector_evidence
    from excel_to_act.steps.step4.resource_budget import BUDGET_VERSION

    source, args, declaration = _inputs(tmp_path, 10, 10, 100)
    trace = []
    monkeypatch.setattr(selector_evidence, "memory_snapshot", lambda: {
        "version": BUDGET_VERSION, "unit": "bytes", "accounting": "process_address_space",
        "available_bytes": 1_000_000, "accounted_bytes": 1_000, "granularity_bytes": 100,
        "background_drop_bytes": 0, "limits": {"container": (1000, 1001)}, "unknown": [],
    })

    def not_started(*_, **_kwargs):
        raise AssertionError("binder started before budget admission")

    monkeypatch.setattr(selector_evidence, "_bind", not_started)
    with pytest.raises(ValueError, match="minimum_working_set_exceeds_budget"):
        prepare_selector_evidence(source, *args, declaration, budget_trace=trace.append)
    assert trace[0]["decision"]["basis"] == ["container"]


@pytest.mark.parametrize("rust", [False, True])
def test_generated_cache_capacity_crosses_prior_limit_with_independent_rows(tmp_path, rust):
    if rust and not shutil.which("rustc"):
        pytest.skip("requires actual rustc")
    size = 70_000
    source, args, declaration = _inputs(tmp_path, size, 2, 2 * size)
    receipt = prepare_selector_evidence(source, *args, declaration)
    output = tmp_path / ("model.rs" if rust else "model.py")
    write_selector_model(source, output, *args, evidence=receipt)
    if rust:
        program = tmp_path / ("program.exe" if sys.platform == "win32" else "program")
        subprocess.run(["rustc", "-Awarnings", "--edition=2021", output, "-o", program], check=True)
        command = [program]
    else:
        command = [sys.executable, "-I", "-S", output]
    source.unlink()
    refused = subprocess.run([*command, "--batch", "--memory-bytes", "1"], input="31\n", text=True,
                             capture_output=True)
    assert refused.returncode and not refused.stdout and "memory budget" in refused.stderr
    if rust and sys.platform == "linux":
        capped = subprocess.run([*command, "--batch", "0", "--memory-bytes", str(64 * 2**20)],
                                input="31\n", text=True, capture_output=True, check=True)
        assert json.loads(capped.stderr)["address_space_limit_bytes"] == 64 * 2**20
        assert list(map(json.loads, capped.stdout.splitlines())) == [[2, 3, 5]]
    lower = args[-2]
    selectors = [lower + n for n in range(size)] + [lower + size + n for n in (0, 3, 1, 0)]
    inputs = "".join(f"{n}\n" for n in selectors)
    results = {}
    for entries in [0, 65_535, 65_536, 65_537, None]:
        options = [] if entries is None else [str(entries)]
        result = subprocess.run([*command, "--batch", *options], input=inputs, text=True,
                                capture_output=True, check=True)
        stats = json.loads(result.stderr)
        assert stats["resource_budget"]["reason"] == "admitted"
        assert stats["cache_peak_entries"] <= stats["cache_capacity"]
        if not results:
            for selector, line in zip(selectors, result.stdout.splitlines(), strict=True):
                scenario, policy = divmod(selector - lower, size)
                p, s = 2 * (policy + 1), 3 * (scenario + 1)
                assert json.loads(line) == [p, s, p + s]
        else:
            assert result.stdout == results[0][1]
        results[entries] = stats, result.stdout
    assert [results[n][0]["cache_peak_entries"] for n in (0, 65_535, 65_536, 65_537)] == [0, 65_535, 65_536, 65_537]
    assert results[None][0]["cache_peak_entries"] > 65_537
    assert results[None][0]["cache_allocation_upper_bytes"] <= results[None][0]["resource_budget"]["additional_bytes"]


def test_python_generated_batches_share_cache_across_materialized_chunks(tmp_path):
    source, args, declaration = _inputs(tmp_path, 3, 3, 9)
    output = tmp_path / "model.py"
    receipt = prepare_selector_evidence(source, *args, declaration)
    write_selector_model(source, output, *args, evidence=receipt)
    spec = importlib.util.spec_from_file_location("generated_selector", output)
    model = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(model)
    order = [31, 34, 32, 37, 31, 39]
    with model.batch(cache_entries=100) as scope:
        assert scope.run(order[:3]) + scope.run(order[3:]) == [model.calculate(n) for n in order]
        assert scope.stats["formula_reuses_by_axes"]["P"] > 0
    snapshot = model.memory_snapshot()
    model.memory_snapshot = lambda: snapshot
    with pytest.raises(ValueError, match="minimum_working_set_exceeds_budget"):
        model.batch(memory_bytes=snapshot["accounted_bytes"] + 1)


@pytest.mark.skipif(sys.platform != "linux", reason="requires Linux ordered-output process limits")
def test_ordered_hybrid_forwards_auto_budget_and_keeps_cross_block_reuse(tmp_path):
    from excel_to_act.steps.step4.selector_hybrid import write_selector_hybrid

    source, args, declaration = _inputs(tmp_path, 3, 3, 9)
    bundle = tmp_path / "bundle"
    receipt = prepare_selector_evidence(source, *args, declaration)
    write_selector_hybrid(source, bundle, *args, evidence=receipt)
    output, stats = tmp_path / "rows.jsonl", tmp_path / "stats.json"
    requests = [31, 39, 32, 37, 31, 34]
    command = [sys.executable, "-E", "-S", bundle / "batch.py", "--stream", "--mode", "cpu",
               "--reuse", "--chunk-rows", "2", "--cpu-budget", "1", "--temp-bytes", "1048576",
               "--output", output, "--stats", stats]
    subprocess.run(command, input="".join(f"{n}\n" for n in requests), text=True, check=True)
    recorded = json.loads(stats.read_text(encoding="utf-8"))
    assert recorded["memory_limit_bytes"] == min(sys.maxsize, recorded["stream_resource_budget"]["effective_bytes"])
    assert recorded["resource_budget"]["reason"] == "admitted"
    assert recorded["formula_reuses_by_axes"]["P"] > 0 and recorded["blocks"] == 3
    reference = []
    for index in requests:
        scenario, policy = divmod(index - 31, 3)
        p, s = 2 * (policy + 1), 3 * (scenario + 1)
        reference.append([p, s, p + s])
    assert list(map(json.loads, output.read_text(encoding="utf-8").splitlines())) == reference


def test_hybrid_materialized_batch_admits_request_and_result_together(tmp_path):
    from excel_to_act.steps.step4.selector_hybrid import write_selector_hybrid

    source, args, declaration = _inputs(tmp_path, 3, 3, 9)
    output = tmp_path / "bundle"
    receipt = prepare_selector_evidence(source, *args, declaration)
    write_selector_hybrid(source, output, *args, evidence=receipt)
    script = """
from batch import SelectorModel
import model

snapshot = model.memory_snapshot()
model.memory_snapshot = lambda: snapshot
memory = snapshot["accounted_bytes"] + model._WORK_BYTES + model.selector_allocator_slack() + 360
with SelectorModel() as runner, runner.batch(columns=False, cache_entries=0, memory_bytes=memory) as scope:
    assert scope.run(iter([31]), "cpu") == [[2.0, 3.0, 5.0]]
    try:
        scope.run([31] * 50, "cpu")
    except ValueError as error:
        assert "materialized result" in str(error)
    else:
        raise AssertionError("materialized request list and output exceeded the budget")
"""
    subprocess.run([sys.executable, "-B", "-S", "-c", script], cwd=output, check=True)


@pytest.mark.parametrize("kind", ["python", "rust", "hybrid", "native"])
def test_no_evidence_export_checks_memory_before_binding(tmp_path, monkeypatch, kind):
    from excel_to_act.steps.step4 import selector_model
    from excel_to_act.steps.step4.resource_budget import memory_snapshot
    from excel_to_act.steps.step4.selector_hybrid import write_selector_hybrid
    from tools.research.issue165.generate import generate

    source, args, _ = _inputs(tmp_path, 3, 3, 9)
    suffix, write = {
        "python": ("model.py", write_selector_model),
        "rust": ("model.rs", write_selector_model),
        "hybrid": ("hybrid", write_selector_hybrid),
        "native": ("native", generate),
    }[kind]
    output = tmp_path / suffix
    trace = []

    def no_bind(*_, **_kwargs):
        raise AssertionError("workbook binding started without memory admission")

    with monkeypatch.context() as scoped:
        scoped.setattr(selector_model, "_bind", no_bind)
        with pytest.raises(ValueError, match="memory budget"):
            write(source, output, *args, memory_bytes=1, budget_trace=trace.append)
    assert not output.exists() and [stage["phase"] for stage in trace] == ["bind"]

    snapshot = memory_snapshot()
    trace.clear()
    write(source, output, *args, memory_bytes=snapshot["accounted_bytes"] + 32 * 2**20,
          budget_trace=trace.append)
    assert output.exists() and [stage["phase"] for stage in trace] == ["bind", "generation serialization"]


def test_no_evidence_hybrid_batch_admits_memory_and_preserves_original_order(tmp_path):
    from excel_to_act.steps.step4.selector_hybrid import write_selector_hybrid

    source, args, _ = _inputs(tmp_path, 3, 3, 9)
    bundle = tmp_path / "without-receipt"
    write_selector_hybrid(source, bundle, *args)
    script = """
from batch import SelectorModel
from resource_budget import memory_snapshot

with SelectorModel() as model:
    try:
        with model.batch(columns=False, cache_entries=0, memory_bytes=1) as scope:
            scope.run([32,31,32], "cpu")
    except ValueError as error:
        assert "memory budget" in str(error)
    else:
        raise AssertionError("no-evidence execution ignored its memory budget")
    ceiling = memory_snapshot()["accounted_bytes"] + 4*2**20
    with model.batch(columns=False, memory_bytes=ceiling) as scope:
        assert scope.run(iter([32,31,32]), "cpu") == [[4.0,3.0,7.0], [2.0,3.0,5.0], [4.0,3.0,7.0]]
        assert model.stats["resource_budget"]["scope_limits"]["user"][1] == ceiling
"""
    subprocess.run([sys.executable, "-B", "-S", "-c", script], cwd=bundle, check=True)


@pytest.mark.parametrize("kind", ["python", "hybrid", "hybrid_no_evidence"])
def test_materialized_python_batches_recheck_live_occupancy(tmp_path, kind):
    from excel_to_act.steps.step4.selector_hybrid import write_selector_hybrid

    source, args, declaration = _inputs(tmp_path, 2500, 2, 5000)
    receipt = prepare_selector_evidence(source, *args, declaration)
    if kind == "python":
        directory = tmp_path
        write_selector_model(source, directory / "model.py", *args, evidence=receipt)
        setup = """
import model
from contextlib import nullcontext
owner = nullcontext(model)
batch = lambda runner, ceiling: runner.batch(cache_entries=0, memory_bytes=ceiling)
run = lambda scope, order: scope.run(order)
snapshot = model.memory_snapshot
"""
    else:
        directory = tmp_path / "bundle"
        write_selector_hybrid(source, directory, *args, evidence=receipt if kind == "hybrid" else None)
        setup = """
from batch import SelectorModel
from resource_budget import memory_snapshot as snapshot
owner = SelectorModel()
batch = lambda runner, ceiling: runner.batch(columns=False, cache_entries=0, memory_bytes=ceiling)
run = lambda scope, order: scope.run(order, "cpu")
"""
    script = setup + """
import json

order = [31, 32, 33, 34, 35] * 500
retained = []
with owner as runner:
    start = snapshot()["accounted_bytes"]
    ceiling = start + 3 * 2**20
    with batch(runner, ceiling) as scope:
        for _ in range(20):
            try:
                retained.append(run(scope, order))
            except ValueError as error:
                assert "memory budget" in str(error)
                break
            assert snapshot()["accounted_bytes"] <= ceiling
        assert 0 < len(retained) < 20
        assert all(rows[0] == [2.0, 3.0, 5.0] for rows in retained)
    print(json.dumps({"accounting": snapshot()["accounting"], "retained": len(retained),
                      "ceiling": ceiling, "observed": snapshot()["accounted_bytes"]}))
"""
    subprocess.run([sys.executable, "-B", "-S", "-c", script], cwd=directory, check=True)


@pytest.mark.skipif(not shutil.which("rustc"), reason="requires actual rustc")
def test_native_materialized_batch_rechecks_live_occupancy(tmp_path):
    source, args, declaration = _inputs(tmp_path, 2500, 2, 5000)
    receipt = prepare_selector_evidence(source, *args, declaration)
    write_selector_model(source, tmp_path / "model.rs", *args, evidence=receipt)
    harness = tmp_path / "retained.rs"
    harness.write_text("""
mod model {
    include!("model.rs");

    pub fn check() {
        let selectors = vec![31; 50_000];
        let before = resource_budget::snapshot();
        let ceiling = before.accounted.unwrap() + 4 * 1024 * 1024;
        let scope = SelectorBatch::with_memory(Some(0), Some(ceiling), 0).unwrap();
        let mut retained = Vec::new();
        for _ in 0..10 {
            match scope.run(&selectors) {
                Ok(result) => retained.push(result),
                Err(message) => {
                    assert!(message.contains("memory budget"), "{message}");
                    break;
                }
            }
            assert!(resource_budget::snapshot().accounted.unwrap() <= ceiling,
                    "materialized results exceeded {ceiling} bytes");
        }
        assert!(!retained.is_empty() && retained.len() < 10);
        assert!(retained.iter().all(|batch| batch[0] == [2.0, 3.0, 5.0]));
        eprintln!("retained {}, scope {}, ceiling {}, observed {}",
                  retained.len(), before.accounting, ceiling, resource_budget::snapshot().accounted.unwrap());
    }
}
fn main() { model::check(); }
""", encoding="utf-8")
    binary = tmp_path / ("retained.exe" if sys.platform == "win32" else "retained")
    subprocess.run(["rustc", "-Awarnings", "--edition=2021", harness, "-o", binary], check=True)
    subprocess.run([binary], check=True)


def test_warm_python_cache_uses_fresh_headroom_without_recharging_resident_entries(tmp_path):
    source, args, declaration = _inputs(tmp_path, 3, 3, 9)
    receipt = prepare_selector_evidence(source, *args, declaration)
    output = tmp_path / "model.py"
    write_selector_model(source, output, *args, evidence=receipt)
    spec = importlib.util.spec_from_file_location("warm_selector", output)
    model = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(model)
    snapshot = model.memory_snapshot()
    snapshot.update(available_bytes=2**30, accounted_bytes=2**20, limits={})
    model.memory_snapshot = lambda: snapshot
    ceiling = snapshot["accounted_bytes"] + 8 * 2**20
    with model.batch(cache_entries=3, memory_bytes=ceiling) as scope:
        assert scope.run([31, 32]) == [[2.0, 3.0, 5.0], [4.0, 3.0, 7.0]]
        assert len(scope.entries) == 3
        minimum = model._WORK_BYTES + model._ROW_BYTES + 2 * model._POINTER_BYTES + model.selector_allocator_slack()
        snapshot["accounted_bytes"] = ceiling - minimum
        assert scope.run([31]) == [[2.0, 3.0, 5.0]]
        assert sum(scope.stats["formula_reuses_by_axes"].values()) > 0
        assert scope.budget["minimum_bytes"] == scope.budget["additional_bytes"] == minimum
        snapshot["accounted_bytes"] += 1
        with pytest.raises(ValueError, match="minimum_working_set_exceeds_budget"):
            scope.run([31])


def _mixed_denominator_source(tmp_path, valid=False):
    from openpyxl import load_workbook

    path = tmp_path / "mixed.xlsx"
    book = load_workbook(path) if path.is_file() else Workbook()
    sheet = book.active
    sheet.title = "Mix"
    sheet["A1"], sheet["B1"] = 31, "=MOD(A1-31,2)+1"
    first, divisor = (5, 4) if valid else (4, 3)
    sheet["C1"] = (
        f"=((((({first}+0.75*(B1-1))/{divisor})-((1+0.75*(B1-1))/{divisor}))-1)*4503599627370496)+1"
    )
    book.save(path)
    book.close()
    args = ("Mix!A1", ["Mix!B1", "Mix!C1"], 31, 32)
    declaration = {
        "source": "public binary64 selector proof",
        "axes": {"P": {"position": "Mix!B1", "size": 2}, "S": {"position": "Mix!C1", "size": 1}},
        "mapping": {"quotient_remainder": "P"}, "lookups": {},
    }
    return path, args, declaration


def test_non_dyadic_constant_is_rejected_despite_larger_dyadic_slope(tmp_path):
    path, args, declaration = _mixed_denominator_source(tmp_path)
    plain = tmp_path / "plain.py"
    write_selector_model(path, plain, *args)
    output = subprocess.check_output([sys.executable, "-I", "-S", plain], input="31\n32\n", text=True)
    assert list(map(json.loads, output.splitlines())) == [[1, 1], [2, 0.5]]
    with pytest.raises(ValueError, match="exact arithmetic"):
        prepare_selector_evidence(path, *args, declaration)


def test_revalidation_checks_every_coefficient_before_reuse_export(tmp_path):
    from hashlib import sha256
    from excel_to_act.steps.step4.execution_plan import constraint_digest

    path, args, declaration = _mixed_denominator_source(tmp_path, valid=True)
    evidence = prepare_selector_evidence(path, *args, declaration)
    _, rules = selector_preflight(path, *args, evidence)
    assert rules["scope"]["coordinate_proof"]["method"] == "exact_binary64_quotient_remainder"
    output = tmp_path / "verified.py"
    write_selector_model(path, output, *args, evidence=evidence)
    code = [sys.executable, "-I", "-S", output]
    direct = subprocess.check_output(code, input="31\n32\n", text=True)
    cached = subprocess.run([*code, "--batch", "10"], input="31\n32\n", text=True, capture_output=True, check=True)
    assert direct == cached.stdout and list(map(json.loads, direct.splitlines())) == [[1, 1], [2, 1]]

    _mixed_denominator_source(tmp_path)
    evidence["binding"]["source_sha256"] = sha256(path.read_bytes()).hexdigest()
    evidence["sha256"] = constraint_digest({key: val for key, val in evidence.items() if key != "sha256"})
    with pytest.raises(ValueError, match="exact arithmetic"):
        selector_preflight(path, *args, evidence)
    blocked = tmp_path / "blocked.py"
    with pytest.raises(ValueError, match="exact arithmetic"):
        write_selector_model(path, blocked, *args, evidence=evidence)
    assert not blocked.exists()


@pytest.fixture
def large_explicit_selector(tmp_path):
    size = 100_001
    book = Workbook()
    sheet = book.active
    sheet.title = "Map"
    sheet["A1"], sheet["B1"], sheet["C1"] = 1, "=A1+0", "=1+0"
    path = tmp_path / "explicit.xlsx"
    book.save(path)
    book.close()
    args = ("Map!A1", ["Map!B1", "Map!C1"], 1, size)
    declaration = {
        "source": "public explicit selector proof",
        "axes": {"P": {"position": "Map!B1", "size": size}, "S": {"position": "Map!C1", "size": 1}},
        "mapping": {"explicit": [[i, i, 1] for i in range(1, size + 1)]}, "lookups": {},
    }
    receipt = prepare_selector_evidence(path, *args, declaration)
    return path, args, receipt


def _binding_budget_snapshot(available):
    from excel_to_act.steps.step4.resource_budget import BUDGET_VERSION

    return dict(version=BUDGET_VERSION, unit="bytes", accounting="process_address_space",
                available_bytes=available + 4096, accounted_bytes=60_000_000, granularity_bytes=4096,
                background_drop_bytes=0, limits={}, unknown=[])


def test_large_explicit_reuse_digest_fits_replayed_headroom(large_explicit_selector, tmp_path, monkeypatch):
    import tracemalloc
    from excel_to_act.steps.step4 import selector_evidence, selector_model
    from excel_to_act.steps.step4.execution_plan import constraint_digest

    source, args, receipt = large_explicit_selector
    peak, traces = [], []
    reuse = selector_model.selector_reuse

    def measured_reuse(*args, **kwargs):
        tracemalloc.start()
        try:
            result = reuse(*args, **kwargs)
            assert result["coordinate_constraints_sha256"] == receipt["constraints_sha256"]
            assert result["sha256"] == constraint_digest({key: val for key, val in result.items() if key != "sha256"})
            return result
        finally:
            peak.append(tracemalloc.get_traced_memory()[1])
            tracemalloc.stop()

    monkeypatch.setattr(selector_model, "selector_reuse", measured_reuse)
    monkeypatch.setattr(selector_evidence, "memory_snapshot", lambda: _binding_budget_snapshot(2_100_000))
    output = tmp_path / "too-wide.py"
    with pytest.raises(ValueError, match="generation serialization"):
        write_selector_model(source, output, *args, evidence=receipt, budget_trace=traces.append)
    assert not output.exists()
    assert len(peak) == 1 and peak[0] <= 2_100_000
    phase = next(trace for trace in traces if trace["phase"] == "reuse metadata")
    assert peak[0] <= phase["decision"]["minimum_bytes"] <= phase["decision"]["additional_bytes"]
    print(f"reuse peak={peak[0]}, admitted bytes={phase['decision']['minimum_bytes']}, headroom=2100000")

    monkeypatch.setattr(selector_evidence, "memory_snapshot", lambda: _binding_budget_snapshot(256 * 2**20))
    write_selector_model(source, output, *args, evidence=receipt)
    assert output.exists()


def test_reuse_metadata_admission_precedes_construction(large_explicit_selector, monkeypatch, tmp_path):
    from excel_to_act.steps.step4 import selector_evidence, selector_model

    source, args, receipt = large_explicit_selector
    trace = []

    def snapshot():
        after_proof = any(stage["phase"] == "evidence serialization" for stage in trace)
        return _binding_budget_snapshot(128 * 2**10 if after_proof else 2_100_000)

    def no_reuse(*_, **__):
        raise AssertionError("reuse metadata construction started before admission")

    monkeypatch.setattr(selector_evidence, "memory_snapshot", snapshot)
    monkeypatch.setattr(selector_model, "selector_reuse", no_reuse)
    output = tmp_path / "not-started.py"
    with pytest.raises(ValueError, match="reuse metadata"):
        write_selector_model(source, output, *args, evidence=receipt, budget_trace=trace.append)
    assert not output.exists()
    assert trace[-1]["phase"] == "reuse metadata"


def test_native_build_cli_admits_receipt_before_decoding(tmp_path, monkeypatch):
    from tools.research.issue165 import replay

    source, args, declaration = _mixed_denominator_source(tmp_path, valid=True)
    evidence = prepare_selector_evidence(source, *args, declaration)
    receipt = tmp_path / "receipt.json"
    receipt.write_text(json.dumps(evidence), encoding="utf-8")
    output = tmp_path / "native"
    command = ["replay", "build", str(source), str(output), "--selector", args[0],
               "--target", args[1][0], "--target", args[1][1], "--lower", "31", "--upper", "32",
               "--evidence", str(receipt)]
    with monkeypatch.context() as mock:
        mock.setattr(sys, "argv", [*command, "--memory-bytes", "1"])

        def no_decode(*_, **__):
            raise AssertionError("whole receipt was decoded without budget admission")

        mock.setattr(replay.json, "loads", no_decode)
        with pytest.raises(ValueError, match="evidence file decoding"):
            replay.main()
    assert not output.exists()

    monkeypatch.setattr(sys, "argv", command)
    replay.main()
    assert json.loads((output / "plan.json").read_bytes())["effective_reuse"]["coordinate_evidence_sha256"] == evidence["sha256"]


def test_shuffled_coordinate_rows_fit_owned_sort_bound(tmp_path, monkeypatch):
    import random
    import tracemalloc
    from excel_to_act.steps.step4 import selector_evidence

    n = 16_384
    book = Workbook()
    sheet = book.active
    sheet.title = "Map"
    sheet["A1"], sheet["B1"], sheet["C1"] = 1, "=A1+0", "=1+0"
    source = tmp_path / "shuffled.xlsx"
    book.save(source)
    book.close()
    rows = [[i, i, 1] for i in range(1, n + 1)]
    random.Random(176).shuffle(rows)
    declaration = {
        "source": "public shuffled map", "axes": {"P": {"position": "Map!B1", "size": n},
                                                "S": {"position": "Map!C1", "size": 1}},
        "mapping": {"explicit": rows}, "lookups": {},
    }
    original = selector_evidence._coordinate_rows
    phase = selector_evidence._proof_phase
    traces, peaks = [], []

    def replay_phase(name, *args, **kwargs):
        headroom = 320_000 if name == "coordinates and dependencies" else 20 * 2**20
        with monkeypatch.context() as scoped:
            scoped.setattr(selector_evidence, "memory_snapshot", lambda: _binding_budget_snapshot(headroom))
            return phase(name, *args, **kwargs)

    def measure(*args, **kwargs):
        tracemalloc.start()
        try:
            return original(*args, **kwargs)
        finally:
            peaks.append(tracemalloc.get_traced_memory()[1])
            tracemalloc.stop()

    monkeypatch.setattr(selector_evidence, "_proof_phase", replay_phase)
    monkeypatch.setattr(selector_evidence, "_coordinate_rows", measure)
    args = ("Map!A1", ["Map!B1", "Map!C1"], 1, n)
    evidence = prepare_selector_evidence(source, *args, declaration, budget_trace=traces.append)
    _, verified = selector_preflight(source, *args, evidence, budget_trace=traces.append)
    for proof in [t for t in traces if t["phase"] == "coordinates and dependencies"]:
        assert max(peaks) <= proof["owned_buffer_upper_bytes"] <= proof["decision"]["additional_bytes"]
    assert verified["scope"]["coordinate_map"]["explicit"] == sorted(rows)
    print(f"coordinate peaks={peaks} headroom=320000")
    for bad, diagnostic in (([[1, 1, 1], [1, 2, 1]], "coverage"),
                            ([[1, 1, 1], [2, 3, 1]], "outside its axis")):
        with pytest.raises(ValueError, match=diagnostic):
            original({"explicit": bad}, 1, 2, {"P": 2, "S": 1})


def test_large_sorted_operation_digest_requires_its_actual_ordering_space(tmp_path, monkeypatch):
    import tracemalloc
    from excel_to_act.steps.step4 import selector_evidence
    from excel_to_act.steps.step4.execution_plan import constraint_digest

    book = Workbook()
    sheet = book.active
    sheet.title = "Calc"
    sheet["A1"], sheet["B1"], sheet["C1"], sheet["D1"] = 1, "=MOD(A1-1,2)+1", "=1+0", "=SUM(E1:E10000)"
    for i in range(1, 10_001):
        sheet.cell(i, 5, "=A1+1")
    source = tmp_path / "operations.xlsx"
    book.save(source)
    book.close()
    declaration = {
        "source": "public operation ordering fixture", "axes": {"P": {"position": "Calc!B1", "size": 2},
                                                               "S": {"position": "Calc!C1", "size": 1}},
        "mapping": {"quotient_remainder": "P"}, "lookups": {},
    }
    phase = selector_evidence._proof_phase
    digest = selector_evidence.streaming_constraint_digest
    trace, peaks = [], []

    def replay_phase(name, *args, **kwargs):
        headroom = available if name == "evidence serialization" else 256 * 2**20
        with monkeypatch.context() as scoped:
            scoped.setattr(selector_evidence, "memory_snapshot", lambda: _binding_budget_snapshot(headroom))
            return phase(name, *args, **kwargs)

    def measure(value):
        if not (isinstance(value, dict) and "calc!e10000" in value):
            return digest(value)
        tracemalloc.start()
        try:
            result = digest(value)
        finally:
            peaks.append(tracemalloc.get_traced_memory()[1])
            tracemalloc.stop()
        assert result == constraint_digest(value)
        return result

    monkeypatch.setattr(selector_evidence, "_proof_phase", replay_phase)
    monkeypatch.setattr(selector_evidence, "streaming_constraint_digest", measure)
    args = ("Calc!A1", ["Calc!B1", "Calc!C1", "Calc!D1"], 1, 2)
    available = 700_000
    with pytest.raises(ValueError, match="evidence serialization"):
        prepare_selector_evidence(source, *args, declaration, budget_trace=trace.append)
    assert not peaks and trace[-1]["decision"]["shortfall_bytes"] > 0
    admitted_bound = trace[-1]["owned_buffer_upper_bytes"]
    available = 2 * 2**20
    receipt = prepare_selector_evidence(source, *args, declaration, budget_trace=trace.append)
    verified = selector_preflight(source, *args, receipt, budget_trace=trace.append)
    assert verified[1]["scope"]["coordinate_proof"]["evaluated_ordinals"] == 0
    assert len(peaks) == 2 and max(peaks) <= admitted_bound < available
    print(f"operations digest peaks={peaks} admitted_bound={admitted_bound} tight=700000")


def test_canonical_digest_bounds_nested_ordering_and_large_unicode_fragments():
    import tracemalloc
    from excel_to_act.steps.step4.execution_plan import (
        constraint_digest, constraint_digest_buffer_bytes, streaming_constraint_digest,
    )

    nested = {f"inner-{n:04}": n for n in range(8000, 4000, -1)}
    document = {f"outer-{n:04}": n for n in range(10_000, 4000, -1)}
    document["outer-5000"] = {"α": nested, "β": "\U0001f642\n" * 10_000}
    expected = constraint_digest(document)
    owned = constraint_digest_buffer_bytes(document)
    tracemalloc.start()
    try:
        actual = streaming_constraint_digest(document)
        peak = tracemalloc.get_traced_memory()[1]
    finally:
        tracemalloc.stop()
    assert actual == expected and peak <= owned
    print(f"nested digest peak={peak} bound={owned}")


def test_explicit_and_compact_unproved_index_reads_keep_error_parity(tmp_path):
    from excel_to_act.steps.step4.selector_model import _selector_binding

    path = tmp_path / "unproved.xlsx"
    book = Workbook()
    sheet = book.active
    sheet.title = "Shipping"
    sheet["A1"], sheet["B3"], sheet["C3"] = 31, "=MOD(A1-31,2)+1", "=(A1-31-B3+1)/2+1"
    sheet["D1"], sheet["D2"], sheet["D4"], sheet["D5"] = 100, 200, "=INDEX(D1:D2,B3+1)", "=D4*2"
    book.save(path)
    book.close()
    args = ("Shipping!A1", ["Shipping!B3", "Shipping!C3", "Shipping!D4", "Shipping!D5"], 31, 34)
    declaration = {
        "source": "public INDEX bounds comparison",
        "axes": {"P": {"position": "Shipping!B3", "size": 2}, "S": {"position": "Shipping!C3", "size": 2}},
        "lookups": {},
    }
    programs = []
    for name, mapping in (
        ("explicit", {"explicit": [[31, 1, 1], [32, 2, 1], [33, 1, 2], [34, 2, 2]]}),
        ("compact", {"quotient_remainder": "P"}),
    ):
        evidence = prepare_selector_evidence(path, *args, {**declaration, "mapping": mapping})
        _, rules, reuse = _selector_binding(path, *args, evidence)
        source = "shipping!d1:d2"
        assert rules["scope"]["coordinate_proof"]["unproved_reads"] == [source]
        assert source not in rules["scope"]["coordinate_proof"]["bounded_non_axis_reads"]
        assert next(item["mode"] for item in reuse["physical_indexes"].values()
                    if item["source"] == source) == "per_request"
        assert {"shipping!d4", "shipping!d5"} <= set(reuse["per_request_groups"]["unproved_lookup"])
        assert not {"shipping!d4", "shipping!d5"} & set(reuse["groups_by_axis"]["P"])
        output = tmp_path / f"{name}.py"
        write_selector_model(path, output, *args, evidence=evidence)
        programs.append(output)
    plain = tmp_path / "plain.py"
    write_selector_model(path, plain, *args)
    for model in [plain, *programs]:
        argv = [sys.executable, "-I", "-S", model, *(["--batch", "10"] if model is not plain else [])]
        result = subprocess.check_output(argv, input="33\n31\n33\n", text=True)
        assert list(map(json.loads, result.splitlines())) == [[1, 2, 200, 400], [1, 1, 200, 400], [1, 2, 200, 400]]
        failure = subprocess.run(argv, input="32\n", text=True, capture_output=True)
        assert failure.returncode and failure.stdout == "" and "INDEX outside source table" in failure.stderr


@pytest.mark.parametrize("rust", [False, True])
@pytest.mark.parametrize("bounded", [False, True])
def test_unproved_standalone_refuses_memory_option_before_streaming(tmp_path, rust, bounded):
    if rust and not shutil.which("rustc"):
        pytest.skip("requires actual rustc")
    source, args, _ = _inputs(tmp_path, 2, 1, 2)
    model = tmp_path / ("plain.rs" if rust else "plain.py")
    write_selector_model(source, model, *args, bounded=bounded)
    if rust:
        executable = tmp_path / ("plain.exe" if sys.platform == "win32" else "plain")
        subprocess.run(["rustc", "-Awarnings", "--edition=2021", model, "-o", executable], check=True)
        command = [executable]
    else:
        command = [sys.executable, "-B", "-I", "-S", model]
    stream = "32\n31\n"
    result = subprocess.run(command, input=stream, text=True, capture_output=True, check=True)
    assert list(map(json.loads, result.stdout.splitlines())) == [[4, 3, 7], [2, 3, 5]]
    assert not result.stderr
    for options in (["--batch", "--memory-bytes", "1"], ["--memory-bytes=1"]):
        result = subprocess.run([*command, *options], input=stream, text=True, capture_output=True)
        assert result.returncode and not result.stdout
        assert "--memory-bytes requires a verified --batch" in result.stderr
    if bounded:
        result = subprocess.run([*command, "--batch", "10", "--period-trace"], input=stream,
                                text=True, capture_output=True, check=True)
        traces = list(map(json.loads, result.stderr.splitlines()))
        assert [trace["selector"] for trace in traces[:-1]] == [32, 31]
        assert not traces[-1]["period_work"]["enabled"]
        assert list(map(json.loads, result.stdout.splitlines())) == [[4, 3, 7], [2, 3, 5]]


@pytest.mark.skipif(sys.platform != "win32", reason="requires native Windows private-commit measurements")
def test_verified_python_cli_admits_staging_and_bounds_publication(tmp_path):
    source, args, declaration = _inputs(tmp_path, 2, 1, 2)
    output = tmp_path / "verified.py"
    receipt = prepare_selector_evidence(source, *args, declaration)
    write_selector_model(source, output, *args, evidence=receipt)
    request = tmp_path / "requests.txt"
    request.write_text("31\n32\n" * 50_000, encoding="ascii")
    script = """
import argparse
import ast
import ctypes as c
import json
from pathlib import Path
import runpy
import shutil
import sys
import tempfile

model, request, output = map(Path, sys.argv[1:4])
tight = sys.argv[4] == "tight"
namespace = runpy.run_path(str(model), run_name="public_delivery_fixture")
namespace["__name__"] = "__main__"
tree = ast.parse(model.read_text(encoding="utf-8"))
entry = compile(ast.Module(body=[tree.body[-1]], type_ignores=[]), str(model), "exec")
del tree

class Counters(c.Structure):
    _fields_ = [("size", c.c_uint32), ("faults", c.c_uint32), ("other", c.c_size_t * 8),
                ("private", c.c_size_t)]

api = c.WinDLL("kernel32", use_last_error=True)
api.GetCurrentProcess.restype = c.c_void_p
api.K32GetProcessMemoryInfo.argtypes = c.c_void_p, c.c_void_p, c.c_uint32
pid = api.GetCurrentProcess()
counter = Counters()
def measure():
    assert api.K32GetProcessMemoryInfo(pid, c.byref(counter), c.sizeof(counter))
    return counter.private, counter.other[7]

chunk_max = 0
delivery_peak = 0
copyfileobj = shutil.copyfileobj
class Observe:
    def __init__(self, stream):
        self.stream = stream
    def read(self, count):
        global chunk_max, delivery_peak
        chunk_max = max(chunk_max, count)
        data = self.stream.read(count)
        delivery_peak = max(delivery_peak, measure()[0])
        return data

def observed(source, destination, *args, **kwargs):
    return copyfileobj(Observe(source), destination, *args, **kwargs)

shutil.copyfileobj = observed
# Warm argparse's lazy imports before measuring staging and publication.
argparse.ArgumentParser(prog="model.py --batch")
namespace["memory_snapshot"]()
with request.open("r", encoding="ascii") as incoming, output.open("w", encoding="ascii") as outgoing:
    before, initial_peak = measure()
    ceiling = before + (768 * 1024 if tight else 8 * 1024 * 1024)
    sys.stdin, sys.stdout = incoming, outgoing
    sys.argv = [str(model), "--batch", "0", "--memory-bytes", str(ceiling)]
    try:
        exec(entry, namespace)
    except ValueError as error:
        assert tight and "memory budget rejected" in str(error), str(error)
        assert incoming.tell() == 0 and outgoing.tell() == 0
    else:
        assert not tight, "explicit ceiling was bypassed"
        assert outgoing.tell() > 1_000_000
    finally:
        final, final_peak = measure()
        sys.stdin, sys.stdout = sys.__stdin__, sys.__stdout__

assert final_peak <= max(ceiling, initial_peak)
assert max(final, delivery_peak) <= ceiling
assert chunk_max == 0 if tight else 0 < chunk_max <= 64 * 1024
print(json.dumps({"ceiling": ceiling, "initial_peak": initial_peak, "final_peak": final_peak,
                  "delivery_peak": delivery_peak, "max_chunk_chars": chunk_max}))
"""
    for label in ("tight", "wide"):
        result_path = tmp_path / f"{label}.txt"
        driver = subprocess.run([sys.executable, "-B", "-I", "-S", "-c", script, output, request, result_path, label],
                                text=True, capture_output=True, check=True)
        measurement = json.loads(driver.stdout)
        print(label, measurement)
        if label == "tight":
            assert result_path.stat().st_size == 0
        else:
            stats = json.loads(driver.stderr)
            assert stats["publication_resource_budget"]["reason"] == "admitted"
            assert stats["publication_resource_budget"]["scope_limits"]["user"][1] == measurement["ceiling"]
            with result_path.open(encoding="ascii") as rows:
                for index, line in enumerate(rows, 1):
                    assert json.loads(line) == ([2, 3, 5] if index % 2 else [4, 3, 7])
                assert index == 100_000


def test_verified_python_cli_rechecks_budget_before_writing_stdout(tmp_path, monkeypatch):
    from ast import Module, parse
    from io import StringIO

    source, args, declaration = _inputs(tmp_path, 2, 1, 2)
    output = tmp_path / "verified.py"
    receipt = prepare_selector_evidence(source, *args, declaration)
    write_selector_model(source, output, *args, evidence=receipt)
    text = output.read_text(encoding="utf-8")
    namespace = {"__name__": "public_delivery_fixture"}
    exec(compile(text, output, "exec"), namespace)
    snapshot = iter((_binding_budget_snapshot(8 * 2**20), _binding_budget_snapshot(1)))
    namespace.update(__name__="__main__", memory_snapshot=lambda: next(snapshot))
    entry = Module(body=[parse(text).body[-1]], type_ignores=[])
    requests, result = StringIO("31\n32\n"), StringIO()
    monkeypatch.setattr(sys, "argv", [str(output), "--batch", "0", "--memory-bytes", "70000000"])
    monkeypatch.setattr(sys, "stdin", requests)
    monkeypatch.setattr(sys, "stdout", result)
    with pytest.raises(ValueError, match="selector result publication"):
        exec(compile(entry, output, "exec"), namespace)
    assert requests.tell() == len(requests.getvalue())
    assert result.getvalue() == ""
