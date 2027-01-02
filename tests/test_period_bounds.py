"""Compare real selector exports with full calculation in both projection orientations."""
import runpy

import pytest

from excel_to_act.steps.step4.selector_evidence import prepare_selector_evidence
from excel_to_act.steps.step4.selector_model import write_selector_model
from tools.research.issue157.fixtures import fixture


@pytest.mark.parametrize("loan", [False, True])
def test_bound_projection_uses_each_requests_periods(tmp_path, loan):
    source = tmp_path / "source.xlsx"
    args, declaration = fixture(source, loan=loan)
    proof = prepare_selector_evidence(source, *args, declaration)
    destination = tmp_path / "model.py"
    write_selector_model(source, destination, *args, evidence=proof, bounded=True)
    program = runpy.run_path(str(destination))
    lower, upper = args[-2:]
    requests = list(range(lower, upper + 1))
    requests += [lower + 1, lower + 7, lower + 1]
    full = program["batch"](reuse=False)
    traced = []
    bounded = program["batch"](reuse=False, bounded=True, period_trace=traced.append)
    assert bounded.run(requests) == full.run(requests) == [program["calculate"](n) for n in requests]
    assert [row["selector"] for row in traced] == requests
    assert traced[-1] == traced[-3]
    assert traced[-2]["last_required_by_group"] != traced[-3]["last_required_by_group"]
    assert all(row["path_last_required_upper_bound"] is None for row in traced)
    assert bounded.stats["period_work"]["omitted_group_periods"] > 0
    assert full.stats["period_work"]["omitted_group_periods"] == 0
    assert bounded.stats["period_work"]["processed_group_periods"] + bounded.stats["period_work"][
        "omitted_group_periods"] == full.stats["period_work"]["processed_group_periods"]
    assert bounded.run(requests[::-1]) == full.run(requests[::-1])
    assert bounded.run([lower + 1])[0] == bounded.run([lower + 7, lower + 1])[1]


def test_period_bounds_preserve_errors_and_later_observations(tmp_path):
    source = tmp_path / "source.xlsx"
    args, declaration = fixture(source, challenge=True)
    evidence = prepare_selector_evidence(source, *args, declaration)
    destination = tmp_path / "model.py"
    write_selector_model(source, destination, *args, evidence=evidence, bounded=True)
    program = runpy.run_path(str(destination))
    full = program["batch"](reuse=False)
    bounded = program["batch"](reuse=False, bounded=True)
    assert bounded.run([7, 8, 7]) == full.run([7, 8, 7])
    errors = []
    for model in (full, bounded):
        with pytest.raises(ZeroDivisionError) as error:
            model.run([17])
        errors.append(str(error.value))
    assert errors[0] == errors[1] and "H18" in errors[0]
    assert bounded.run([8]) == full.run([8])




def formal_fixture(folder, *, branch_catalog=None, terminal=False, maximum=13, neutral_true=False, saved_only=False):
    from contextlib import closing
    import json

    from openpyxl import load_workbook

    from excel_parity_support import build_plan, cell, read_source, source_programs
    from test_calculation_scope import bound_model, calculation, input_value
    from excel_to_act.schemas.step3_ontology import ModelOntology
    from excel_to_act.steps import calculation_plan, conversion_workflow
    from excel_to_act.steps.step3.operators import branch_catalog as build_branch_catalog
    from excel_to_act.steps.step4.modular_bundle import build_modular_bundle_files
    from excel_to_act.steps.step4.modular_compiler import bind_ontology

    raw_extents = {"boundary": "M!A1", "lag": "M!B1"}
    output_extents = {"events": "M!A5:A28", "total": "M!A3"}
    guard = "=IF(ROW()-4>$A$1+$B$1,0,40)" if neutral_true else "=IF(ROW()-4<=$A$1+$B$1,40,0)"
    calcs = {
        "events": calculation("M!A5:A28", ("M!A5:A28", guard), time_origin=5),
        "total": calculation("M!A3", ("M!A3", "=SUM(A5:A28)")),
    }
    outputs = {"total": "total"}
    if terminal:
        output_extents["lookback"] = "M!C3"
        calcs["lookback"] = calculation("M!C3", ("M!C3", "=A28+A5"))
        outputs["lookback"] = "lookback"
    declared = {"boundary": (0, maximum), "lag": (0, 3)}
    design, binding = bound_model(folder, {
        key: input_value(address, axis, declared[key], values=(initial,))
        for (key, address), axis, initial in zip(raw_extents.items(), ("policy", "scenario"), (2, 0), strict=True)
    }, calcs, outputs)
    source = folder / "public-scope.xlsx"
    analysis = calculation_plan.build_plan(design, binding)
    _, trace = read_source(source, [output_extents[key] for key in outputs])
    semantic, _ = build_plan(trace, raw_extents, output_extents)
    if branch_catalog == "bound":
        # Source families and approved equation families need not have the same ID.
        for mapping in semantic["source_mappings"]:
            mapping["source_family_id"] = "source_" + mapping["source_family_id"]
        for variable in semantic["variables"]:
            for segment in variable.get("equation_segments", []):
                segment["source_family_ids"] = ["source_" + name for name in segment["source_family_ids"]]
        for stage in semantic["execution_plan"]["passes"]:
            stage["source_family_ids"] = ["source_" + name for name in stage["source_family_ids"]]
    profile = {"source_sha256": binding["source_sha256"], "families": [
        {"family_id": item["source_family_id"], "member_count": item["member_count"],
         "source_members": item["source_members"]} for item in semantic["source_mappings"]]}
    paths = {}
    for name, document in (("semantic", semantic), ("profile", profile), ("trace", trace)):
        path = folder / (name + ".json")
        path.write_text(json.dumps(document), encoding="utf-8")
        paths[name] = path
    hashes = {
        "semantic_plan_sha256": conversion_workflow.hash_file(paths["semantic"]),
        "source_profile_sha256": conversion_workflow.hash_file(paths["profile"]),
        "trace_sha256": conversion_workflow.hash_file(paths["trace"]),
    }
    interface = {
        "schema_version": "step3.tool_interface.v1", "contract_readiness": {"status": "defined"},
        "bindings": {"source": {"workbook_sha256": binding["source_sha256"]},
                     "design": {"sha256": binding["design_sha256"]},
                     "input_boundary": {"kind": "synthetic_research", "version": "issue157"}},
        "support_domain": {"status": "fixed_trace", "active_trace_sha256": hashes["trace_sha256"],
                           "external_policy": {}},
        "objects": [
            {"variable_id": key, "logical_name": key, "mutability": "mutable", "shape": [], "axes": [],
             "value_type": "integer", "required": True, "default_policy": {"status": "none"},
             "allowed_range": {"status": "declared", "minimum": minimum, "maximum": maximum}}
            for key, (minimum, maximum) in declared.items()],
        "outputs": {"properties": {}},
        "source_provenance": {"inputs": {key: {"role": "source_raw"} for key in raw_extents}},
    }
    with closing(load_workbook(source)) as book:
        raw = {address: cell(book, address).value for address in raw_extents.values()}
    target_addresses = [output_extents[key] for key in outputs]
    programs = source_programs(trace)
    if branch_catalog == "bound":
        design["ontology"]["semantic_plan_sha256"] = hashes["semantic_plan_sha256"]
        typed = ModelOntology.model_validate(design["ontology"])
        indexed = {**semantic, "variables": {item["variable_id"]: item for item in semantic["variables"]}}
        programs = bind_ontology(typed, indexed, hashes["semantic_plan_sha256"])
        branch_catalog = build_branch_catalog(typed)
    build_modular_bundle_files(
        semantic_plan=semantic, source_profile=profile, trace=trace, raw_source_values=raw, source_path=source,
        semantic_plan_path=paths["semantic"], source_profile_path=paths["profile"], semantic_map_path=paths["semantic"],
        revision_dir=folder / "generated", target_names=target_addresses, path_coverage={},
        source_sha256=binding["source_sha256"], design_sha256=binding["design_sha256"],
        **hashes, trace_path=paths["trace"], trace_source="public synthetic trace", scenario_ids=[],
        variable_interface=None if saved_only else interface, programs=programs, branch_catalog=branch_catalog,
        scenario_guard=raw if saved_only else None,
        calculation_plan=analysis, constraint_binding={**binding, **hashes},
    )
    return folder / "generated" / "bundle", target_addresses


@pytest.mark.parametrize(("terminal", "branches"), [(False, False), (True, False), (False, True)])
def test_bounded_modular_bundle_preserves_outputs_and_observations(tmp_path, terminal, branches):
    import json
    import subprocess
    import sys

    bundle, targets = formal_fixture(tmp_path, terminal=terminal, branch_catalog={"sites": {}} if branches else None)
    script = """
import json
import model

if __name__ == '__main__':
    requests = [dict(case_id=str(i), inputs={
        'boundary': {'values': boundary, 'axes': []}, 'lag': {'values': lag, 'axes': []}}, external_data={})
        for i, (boundary, lag) in enumerate(((0, 0), (1, 0), (11, 1), (13, 3), (1, 0)))]
    stats, full_stats, parallel_stats, with_cells_stats, ordinary = {}, {}, {}, {}, {}
    full = model.run_batch(requests, include_cells=False, stats=full_stats, track_periods=True)
    assert model.run_batch(requests, include_cells=False, stats=ordinary) == full
    assert set(ordinary) == set(full_stats) - {'period_work'}
    assert ordinary['request_reuses'] == 1
    cut = model.run_batch(requests, include_cells=False, bounded=True, stats=stats)
    parallel = model.run_batch(requests[::-1], include_cells=False, bounded=True, stats=parallel_stats, workers=2)
    tracked_parallel_stats = {}
    assert model.run_batch(requests, include_cells=False, track_periods=True, workers=2,
                           stats=tracked_parallel_stats) == full
    assert tracked_parallel_stats["period_work"] == full_stats["period_work"]
    with_cells = model.run_batch(requests, bounded=True, stats=with_cells_stats)
    assert cut == full and parallel == full[::-1]
    assert with_cells == model.run_batch(requests)
    print(json.dumps([cut, stats, full_stats, parallel_stats, with_cells_stats]))
"""
    runner = tmp_path / "run.py"
    runner.write_text(f"import sys\nsys.path.insert(0, {str(bundle)!r})\n" + script,
                      encoding="utf-8")
    result = subprocess.run([sys.executable, "-I", "-B", str(runner)], cwd=tmp_path, text=True,
                            capture_output=True)
    assert result.returncode == 0, result.stderr
    rows, candidate, full, parallel, details = json.loads(result.stdout)
    assert [row["targets"][targets[0]] for row in rows] == [0, 40, 480, 640, 40]
    work = candidate["period_work"]
    if branches:
        assert work["processed_group_periods"] == 96 and work["omitted_group_periods"] == 0
        assert all("observable_branches" in entry["retention_reasons"] for entry in work["requests"])
        assert all(entry["path_last_required_upper_bound"] is None for entry in work["requests"])
        return
    assert work["processed_group_periods"] == 29
    assert work["omitted_group_periods"] == 67
    assert full["period_work"]["processed_group_periods"] == 96
    assert parallel["period_work"]["omitted_group_periods"] == 67
    assert details["period_work"]["omitted_group_periods"] == 0
    assert [row["path_last_required_upper_bound"] for row in work["requests"]] == (
        [None] * 5 if terminal else [0, 1, 12, 16, 1])


@pytest.mark.parametrize("rust", [False, True])
def test_unproved_selector_export_traces_the_original_stream(tmp_path, monkeypatch, rust):
    import json
    import shutil
    import subprocess
    import sys

    from tools.research.issue157 import fixtures

    rustc = shutil.which("rustc") if rust else None
    if rust and rustc is None:
        pytest.skip("requires rustc to check generated diagnostics")
    monkeypatch.setattr(fixtures, "PROJECTION", 24)
    source = tmp_path / "source.xlsx"
    args, _ = fixture(source, loan=True)
    commands = []
    for name, bounded in (("normal", False), ("requested", True)):
        model = tmp_path / (name + (".rs" if rust else ".py"))
        write_selector_model(source, model, *args, bounded=bounded)
        if bounded:
            assert "no_verified_selector_coordinates" in model.read_text("utf-8").splitlines()[0]
        if rust:
            binary = tmp_path / (name + ".exe")
            subprocess.run([rustc, "--edition", "2021", "-Awarnings", str(model), "-o", str(binary)], check=True)
            commands.append([str(binary)])
        else:
            commands.append([sys.executable, "-B", str(model)])

    normal, requested = commands
    options = ["--batch", "0", "--bounded", "--period-trace"]
    records = [{"selector": n, "last_required_by_group": [], "path_last_required_upper_bound": None,
                "retention_reasons": ["no_verified_selector_coordinates"]} for n in (7, 8, 7)]

    def run(command, inputs):
        return subprocess.run(command, input=inputs, text=True, capture_output=True)

    legacy = run(normal + options, "7\n8\n7\n")
    silent = run(requested, "7\n8\n7\n")
    summarized = run(requested + options[:-1], "7\n8\n7\n")
    tracked = run(requested + options, "7\n8\n7\n")
    assert legacy.returncode == silent.returncode == summarized.returncode == tracked.returncode == 0
    assert tracked.stdout == summarized.stdout == silent.stdout == legacy.stdout
    assert silent.stderr == legacy.stderr == ""
    summary = {"period_work": {"processed_group_periods": 0, "omitted_group_periods": 0,
                               "last_request_bounds": [], "path_last_required_upper_bound": None,
                               "retention_reasons": ["no_verified_selector_coordinates"], "enabled": False}}
    assert [json.loads(line) for line in summarized.stderr.splitlines()] == [summary]
    assert [json.loads(line) for line in tracked.stderr.splitlines()] == [*records, summary]

    failed = run(requested + options, "7\n25\n8\n")
    original_failure = run(normal, "7\n25\n8\n")
    assert failed.returncode != 0 and original_failure.returncode != 0
    assert failed.stdout == original_failure.stdout == legacy.stdout.splitlines(keepends=True)[0]
    assert json.loads(failed.stderr.splitlines()[0]) == records[0]
    assert "period_work" not in failed.stderr
    error = "assertion failed" if rust else "invalid selector"
    assert error in failed.stderr and error in original_failure.stderr


@pytest.mark.parametrize("neutral_true", [False, True])
def test_typed_v2_bundle_reconstructs_branch_hits_across_approved_short_and_long_requests(tmp_path, neutral_true):
    import json
    import subprocess
    import sys

    bundle, _ = formal_fixture(tmp_path, branch_catalog="bound", maximum=26, neutral_true=neutral_true)
    constraints = json.loads((bundle / "execution_constraints.json").read_bytes())
    terminate = constraints["base"]["candidates"]["terminate"]
    assert terminate["eligible"] == []  # The Step 4 static guarantee still covers the entire domain.
    assert terminate["effective"]["scope"] == "path"
    script = """
import json
import model

requests = [dict(case_id=str(term), inputs={
    'boundary': {'values': term, 'axes': []}, 'lag': {'values': 0, 'axes': []}}, external_data={})
    for term in (0, 1, 13, 24, 26)]
stats = {}
rows = model.run_batch(requests, include_cells=False, bounded=True, stats=stats)
assert rows == model.run_batch(requests, include_cells=False)
assert model.run_batch(requests, bounded=True) == model.run_batch(requests)

shared = {'consumer_note': 'keep'}
model.run_batch(requests[1:2], include_cells=False, bounded=True, stats=shared)
assert shared['period_work']['requests'][0]['case_id'] == '1'
assert shared['period_work']['omitted_group_periods'] == 23
before = json.dumps(shared, sort_keys=True)
try:
    model.run_batch([requests[0], requests[0]], include_cells=False, stats=shared)
except model.runtime.CalculationBlocked:
    assert json.dumps(shared, sort_keys=True) == before
else:
    raise AssertionError('invalid batch succeeded')
ordinary = model.run_batch(requests[3:4], include_cells=False, stats=shared)
assert ordinary[0]['targets'] == {'M!A3': 960}
assert 'period_work' not in shared and shared['consumer_note'] == 'keep'
assert shared['workers_used'] == 1 and shared['request_reuses'] == 0
model.run_batch(requests[2:3], include_cells=False, bounded=True, stats=shared)
assert shared['consumer_note'] == 'keep'
assert shared['period_work']['requests'][0]['case_id'] == '13'
assert shared['period_work']['processed_group_periods'] == 13
assert shared['period_work']['omitted_group_periods'] == 11
print(json.dumps([rows, stats]))
"""
    script = f"import sys\nsys.path.insert(0, {str(bundle)!r})\n" + script
    rows, stats = json.loads(subprocess.check_output([sys.executable, "-I", "-B", "-c", script], text=True))
    work = stats["period_work"]
    assert (work["processed_group_periods"], work["omitted_group_periods"]) == (62, 58)
    assert [entry["path_last_required_upper_bound"] for entry in work["requests"]] == [0, 1, 13, 24, 24]
    assert [list(row["branch_hits"].values()) for row in rows] == (
        [[1], [3], [3], [2], [2]] if neutral_true else [[2], [3], [3], [1], [1]])


def test_recomputing_persisted_calculation_plan_preserves_existing_generation_approval(tmp_path):
    from test_calculation_scope import approved_workflow, event_model
    from excel_to_act.steps import calculation_plan, conversion_workflow as workflow

    design, binding = event_model(tmp_path, 2)
    root = approved_workflow(tmp_path, design, binding)
    manifest, design_rev = workflow.require_stage_approved(root, 3)
    design = workflow.read_json(root / design_rev["artifact"]["json"])
    saved = calculation_plan.design_plan(manifest, design_rev, design)
    for spec in saved["scope_evidence"]["inputs"].values():
        spec.pop("period_domain", None)
    plan = calculation_plan.save_plan(root, manifest, saved, design["ontology"])
    artifact = plan["artifact"]
    workflow.append_stage_artifact(
        root, 4, "model.json", {}, "Previously generated synthetic model",
        input_stages={3: design_rev["artifact"]},
        input_files={f"calculation_plan_{kind}": root / artifact[kind]
                     for kind in calculation_plan.artifact_kinds(plan)},
    )
    for role in ("agent", "human"):
        workflow.record_decision(root, 4, role, "approve", "Synthetic fixture")
    recomputed = calculation_plan.calculate(root)
    assert recomputed["revision"] == plan["revision"]
    assert recomputed["artifact"] == artifact
    workflow.require_stage_approved(root, 4)


def test_rust_period_diagnostics_match_python_for_earlier_unproved_request(tmp_path, monkeypatch):
    import json
    import shutil
    import subprocess

    from openpyxl import load_workbook
    from tools.research.issue157 import fixtures

    if (rustc := shutil.which("rustc")) is None:
        pytest.skip("requires rustc to check generated diagnostics")
    monkeypatch.setattr(fixtures, "PROJECTION", 24)
    source = tmp_path / "source.xlsx"
    args, declaration = fixture(source, loan=True)
    book = load_workbook(source)
    book.active["A4"] = 1.5
    book.save(source)
    book.close()
    proof = prepare_selector_evidence(source, *args, declaration)
    python, rust, executable = (tmp_path / name for name in ("model.py", "model.rs", "model.exe"))
    for model in (python, rust):
        write_selector_model(source, model, *args, evidence=proof, bounded=True)
    subprocess.run([rustc, "--edition", "2021", "-Awarnings", str(rust), "-o", str(executable)], check=True)
    result = subprocess.run([str(executable), "--batch", "0", "--bounded", "--period-trace"], text=True,
                            input="7\n8\n", capture_output=True, check=True)
    traces = []
    program = runpy.run_path(str(python))
    batch = program["batch"](reuse=False, bounded=True, period_trace=traces.append)
    assert [json.loads(line) for line in result.stdout.splitlines()] == batch.run([7, 8])
    first, second, summary = [json.loads(line) for line in result.stderr.splitlines()]
    for observed, expected in zip((first, second), traces, strict=True):
        assert observed == json.loads(json.dumps(expected))
    assert first["retention_reasons"] == ["unproved_whole_path_bound", "effective_input_outside_bound_domain"]
    assert second["retention_reasons"] == ["unproved_whole_path_bound"]
    assert summary["period_work"]["retention_reasons"] == batch.stats["period_work"]["retention_reasons"]
    default = subprocess.run([str(executable), "--batch", "0"], text=True, input="7\n8\n", capture_output=True, check=True)
    assert len(default.stderr.splitlines()) == 1


def test_bounded_saved_scenario_uses_checked_bundle_without_variable_override(tmp_path):
    import json
    import subprocess
    import sys

    bundle, _ = formal_fixture(tmp_path, branch_catalog="bound", maximum=26, saved_only=True)
    program = """
import json
import model

stats = {}
plain = model.run_model()
cut = model.run_model(bounded=True, include_cells=False, stats=stats)
assert cut == model.run_model(include_cells=False)
assert plain == model.run_model(bounded=True)
assert len(plain['cells']) == 25 and 'cells' not in cut
assert plain['targets'] == cut['targets'] == {'M!A3': 80}
assert plain['branch_hits'] == cut['branch_hits'] == {'events:1:if': 3}
print(json.dumps(stats['period_work']))
"""
    runner = f"import sys\nsys.path.insert(0, {str(bundle)!r})\n" + program
    work = json.loads(subprocess.check_output([sys.executable, "-I", "-B", "-c", runner], text=True))
    assert (work["processed_group_periods"], work["omitted_group_periods"]) == (2, 22)
    assert work["path_last_required_upper_bound"] == 2

    source = bundle / "source_values.json"
    source.write_bytes(source.read_bytes() + b"\n")
    failure = subprocess.run([sys.executable, "-B", "-E", "-S", str(bundle / "model.py"), "--bounded",
                              "--out", str(tmp_path / "changed.json")], text=True, capture_output=True)
    assert failure.returncode != 0 and "bundle asset changed: source_values.json" in failure.stderr


@pytest.mark.parametrize("saved_only", [True, False])
def test_bounded_models_use_their_own_formulas_in_one_process(tmp_path, saved_only):
    import subprocess
    import sys

    ordinary, terminal = tmp_path / "ordinary", tmp_path / "terminal"
    ordinary.mkdir()
    terminal.mkdir()
    first, _ = formal_fixture(ordinary, branch_catalog="bound", saved_only=saved_only)
    second, _ = formal_fixture(terminal, branch_catalog="bound", saved_only=saved_only, terminal=True)
    program = """
from importlib.util import module_from_spec, spec_from_file_location
from pathlib import Path
import sys


def load(path):
    spec = spec_from_file_location(path.parent.parent.name, path / 'model.py')
    loaded = module_from_spec(spec)
    sys.path.insert(0, str(path))
    try:
        spec.loader.exec_module(loaded)
        return loaded
    finally:
        sys.path.pop(0)


paths = [Path(value) for value in sys.argv[1:]]
expected = ({'M!A3': 80}, {'M!A3': 80, 'M!C3': 40})
if paths[0].parent.parent.name == 'terminal':
    expected = expected[::-1]
first = load(paths[0])
sys.path.insert(0, str(paths[0]))
try:
    assert first.run_model()['targets'] == expected[0]
finally:
    sys.path.pop(0)

for model, targets in zip((first, load(paths[1]), first), (*expected, expected[0]), strict=True):
    sys.path.insert(0, str(Path(model.__file__).parent))
    try:
        for bounded, counts in ((True, (2, 22)), (False, (24, 0))):
            stats = {}
            if model.VARIABLE_CONTRACT_SHA256 is None:
                result = model.run_model(bounded=bounded, include_cells=False, stats=stats)
            else:
                request = {'case_id': 'same-source', 'inputs': {
                    'boundary': {'values': 2, 'axes': []}, 'lag': {'values': 0, 'axes': []}}, 'external_data': {}}
                result, = model.run_batch([request], bounded=bounded, include_cells=False,
                                          stats=stats, track_periods=True)
            assert result['targets'] == targets, result['targets']
            assert result['branch_hits'] == {'events:1:if': 3}
            work = stats['period_work']
            assert (work['processed_group_periods'], work['omitted_group_periods']) == counts
    finally:
        sys.path.pop(0)
"""
    for left, right in ((first, second), (second, first)):
        output = subprocess.run([sys.executable, "-I", "-B", "-c", program, str(left), str(right)],
                                text=True, capture_output=True)
        assert output.returncode == 0, output.stderr


def test_execution_path_capture_preserves_public_result_bytes(tmp_path):
    import json
    import subprocess
    import sys
    from contextlib import closing

    from excel_to_act.steps.step3.calculation import FormulaEvaluator
    from excel_to_act.steps.step5.workflow import _execution_path_comparison

    bundle, _ = formal_fixture(tmp_path, branch_catalog="bound", saved_only=True)
    ordinary, observed, evidence = (
        tmp_path / name for name in ("ordinary.json", "observed.json", "paths.json")
    )
    command = [
        sys.executable,
        "-I",
        "-B",
        "-c",
        "import runpy,sys; sys.path.insert(0,sys.argv[1]); "
        "sys.argv=sys.argv[2:]; runpy.run_path(sys.argv[0],run_name='__main__')",
        str(bundle),
        str(bundle / "model.py"),
        "--out",
    ]
    subprocess.run([*command, str(ordinary)], check=True)
    subprocess.run([*command, str(observed), "--execution-paths", str(evidence)], check=True)
    assert observed.read_bytes() == ordinary.read_bytes()
    model = json.loads(observed.read_bytes())
    with closing(FormulaEvaluator(tmp_path / "public-scope.xlsx")) as evaluator:
        evaluator.evaluate_cell("M", 3, 1)
        trace = evaluator.execution_path_evidence()
    manifest = json.loads((bundle / "model_manifest.json").read_bytes())
    result, differences = _execution_path_comparison(
        manifest,
        trace,
        model | {"execution_paths": json.loads(evidence.read_bytes())},
        model["cells"],
    )
    assert not differences, differences
    assert result["status"] == "verified"
    assert result["observations"] == 24


@pytest.mark.parametrize("incompatible", ["modular_runtime", "input_adapter"])
@pytest.mark.parametrize("saved_only", [True, False])
def test_bounded_model_rejects_incompatible_loaded_support(tmp_path, incompatible, saved_only):
    import subprocess
    import sys

    bundle, _ = formal_fixture(tmp_path, branch_catalog="bound", saved_only=saved_only)
    loaded = tmp_path / "older_support"
    loaded.mkdir()
    (loaded / "source_values.json").write_bytes((bundle / "source_values.json").read_bytes())
    for dependency in ("modular_runtime", "input_adapter"):
        filename = dependency + ".py"
        data = (bundle / filename).read_bytes()
        if dependency == incompatible:
            data += (b"\ndel period_stop\n" if dependency == "modular_runtime" else
                     b"\n# Different archive revision.\n")
        (loaded / filename).write_bytes(data)
    program = """
import sys

sys.path.insert(0, sys.argv[1])
import input_adapter
sys.path[0] = sys.argv[2]
import model

for detail in (True, False):
    row = model.run_model(include_cells=detail)
    assert row['targets'] == {'M!A3': 80}
    assert row['branch_hits'] == {'events:1:if': 3}
    assert ('cells' in row) is detail

request = {'case_id': 'term-2', 'inputs': {
    'boundary': {'values': 2, 'axes': []}, 'lag': {'values': 0, 'axes': []}}, 'external_data': {}}
if model.VARIABLE_CONTRACT_SHA256 is not None:
    for detail in (True, False):
        ordinary_stats = {}
        row, = model.run_batch([request], include_cells=detail, stats=ordinary_stats)
        assert row['targets'] == {'M!A3': 80}
        assert ('cells' in row) is detail
        assert 'period_work' not in ordinary_stats

for bounded in (True, False):
    stats = {}
    try:
        if model.VARIABLE_CONTRACT_SHA256 is None:
            model.run_model(bounded=bounded, include_cells=False, stats=stats)
        else:
            model.run_batch([request], bounded=bounded, include_cells=False, stats=stats, track_periods=True)
    except model.runtime.CalculationBlocked as error:
        assert sys.argv[3] in str(error), str(error)
        assert 'fresh Python process' in str(error), str(error)
    else:
        raise AssertionError('explicit period mode accepted incompatible loaded support')
    assert stats == {}
"""
    output = subprocess.run([sys.executable, "-I", "-B", "-c", program,
                             str(loaded), str(bundle), incompatible], text=True, capture_output=True)
    assert output.returncode == 0, output.stderr
