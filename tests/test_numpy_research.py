"""Exercise the opt-in research path through generated standalone models."""

import json
from pathlib import Path
import runpy
import shutil
import subprocess
import sys

import pytest
from openpyxl import Workbook

from excel_to_act.steps.step4.selector_model import write_selector_model


def test_selector_arrays_execute_sparse_requests_in_order(tmp_path):
    pytest.importorskip("numpy")
    source = tmp_path / "source.xlsx"
    workbook = Workbook()
    sheet = workbook.active
    sheet["A1"] = 1
    sheet["B1"] = "=A1*2"
    sheet["B2"] = "=B1+3"
    sheet["B3"] = "=SUM(B1:B2)"
    workbook.save(source)
    workbook.close()
    model = tmp_path / "model.py"
    write_selector_model(source, model, "Sheet!A1", ["Sheet!B3"], 1, 9, research_variant="numpy")
    source.unlink()
    functions = runpy.run_path(str(model))
    selectors = [9, 1, 9, 5, 3]
    stats = {}
    rows = functions["run_batch"](
        selectors, research_variant="numpy-required", stats=stats, block_rows=3
    )
    assert rows == [functions["calculate"](selector) for selector in selectors]
    assert stats["numpy"]["array_rows"] == len(selectors)
    assert stats["numpy"]["block_rows"] == [3, 2]


@pytest.mark.parametrize("loaded", [False, True], ids=("failed-import", "successful-import"))
def test_numpy_fallback_requires_current_scalar_memory_budget(tmp_path, monkeypatch, loaded):
    from types import SimpleNamespace

    source = tmp_path / "source.xlsx"
    workbook = Workbook()
    workbook.active["A1"] = 1
    workbook.active["B1"] = "=A1*2"
    workbook.save(source)
    workbook.close()
    standalone = tmp_path / "model.py"
    write_selector_model(
        source, standalone, "Sheet!A1", ["Sheet!B1"], 1, 3, research_variant="numpy"
    )
    source.unlink()
    run = runpy.run_path(str(standalone))["run_batch"]
    namespace = run.__globals__
    attempted = False
    cap = 512 * 1024**2

    def snapshot():
        accounted = 2 * cap if attempted else 64 * 1024**2
        return {
            "version": namespace["BUDGET_VERSION"],
            "unit": "bytes",
            "available_bytes": 4 * 1024**3,
            "accounted_bytes": accounted,
            "granularity_bytes": 4096,
            "background_drop_bytes": 0,
            "limits": {"container_memory_0": (accounted, cap)},
            "accounting": "fixture",
        }

    def dependency(*_args):
        nonlocal attempted
        attempted = True
        if not loaded:
            raise namespace["ArrayUnsupported"]("numpy_unavailable")
        return SimpleNamespace(__version__="2.6.0")

    monkeypatch.delitem(sys.modules, "numpy", raising=False)
    monkeypatch.setitem(namespace, "memory_snapshot", snapshot)
    monkeypatch.setitem(namespace, "numpy_dependency", dependency)
    with pytest.raises(ValueError, match="existing_usage_exceeds_limit"):
        run([1, 2], research_variant="numpy")
    assert attempted


def test_verified_selector_numpy_keeps_source_binding_and_order(tmp_path):
    pytest.importorskip("numpy")
    from excel_to_act.steps.step4.selector_evidence import prepare_selector_evidence
    from test_selector_evidence import _workbook

    source = tmp_path / "shipping.xlsx"
    args, declaration, expected = _workbook(source, shifted=True)
    evidence = prepare_selector_evidence(source, *args, declaration)
    standalone = tmp_path / "model.py"
    write_selector_model(source, standalone, *args, evidence=evidence, research_variant="numpy")
    source.unlink()
    model = runpy.run_path(str(standalone))
    assert model["NUMPY_RESEARCH"]["constraints_sha256"] == evidence["constraints_sha256"]
    requests = [10, 7, 8, 10, 9]
    with model["batch"]() as scalar:
        reference = scalar.run(requests)
    stats = {}
    result = model["run_batch"](
        requests, research_variant="numpy-required", stats=stats, block_rows=3
    )
    assert json.dumps(result) == json.dumps(reference)
    assert result == [expected[request - 7] for request in requests]
    assert stats["numpy"]["array_rows"] == 5 and stats["numpy"]["index_reads"] > 0


def test_selector_replay_reports_the_first_requests_nonfinite_result(tmp_path):
    pytest.importorskip("numpy")
    source = tmp_path / "overflow.xlsx"
    workbook = Workbook()
    sheet = workbook.active
    sheet["A1"] = 1
    sheet["B1"] = "=IF(A1=1,(1+10)^200*(1+10)^200,1/(A1-2))"
    workbook.save(source)
    workbook.close()
    standalone = tmp_path / "model.py"
    write_selector_model(
        source, standalone, "Sheet!A1", ["Sheet!B1"], 1, 3, research_variant="numpy"
    )
    source.unlink()
    model = runpy.run_path(str(standalone))
    with pytest.raises(ValueError, match="^non-finite output$"):
        model["run_model"]({"Sheet!A1": 1})
    with pytest.raises(ValueError, match="^non-finite output$"):
        model["run_batch"]([1, 2], research_variant="numpy-required")
    with pytest.raises(ValueError, match="^non-finite output$"):
        model["run_batch"]([1, 2], research_variant="numpy")


def test_formal_budget_admits_only_materializable_external_results(monkeypatch):
    from excel_to_act.steps.step4 import modular_runtime, numpy_research, resource_budget
    from excel_to_act.steps.step4.modular_bundle import _value_checks_source

    # Load the same adapter and result encoder used in the detached bundle.
    monkeypatch.setitem(sys.modules, "modular_runtime", modular_runtime)
    namespace = {**vars(resource_budget), **vars(numpy_research)}
    adapter = Path(numpy_research.__file__).with_name("numpy_formal.py").read_text(encoding="utf-8")
    exec(adapter, namespace)
    exec(_value_checks_source(), namespace)
    requests, vector_length = 400, 2500
    process_bytes, headroom = 200 * 1024**2, 6 * 1024**2
    namespace["memory_snapshot"] = lambda: {
        "version": resource_budget.BUDGET_VERSION,
        "unit": "bytes",
        "available_bytes": 4 * 1024**3,
        "accounted_bytes": process_bytes,
        "granularity_bytes": 4096,
        "background_drop_bytes": 0,
        "limits": {},
        "accounting": "fixture",
    }
    layout = {
        "raw_bindings": [{"variable_id": "input"}],
        "formula_cells": [{"variable_id": "output"}],
        "target_bindings": {"Answer": "output"},
        "external_bindings": [{"variable_id": "rates", "shape": [vector_length]}],
        "variable_shapes": {"input": [], "output": [], "rates": [vector_length]},
    }
    rates = [0.01] * vector_length
    copies = [namespace["_json_value"](rates) for _ in range(requests)]
    assert len({id(copy) for copy in copies}) == requests
    assert sum(map(sys.getsizeof, copies)) > headroom
    for include_cells in (False, True):
        with pytest.raises(ValueError, match="memory budget rejected formal batch"):
            namespace["formal_memory"](
                layout, requests, 1, include_cells, 0, process_bytes + headroom
            )
        _, _, roomy = namespace["formal_memory"](
            layout, requests, 1, include_cells, 0, process_bytes + 512 * 1024**2
        )
        assert roomy["reason"] == "admitted"


def _isolated(directory, script, *, stdlib=False):
    program = directory / "check.py"
    program.write_text(script, encoding="utf-8")
    options = ["-S"] if stdlib else []
    child = subprocess.run(
        [sys.executable, "-I", "-B", *options, program],
        cwd=directory,
        text=True,
        capture_output=True,
        timeout=120,
    )
    assert child.returncode == 0, child.stdout + child.stderr
    return child.stdout


@pytest.mark.parametrize(
    ("formula", "fixed", "typed_inputs", "inputs", "answers", "fallback"),
    [
        (
            "=IF(A1>0,SUM(C1),0+0)",
            {"C1": 2},
            {"A1": 3},
            [(-1.0,), (-2.0,), (3.0,)],
            [0.0, 0.0, 2.0],
            None,
        ),
        (
            "=SUM(IF(A1,B1,C1),3)",
            {},
            {"A1": 3, "B1": False, "C1": True},
            [(0.0, False, True), (0.0, False, False), (3.0, True, False)],
            [3.0, 3.0, 3.0],
            None,
        ),
        (
            "=SUM(IF(A1,B1,TRUE),3)",
            {},
            {"A1": 3, "B1": False},
            [(0.0, False), (0.0, True), (3.0, True)],
            [4.0, 4.0, 3.0],
            "mixed_if_reference_origin",
        ),
    ],
    ids=("compact-source-literal", "referenced-booleans", "mixed-origins"),
)
def test_formal_array_reference_boundary(
    tmp_path, formula, fixed, typed_inputs, inputs, answers, fallback
):
    pytest.importorskip("numpy")
    from excel_parity_support import build_plan, read_source
    from excel_to_act.steps.step4.modular_bundle import build_modular_bundle_files

    source = tmp_path / "reference.xlsx"
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Main"
    for address, value in (typed_inputs | fixed | {"D1": formula, "E1": "=A1*2"}).items():
        sheet[address] = value
    workbook.save(source)
    workbook.close()
    outputs = {"answer": "Main!D1", "check": "Main!E1"}
    targets = list(outputs.values())
    _, trace = read_source(source, targets)
    raw = {name: f"Main!{name}" for name in typed_inputs}
    plan, _ = build_plan(trace, raw, outputs)
    plan["adapter_source_literals"] = [f"Main!{name}" for name in fixed]
    source_hash = trace["source_sha256"]
    profile = {
        "source_sha256": source_hash,
        "families": [
            {
                "family_id": item["source_family_id"],
                "member_count": item["member_count"],
                "source_members": item["source_members"],
            }
            for item in plan["source_mappings"]
        ],
    }
    interface = {
        "schema_version": "step3.tool_interface.v1",
        "contract_readiness": {"status": "defined"},
        "bindings": {
            "source": {"workbook_sha256": source_hash},
            "design": {},
            "input_boundary": {},
        },
        "support_domain": {
            "status": "fixed_trace",
            "active_trace_sha256": "t" * 64,
            "external_policy": {},
        },
        "objects": [
            {
                "variable_id": name,
                "logical_name": name,
                "mutability": "mutable",
                "shape": [],
                "axes": [],
                "value_type": "boolean" if type(value) is bool else "number",
                "required": True,
                "default_policy": {"status": "none"},
                "allowed_range": {"status": "unbounded"},
            }
            for name, value in typed_inputs.items()
        ],
        "source_provenance": {"inputs": {name: {"role": "source_raw"} for name in raw}},
        "outputs": {"properties": {}},
    }
    built = build_modular_bundle_files(
        semantic_plan=plan,
        source_profile=profile,
        trace=trace,
        raw_source_values={f"main!{name}": value for name, value in (typed_inputs | fixed).items()},
        source_path=source,
        semantic_plan_path=tmp_path / "plan.json",
        source_profile_path=tmp_path / "profile.json",
        semantic_map_path=tmp_path / "map.json",
        revision_dir=tmp_path / "generated",
        target_names=targets,
        path_coverage={},
        source_sha256=source_hash,
        design_sha256="d" * 64,
        semantic_plan_sha256="p" * 64,
        source_profile_sha256="f" * 64,
        trace_sha256="t" * 64,
        trace_path=tmp_path / "trace.json",
        trace_source="synthetic reference fixture",
        scenario_ids=[],
        variable_interface=interface,
        research_variant="numpy",
    )
    source.unlink()
    bundle = Path(built["bundle"])
    requests = [
        {
            "case_id": str(i),
            "inputs": {
                name: {"axes": [], "values": value} for name, value in zip(raw, row, strict=True)
            },
            "external_data": {},
        }
        for i, row in enumerate(inputs)
    ]
    (bundle / "requests.json").write_text(
        json.dumps([requests, answers, fallback]), encoding="utf-8"
    )
    _isolated(
        bundle,
        """
import json
from pathlib import Path
import sys

sys.path.insert(0, str(Path(__file__).parent))
import model

requests, answers, reason = json.loads(Path("requests.json").read_bytes())
scalar = model.run_batch(requests, include_cells=False)
assert [row["targets"]["Main!D1"] for row in scalar] == answers
stats = {}
option = dict(include_cells=False, block_rows=3)
optional = model.run_batch(requests, research_variant="numpy", stats=stats, **option)
assert json.dumps(optional) == json.dumps(scalar)
if reason is None:
    forced = model.run_batch(requests, research_variant="numpy-required", **option)
    assert json.dumps(forced) == json.dumps(scalar)
    assert stats["numpy"]["array_rows"] == len(requests)
    assert stats["numpy"]["blocks"] == 1 and not stats["numpy"]["fallback_reasons"]
else:
    assert stats["numpy"]["fallback_reasons"] == {reason: len(requests)}
    assert stats["numpy"]["array_rows"] == 0
    try:
        model.run_batch(requests, research_variant="numpy-required", **option)
    except ValueError as exc:
        assert reason in str(exc), exc
    else:
        raise AssertionError("unsupported reference origin must reject forced execution")
""",
    )


def test_standalone_selector_loan_preserves_recurrence_branches_and_errors(tmp_path):
    pytest.importorskip("numpy")
    source = tmp_path / "loan.xlsx"
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Loan"
    for address, value in {
        "A1": 1,
        "B1": "=IF(A1<6,INDEX(Rates!A1:A5,A1),0)",
        "B2": "=IF(A1=1,ROUND(2.675,2),ROUND(-0.675,2))",
        "B3": "=IF(A1<6,12/(6-A1),0)",
        "C1": 100,
        "C2": "=C1*(1+B1)-B3+B2",
        "C3": "=C2*(1+B1)-B3",
        "D1": "=IF(A1=8,INDEX(Rates!A1:A5,A1),IF(A1=7,12/(A1-7),C3))",
        "D2": "=SUM(C2:C3)",
    }.items():
        sheet[address] = value
    rates = workbook.create_sheet("Rates")
    for rate in (0.01, 0.02, 0.03, 0.04, 0.05):
        rates.append([rate])
    workbook.save(source)
    workbook.close()
    isolated = tmp_path / "standalone"
    isolated.mkdir()
    args = (
        "Loan!A1",
        ["Loan!" + cell for cell in ("A1", "B1", "B2", "B3", "C2", "C3", "D1", "D2")],
        1,
        9,
    )
    write_selector_model(source, isolated / "scalar.py", *args)
    write_selector_model(source, isolated / "model.py", *args, research_variant="numpy")
    source.unlink()
    (isolated / "requests.json").write_text("[9, 1, 6, 5, 9]", encoding="utf-8")
    _isolated(
        isolated,
        """
from concurrent.futures import ProcessPoolExecutor
import json
from pathlib import Path
import sys

sys.path.insert(0, str(Path(__file__).parent))
import model
import scalar

def rejection(function):
    try:
        function()
    except (ValueError, ZeroDivisionError) as exc:
        return type(exc), str(exc)
    raise AssertionError("expected rejection")

if __name__ == "__main__":
    requests = json.loads(Path("requests.json").read_bytes())
    expected = [scalar.calculate(n) for n in requests]
    with ProcessPoolExecutor(2) as pool:
        assert json.dumps(list(pool.map(scalar.calculate, requests))) == json.dumps(expected)
    stats = {}
    got = model.run_batch(requests, research_variant="numpy-required", block_rows=3, stats=stats)
    assert json.dumps(got) == json.dumps(expected)
    assert type(got[1][0]) is int and type(got[1][1]) is float
    assert got[1][1:4] == [0.01, 2.68, 2.4]
    assert got[2][1:4] == [0.0, -0.68, 0.0]
    assert stats["numpy"]["array_rows"] == 5 and stats["numpy"]["block_rows"] == [3, 2]
    assert stats["numpy"]["index_reads"] == 2 and stats["numpy"]["branch_rows"] > 0
    assert json.dumps(model.run_batch(requests, stats=stats)) == json.dumps(expected)
    assert "numpy" not in stats
    for bad, reason in ((7, "active_division_by_zero"), (8, "active_index_out_of_bounds")):
        stats = {}
        assert rejection(lambda: model.run_batch([1, bad], research_variant="numpy", stats=stats)) == (
            rejection(lambda: scalar.calculate(bad)))
        assert stats["numpy"]["fallback_reasons"] == {reason: 2}
    # Different rows could fail at different operations. Replaying keeps the first request's error.
    assert rejection(lambda: model.run_batch([8, 7], research_variant="numpy-required")) == (
        rejection(lambda: scalar.calculate(8)))
    assert "memory budget" in rejection(lambda: model.run_batch(
        requests, research_variant="numpy", memory_bytes=1))[1]
    assert json.dumps(model.run_batch(requests, research_variant="numpy-required")) == json.dumps(expected)
""",
    )
    _isolated(
        isolated,
        """
import json
from pathlib import Path
import sys

sys.path.insert(0, str(Path(__file__).parent))
import model
import scalar

requests = json.loads(Path("requests.json").read_bytes())
stats = {}
expected = [scalar.calculate(n) for n in requests]
assert json.dumps(model.run_batch(requests, research_variant="numpy", stats=stats)) == json.dumps(expected)
assert stats["numpy"]["fallback_reasons"] == {"numpy_unavailable": 5}
try:
    model.run_batch(requests, research_variant="numpy-required")
except ValueError as exc:
    assert "numpy_unavailable" in str(exc)
else:
    raise AssertionError("forced NumPy requires NumPy")
""",
        stdlib=True,
    )


def test_formal_term_life_standalone_numpy_keeps_batch_contract(tmp_path, monkeypatch):
    pytest.importorskip("numpy")
    research = Path(__file__).resolve().parents[1] / "tools/research/issue71_cpu"
    monkeypatch.syspath_prepend(str(research))
    import prepare

    projection = prepare.projection_formulas

    def round_premiums(row):
        formulas = projection(row)
        formulas["premiums"] = f"=ROUND({formulas['premiums'][1:]},2)"
        return formulas

    monkeypatch.setattr(prepare, "projection_formulas", round_premiums)

    prepared = tmp_path / "prepared"
    built = prepare.prepare(prepared, False, research_variant="numpy")
    isolated = tmp_path / "standalone"
    shutil.copytree(built["bundle"], isolated)
    shutil.copyfile(prepared / "small.json", isolated / "requests.json")
    (prepared / "term-life-issue71.xlsx").unlink()
    assert not list(isolated.glob("*.xlsx"))
    manifest = json.loads((isolated / "model_manifest.json").read_bytes())
    assert manifest["numpy_research"]["status"] == "research"
    assert manifest["numpy_research"]["binding"]["source_sha256"] == manifest["source_sha256"]
    output = _isolated(
        isolated,
        """
from concurrent.futures import ThreadPoolExecutor
from copy import deepcopy
from hashlib import sha256
import json
import os
from pathlib import Path
import sys

sys.path.insert(0, str(Path(__file__).parent))
import model

def rejection(function, substring):
    try:
        function()
    except ValueError as exc:
        assert substring in str(exc), exc
    else:
        raise AssertionError(substring)

def serialized(rows):
    return json.dumps(rows, allow_nan=False)

def single(requests, cells):
    return [{"case_id": row["case_id"], **model.run_model(
        row["inputs"], row["external_data"], include_cells=cells)} for row in requests]

if __name__ == "__main__":
    rows = json.loads(Path("requests.json").read_bytes())["requests"]
    requests = [rows[3], rows[0], {**deepcopy(rows[3]), "case_id": "repeat"}, rows[2], rows[1]]
    full, full_stats = single(requests, True), {}
    assert serialized(model.run_batch(requests, workers=2, include_cells=True)) == serialized(full)
    assert serialized(model.run_batch(requests, workers=2, include_cells=True,
                                      research_variant="numpy", stats=full_stats)) == serialized(full)
    assert full_stats["numpy"]["fallback_reasons"] == {"full_evidence": 4}
    assert full_stats["numpy"]["array_rows"] == 0 and os.getpid() not in full_stats["worker_pids"]
    rejection(lambda: model.run_batch(requests, research_variant="numpy-required"), "full_evidence")

    expected, stats = single(requests, False), {}
    assert serialized(model.run_batch(requests, workers=2, include_cells=False)) == serialized(expected)
    result = model.run_batch(requests, include_cells=False, research_variant="numpy-required",
                             stats=stats, block_rows=3)
    assert serialized(result) == serialized(expected)
    assert stats["numpy"]["array_rows"] == 4 and stats["numpy"]["block_rows"] == [3, 1]
    assert stats["numpy"]["branch_rows"] == 480 and stats["numpy"]["array_operations"] > 0
    assert stats["request_reuses"] == 1 and stats["workers_used"] == 1
    scalar_rounds, array_rounds = {}, {}
    plain = model.run_batch(rows[:2], include_cells=False, cache_bytes=0, stats=scalar_rounds)
    rounded = model.run_batch(rows[:2], include_cells=False, cache_bytes=0, stats=array_rounds,
                              research_variant="numpy-required")
    assert serialized(rounded) == serialized(plain)
    assert scalar_rounds["rounds"] == array_rounds["rounds"] == 240
    summary = stats["numpy"]
    assert serialized(model.run_batch(requests, include_cells=False, stats=stats)) == serialized(expected)
    assert "numpy" not in stats and "resource_budget" not in stats

    changed = deepcopy(requests)
    changed[0]["inputs"]["discount_rate"]["values"][0] = 0.035
    def run(cases):
        return model.run_batch(cases, include_cells=False, research_variant="numpy-required")
    with ThreadPoolExecutor(max_workers=2) as concurrent:
        changed_result, restored = concurrent.map(run, [changed, requests])
    assert serialized(changed_result) == serialized(single(changed, False))
    assert changed_result[0]["targets"] != result[0]["targets"]
    assert serialized(restored) == serialized(expected)

    errors = deepcopy(requests)
    errors[0]["inputs"]["discount_rate"]["values"][0] = -1.0
    evidence, error_rounds = {}, {}
    recovered = model.run_batch(errors, include_cells=False, research_variant="numpy",
                                block_rows=3, cache_bytes=0, stats=evidence)
    assert serialized(recovered) == serialized(model.run_batch(
        errors, include_cells=False, cache_bytes=0, stats=error_rounds))
    assert evidence["rounds"] == error_rounds["rounds"] == 600
    assert serialized(recovered) == serialized(single(errors, False))
    assert recovered[0]["targets"]["total_pv"] == {"excel_error": "#DIV/0!"}
    assert evidence["numpy"]["fallback_reasons"] == {"active_division_by_zero": 3}
    assert evidence["numpy"]["array_rows"] == 2
    rejection(lambda: run(errors), "active_division_by_zero")
    rejection(lambda: model.run_batch(requests, include_cells=False, memory_bytes=1,
                                      research_variant="numpy"), "memory budget")
    pricing = Path("pricing.py")
    pricing.write_bytes(pricing.read_bytes() + b"\\n")
    ledger = Path("model_manifest.json")
    manifest = json.loads(ledger.read_bytes())
    manifest["files"]["pricing.py"] = sha256(pricing.read_bytes()).hexdigest()
    ledger.write_text(json.dumps(manifest), encoding="utf-8")
    try:
        run(requests)
    except model.runtime.CalculationBlocked as exc:
        assert "research binding is stale" in str(exc)
    else:
        raise AssertionError("changed group driver bypassed binding")
    print(json.dumps({"full": full_stats["numpy"], "summary": summary,
                      "mixed_errors": evidence["numpy"]}, sort_keys=True))
""",
    )
    assert json.loads(output)["summary"]["fallback_rows"] == 0
