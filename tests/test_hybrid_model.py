"""Exercise the fixed-input generator, including its isolated no-CUDA path."""

import json
import os
from pathlib import Path
import subprocess
import sys

from openpyxl import Workbook
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.formula import ArrayFormula
import pytest

from excel_parity_support import generate_standalone, read_source, source_programs, standalone_plan
from excel_to_act.steps.step3.calculation import CalculationBlocked, ExcelError, _parse_reference
from excel_to_act.steps.step4.hybrid_plan import HybridPlan, _match_prefix, _observed_reads
from excel_to_act.steps.step4.modular_compiler import SourceCell, compile_mapped_families, render_grouped_driver


def _build(tmp_path, rows, *, overflow=False, hybrid=True, recurrent=False, partition=False, aggregate=False):
    book = Workbook()
    inputs = book.active
    inputs.title = "Inputs"
    inputs["A1"] = -3
    inputs["B1"] = "=IF(A1<0,-A1,A1)"
    first = book.create_sheet("First")
    second = book.create_sheet("Second")
    targets = ["Inputs!B1"]
    for i in range(1, rows + 1):
        first[f"A{i}"] = 1e308 if overflow and i == 1 else i
        first[f"B{i}"] = f"=A{i}*Inputs!$B$1"
        if recurrent and i > 1:
            first[f"B{i}"] = f"=B{i - 1}+A{i}"
        first[f"C{i}"] = f"=(B{i}+1)*0.5"
        second[f"A{i}"] = f"=First!C{i}+2"
        targets.extend((f"First!B{i}", f"First!C{i}", f"Second!A{i}"))
    inputs["C1"] = "=IFERROR(Second!A1,17)"
    inputs["D1"] = "=IF(A1<0,Second!A2,1/0)"
    inputs["E1"] = "=Second!A1+Second!A2"
    inputs["E2"] = "=E1+Second!A3"
    inputs["E3"] = "=E2+Second!A4"
    targets.extend(("Inputs!C1", "Inputs!D1", "Inputs!E1", "Inputs!E2", "Inputs!E3"))
    if aggregate:
        inputs["F1"] = f"=SUM(Second!A1:A{rows})"
        inputs["F2"] = "=IF(A1<0,7,First!C1)"
        targets.extend(("Inputs!F1", "Inputs!F2"))
    source = tmp_path / "source.xlsx"
    book.save(source)
    book.close()
    _, trace = read_source(source, targets, complete_arrays=True)
    raw = {c["address"]: c["value"] for c in trace["cells"] if c["role"] == "source_value"}
    plan = standalone_plan(trace, raw)
    if partition:
        plan["execution_plan"]["partitions"] = [{"id": "approved", "device": "cpu"}]
    built = generate_standalone(source, plan, trace, source_programs(trace),
                                raw, targets[-2:] if aggregate else targets, "fixed", tmp_path, hybrid=hybrid)
    source.unlink()
    bundle = Path(built["bundle"])
    assert set(built["bundle_hashes"]) == {p.name for p in bundle.iterdir()}
    return bundle


def _isolated(bundle, check):
    code = "import sys, json, pathlib\nsys.path.insert(0, '.')\nimport model, hybrid\n" + check
    subprocess.run([sys.executable, "-I", "-B", "-S", "-c", code], cwd=bundle, check=True, timeout=30)


def test_small_auto_keeps_cpu_without_loading_cuda(tmp_path):
    bundle = _build(tmp_path, 6)
    _isolated(bundle, """
def forbidden(name, *args):
    if name.startswith("cuda"):
        raise AssertionError("unexpected CUDA import")
class NoCuda:
    find_spec = staticmethod(forbidden)
sys.meta_path.insert(0, NoCuda)
with hybrid.HybridModel() as runner:
    result = runner.run_model()
    assert result["targets"] == model.run_model()["targets"]
    assert result["targets"]["Inputs!E3"] == 25
    assert not result["hybrid"]["kernel_count"]
    assert all(row["device"] == "cpu" for row in result["hybrid"]["groups"])
    try:
        runner.run_model("require-device")
    except RuntimeError as exc:
        assert "requires CUDA" in str(exc)
    else:
        raise AssertionError("device required")
    path = pathlib.Path("source_values.json")
    data = json.loads(path.read_bytes())
    data["inputs!A1"] = -5
    path.write_text(json.dumps(data))
    try:
        runner.run_model()
    except model.runtime.CalculationBlocked:
        pass
    else:
        raise AssertionError("input guard bypassed")
""")


def test_formal_hybrid_constraints_track_actual_segmented_driver(tmp_path, monkeypatch):
    import excel_parity_support as parity

    book = Workbook()
    sheet = book.active
    sheet.title = "Grid"
    count = 1024
    for row in range(1, count + 1):
        sheet.cell(row, 1, row)
        sheet.cell(row, 2, f"=A{row}*2")
        sheet.cell(row, 3, f"=IF(B{row}>0,B{row},0)")
    source = tmp_path / "source.xlsx"
    book.save(source)
    book.close()
    addresses = [f"Grid!{col}{row}" for col in "BC" for row in range(1, count + 1)]
    _, trace = read_source(source, addresses, complete_arrays=True)
    raw = {cell["address"]: cell["value"] for cell in trace["cells"] if cell["role"] == "source_value"}
    plan = standalone_plan(trace, raw)
    plan["execution_plan"]["passes"] = [{
        "pass_id": "projection", "order": 0,
        "source_family_ids": [mapping["source_family_id"] for mapping in plan["source_mappings"]],
    }]
    build = parity.build_modular_bundle_files

    def build_with_constraints(**kwargs):
        binding = {key: kwargs.get(key) for key in (
            "source_sha256", "design_sha256", "semantic_plan_sha256", "source_profile_sha256",
            "trace_sha256", "implementation_plan_sha256",
        )}
        binding["external_capture_sha256"] = kwargs.get("external_capture_artifact_sha256")
        return build(**kwargs, constraint_binding=binding, calculation_plan={"binding": binding})

    monkeypatch.setattr(parity, "build_modular_bundle_files", build_with_constraints)
    bundles = {}
    for hybrid in (False, True):
        folder = tmp_path / ("hybrid" if hybrid else "ordered")
        folder.mkdir()
        result = generate_standalone(source, plan, trace, source_programs(trace), raw,
                                     ["Grid!B1024", "Grid!C1024"], "fixed", folder, hybrid=hybrid)
        bundles[hybrid] = Path(result["bundle"])

    plain, hybrid = (json.loads((bundle / "execution_constraints.json").read_bytes())["base"]
                     for bundle in bundles.values())
    assert {key: plain[key] for key in ("scope", "targets", "candidates")} == {
        key: hybrid[key] for key in ("scope", "targets", "candidates")}
    assert plain["schedule"]["ordered_members"] == [
        f"grid!{col}{row}" for row in range(1, count + 1) for col in "BC"]
    source.unlink()
    _isolated(bundles[True], """
import formula_families

schedule = json.loads(pathlib.Path("execution_constraints.json").read_bytes())["base"]["schedule"]
plan = json.loads(pathlib.Path("hybrid_plan.json").read_bytes())
assert [group["device"] for group in plan["groups"]] == ["cuda", "cpu"]
observed = []

def track(col, function):
    def traced(values, refs, row):
        observed.append("grid!" + col + str(row + 1))
        return function(values, refs, row)
    return traced

for name, col in (("calculate_y0", "B"), ("calculate_y1", "C")):
    formula_families.FAMILY_FUNCTIONS[name] = track(col, formula_families.FAMILY_FUNCTIONS[name])
with hybrid.HybridModel() as runner:
    result = runner.run_model("cpu")
    assert result["targets"] == {"Grid!B1024": 2048, "Grid!C1024": 2048}
    assert observed == schedule["ordered_members"], (observed[:4], schedule["ordered_members"][:4])
segments = schedule["segments"]
loop = {"loop_axis": "row", "loop_dimension": 0, "loop_start": 0, "loop_stop": 1024}
assert segments == [
    {"start": 0, "stop": 1024, "pass_id": "projection", "loop": loop,
     "device": "cuda", "hybrid_group": 0, "fallback": "cpu"},
    {"start": 1024, "stop": 2048, "pass_id": "projection", "loop": loop, "device": "cpu"},
]

class Device:
    def execute(self, group, packed, stats):
        observed.append(group["id"])
        stats["kernel_count"] += 1
        return [value * 2 for value in packed]
    def close(self):
        pass

hybrid._Device = Device
observed.clear()
with hybrid.HybridModel() as runner:
    result = runner.run_model("require-device")
    assert result["targets"] == {"Grid!B1024": 2048, "Grid!C1024": 2048}
    assert result["hybrid"]["kernel_count"] == 1
    assert observed == [segments[0]["hybrid_group"], *schedule["ordered_members"][1024:]]
""")
    assert hybrid["schedule"]["grouped_ordered_members"] == plain["schedule"]["ordered_members"]
    assert len(hybrid["schedule"]["loop_steps"]) == 2


def test_default_bundle_has_no_hybrid_files(tmp_path):
    bundle = _build(tmp_path, 6, hybrid=False)
    assert not list(bundle.glob("hybrid*"))
    assert "hybrid" not in (bundle / "pricing.py").read_text()


def test_independent_families_share_two_broadcast_axes(tmp_path):
    book = Workbook()
    sheet = book.active
    sheet.title = "Grid"
    outputs = []
    for i in range(1, 129):
        sheet[f"A{i}"] = i
        for col in "BCDEFGHI":
            sheet[f"{col}1"] = ord(col)
            sheet[f"{col}{i + 1}"] = f"=$A{i}+{col}$1"
            outputs.append(f"Grid!{col}{i + 1}")
    path = tmp_path / "broadcast.xlsx"
    book.save(path)
    book.close()
    _, trace = read_source(path, outputs, complete_arrays=True)
    raw = {c["address"]: c["value"] for c in trace["cells"] if c["role"] == "source_value"}
    built = generate_standalone(path, standalone_plan(trace, raw), trace, source_programs(trace),
                                raw, outputs, "fixed", tmp_path, hybrid=True)
    path.unlink()
    bundle = Path(built["bundle"])
    group, = json.loads((bundle / "hybrid_plan.json").read_bytes())["groups"]
    assert group["lanes"] == group["members"] == len(group["direct"]) == 1024
    assert len(group["inputs"]) == group["cached"] == 136
    assert "i % 128" in group["kernel"] and "i / 128" in group["kernel"]
    _isolated(bundle, """
path = pathlib.Path("hybrid_plan.json")
path.write_bytes(path.read_bytes() + b" ")
try:
    hybrid.HybridModel()
except ValueError as exc:
    assert "plan digest" in str(exc)
else:
    raise AssertionError("stale plan accepted")
""")


def test_automatic_placement_refuses_explicit_partitions(tmp_path):
    with pytest.raises(CalculationBlocked, match="unpartitioned"):
        _build(tmp_path, 6, partition=True)


def test_snapshot_recurrence_keeps_the_original_loop():
    from test_step4_modular_compiler import _markov_recurrence_fixture

    plan, trace = _markov_recurrence_fixture(104)
    compilation = compile_mapped_families(plan, trace, lambda *_: "None")
    allocation = HybridPlan(trace, {}, [], {})
    original = render_grouped_driver(plan, compilation)
    assert render_grouped_driver(plan, compilation, hybrid=allocation) == original
    assert [row["reason"] for row in allocation.groups] == ["ordered"]


def test_only_active_aggregate_depends_on_device(tmp_path):
    bundle = _build(tmp_path, 1024, aggregate=True)
    _isolated(bundle, """
class Device:
    def execute(self, group, packed, stats):
        stats["kernel_count"] += 1
        return [12.] * group["members"]
    def close(self):
        pass
hybrid._Device = Device
with hybrid.HybridModel() as runner:
    result = runner.run_model("require-device")
    assert result["targets"] == {"Inputs!F1": 12288, "Inputs!F2": 7}
    assert result["hybrid"]["direct_targets"] == 0
    assert result["hybrid"]["downstream_targets"] == 1
""")


@pytest.mark.parametrize("query,links", [(0, 1), (1, 1), (1025, 2)])
def test_approximate_lookup_counts_only_the_selected_return(tmp_path, query, links):
    book = Workbook()
    sheet = book.active
    sheet.title = "Model"
    sheet["B1"] = 7
    for row in range(1, 1026):
        sheet[f"A{row}"] = row
        if row > 1:
            sheet[f"B{row}"] = f"=A{row}*2"
    sheet["D1"] = f"=VLOOKUP({query},A1:B1025,2,TRUE)"
    sheet["D2"] = "=SUM(B1:B1025)"
    path = tmp_path / "lookup.xlsx"
    book.save(path)
    book.close()
    targets = ["Model!D1", "Model!D2"]
    _, trace = read_source(path, targets, complete_arrays=True)
    raw = {c["address"]: c["value"] for c in trace["cells"] if c["role"] == "source_value"}
    built = generate_standalone(path, standalone_plan(trace, raw), trace, source_programs(trace),
                                raw, targets, "fixed", tmp_path, hybrid=True)
    path.unlink()
    bundle = Path(built["bundle"])
    groups = json.loads((bundle / "hybrid_plan.json").read_bytes())["groups"]
    vector, = [g for g in groups if g.get("lanes") == 1024]
    assert vector["downstream"] == ([1] if links == 1 else [0, 1])
    if os.environ.get("EXCEL_TO_ACT_TEST_HYBRID") == "1":
        subprocess.run([sys.executable, "-I", "-B", "-c", f"""
import sys
sys.path.insert(0, ".")
from hybrid import HybridModel
with HybridModel() as runner:
    cpu = runner.run_model("cpu")
    gpu = runner.run_model("require-device")
    assert cpu["targets"] == gpu["targets"]
    assert gpu["hybrid"]["kernel_count"] == 1
    assert gpu["hybrid"]["downstream_targets"] == {links}
"""], cwd=bundle, check=True, timeout=90)


@pytest.mark.parametrize("formula,expected,contributes", [
    ("=IFERROR({v}/0,7)", 7, False),
    ("=IFERROR({v}/1,7)", 1031, True),
    ("=IFERROR({v}/0,{v})", 1031, True),
    ("=IFERROR({v}/0,7)+{v}", 1038, True),
])
def test_exact_vlookup_credits_only_live_table_uses(tmp_path, formula, expected, contributes):
    book = Workbook()
    sheet = book.active
    sheet.title = "Model"
    for row in range(1, 1025):
        sheet[f"C{row}"] = row
        sheet[f"A{row}"] = f"=C{row}+0"
        sheet[f"B{row}"] = row + 7
    sheet["D1"] = formula.format(v="VLOOKUP(1024,A1:B1024,2,FALSE)")
    trace = _check_observed_targets(tmp_path, book, ["D1"], ["D1"] if contributes else [])
    assert [e["relationship"] for e in trace["edges"] if e["consumer"] == "Model!D1"] == ["lookup_table"]
    assert [entry["matched_row"] for entry in trace["lookups"]] == [1024] * formula.count("{v}")
    assert next(c["value"] for c in trace["cells"] if c["address"] == "Model!D1") == expected


@pytest.mark.parametrize("outputs", [("C1024",), ("D1",), ("C1", "C1024"), ("C1", "C1024", "D1")])
def test_device_contribution_through_cpu_array(tmp_path, outputs):
    book = Workbook()
    sheet = book.active
    sheet.title = "Model"
    for row in range(1, 1025):
        sheet[f"A{row}"] = row
        sheet[f"B{row}"] = f"=A{row}*2"
    sheet["C1"] = ArrayFormula("C1:C1024", "=B1:B1024+1")
    sheet["D1"] = "=C1024+4"
    path = tmp_path / "array.xlsx"
    book.save(path)
    book.close()
    targets = ["Model!" + cell for cell in outputs]
    _, trace = read_source(path, targets, complete_arrays=True)
    raw = {c["address"]: c["value"] for c in trace["cells"] if c["role"] == "source_value"}
    built = generate_standalone(path, standalone_plan(trace, raw), trace, source_programs(trace),
                                raw, targets, "fixed", tmp_path, hybrid=True)
    path.unlink()
    bundle = Path(built["bundle"])
    groups = json.loads((bundle / "hybrid_plan.json").read_bytes())["groups"]
    vector, = [g for g in groups if g.get("lanes") == 1024]
    assert vector["reason"] == "parallel_numeric"
    assert vector["direct"] == [] and vector["downstream"] == list(range(len(targets)))
    if os.environ.get("EXCEL_TO_ACT_TEST_HYBRID") == "1":
        subprocess.run([sys.executable, "-I", "-B", "-c", """
import sys
sys.path.insert(0, ".")
from hybrid import HybridModel
with HybridModel() as runner:
    cpu = runner.run_model("cpu")
    for mode in ("auto", "require-device"):
        result = runner.run_model(mode)
        assert result["targets"] == cpu["targets"]
        stats = result["hybrid"]
        assert stats["kernel_count"] == 1 and stats["direct_targets"] == 0
        assert stats["downstream_targets"] == len(cpu["targets"])
"""], cwd=bundle, check=True, timeout=90)


@pytest.mark.parametrize("outputs,contributing", [
    (["D1"], []), (["D2"], ["D2"]),
    (["C1"], []), (["D3"], []), (["D4"], ["D4"]),
    (["C1", "C1025", "D3", "D4"], ["C1025", "D4"]),
    (["D5", "D6", "D7", "D8", "D9", "D12", "D13"], ["D5", "D6", "D7", "D8", "D12"]),
    (["D10", "D11"], ["D11"]),
    (["D14", "D15", "D16", "D17", "D18"], ["D15", "D17", "D18"]),
    (["D19", "D20", "D21", "D22"], ["D21", "D22"]),
    (["D23", "D24"], ["D23"]),
    (["D25", "D26", "D27"], ["D27"]),
    (["D28"], ["D28"]),
    (["D29"], []),
    (["D30", "D31", "D32", "D33", "D34", "D35"], ["D31", "D32", "D35"]),
    (["D36", "D37", "D38", "D39", "D40", "D41"], ["D36", "D38", "D40"]),
    (["D42", "D43", "D44"], ["D42", "D44"]),
    (["G1", "H1", "G2", "H2"], ["H1"]),
    (["J1", "J1026"], ["J1", "J1026"]),
])
def test_match_and_array_credit_only_observed_positions(tmp_path, outputs, contributing):
    book = Workbook()
    sheet = book.active
    sheet.title = "Model"
    sheet["B1"], sheet["B1026"] = 7, 17
    for row in range(2, 1026):
        sheet[f"A{row}"] = row
        sheet[f"B{row}"] = f"=A{row}*2"
    sheet["C1"] = ArrayFormula("C1:C1026", "=B1:B1026+1")
    sheet["D1"] = "=MATCH(7,B1:B1025,0)"
    sheet["D2"] = "=MATCH(2050,B1:B1025,0)"
    sheet["D3"], sheet["D4"] = "=C1026", "=C1025"
    sheet["D5"] = "=MATCH(7,B1:B1025,0)+SUM(B1:B1025)"
    sheet["D6"] = "=MATCH(7,B1:B1025,0)+MATCH(2050,B1:B1025,0)"
    sheet["D7"] = "=MATCH(7,B1:B1025,0)+SUM(B2:B1025)"
    sheet["D8"] = "=MATCH(19,B1:B1025,0)"
    sheet["D9"] = "=MATCH(7,B1:B1025,0)+MATCH(7,B1:B1025,0)"
    sheet["E1"], sheet["F1"] = 7, "=SUM(B2:B1025)"
    sheet["E2"], sheet["F2"] = 5, 6
    sheet["D10"] = "=MATCH(7,E1:F1,0)"
    sheet["D11"] = f"=MATCH({sum(range(2, 1026)) * 2},E1:F1,0)"
    sheet["D12"] = "=MATCH(7,B1:B1025,0)+B1025"
    sheet["D13"] = "=IF(TRUE,MATCH(7,B1:B1025,0),MATCH(2050,B1:B1025,0))"
    sheet["A1"] = 1
    sheet["D14"] = "=IF(A1>0,MATCH(7,B1:B1025,0),SUM(B1:B1025))"
    sheet["D15"] = "=IF(MATCH(7,B1:B1025,0),SUM(B1:B1025),0)"
    sheet["D16"] = "=IFERROR(MATCH(7,B1:B1025,0),SUM(B1:B1025))"
    sheet["D17"] = "=_xlfn.IFNA(MATCH(19,B1:B1025,0),SUM(B1:B1025))"
    sheet["D18"] = "=IF(SUM(B1:B1025)>0,MATCH(7,B1:B1025,0),0)"
    choice = "IF(A1>0,MATCH(7,B1:B1025,0),SUM(B1:B1025))"
    sheet["D19"] = f"={choice}+IF(A1>0,1,0)"
    sheet["D20"] = f"={choice}+IF(A1<0,1,0)"
    sheet["D21"] = f"={choice}+IF(A1>0,SUM(B1:B1025),0)"
    sheet["D22"] = f"={choice}+IF(A1<0,1,0)+SUM(B1:B1025)"
    book.defined_names.add(DefinedName("AmountVector", attr_text="'Model'!$B$1:$B$1025"))
    sheet["D23"] = "=MATCH(7,B1:B1025,0)+SUM(AmountVector)"
    sheet["D24"] = "=IF(A1>0,MATCH(7,B1:B1025,0),SUM(AmountVector))"
    sheet["D25"] = "=MATCH(7,B1:B1025,0)+ROWS(B1:B1025)"
    sheet["D26"] = "=MATCH(7,B1:B1025,0)+INDEX(B1:B1025,1)"
    sheet["D27"] = "=MATCH(7,B1:B1025,0)+INDEX(B1:B1025,1025)"
    sheet["D28"] = "=IF(A1>0,MATCH(7,B1:B1025,0),0)+IF(A1<0,0,SUM(B1:B1025))"
    sheet["D29"] = "=SUM(MATCH({7;7},B1:B1025,0))"
    sheet["D30"] = "=SUM(MATCH({7,7;7,7},B1:B1025,0))"
    sheet["D31"] = "=SUM(MATCH({7,7;7,2050},B1:B1025,0))"
    sheet["D32"] = "=SUM(MATCH({7;0},B1:B1025,0))"
    sheet["D33"] = "=SUM(MATCH({7,#N/A;#DIV/0!,7},B1:B1025,0))"
    sheet["D34"] = "=SUM(MATCH({#N/A;#DIV/0!},B1:B1025,0))"
    sheet["D35"] = "=SUM(MATCH({7;7},B1:B1025,0))+SUM(B1:B1025)"
    sheet["D36"] = "=IF(IF(A1<0,0,1),MATCH(7,B1:B1025,0),0)+IF(A1<0,0,SUM(B1:B1025))"
    sheet["D37"] = "=IF(IF(A1<0,0,1),MATCH(7,B1:B1025,0),SUM(B1:B1025))+IF(A1<0,SUM(B1:B1025),0)"
    sheet["D38"] = "=IFERROR(_xlfn.IFNA(MATCH(7,B1:B1025,0),0),0)+IFERROR(1/0,SUM(B1:B1025))"
    sheet["D39"] = "=IFERROR(IF(A1>0,MATCH(7,B1:B1025,0),0),SUM(B1:B1025))+IFERROR(1/0,0)"
    sheet["D40"] = "=IFNA(MATCH(7,B1:B1025,0),SUM(B1:B1025))+IFNA(#N/A,SUM(B1:B1025))"
    sheet["D41"] = "=IFNA(MATCH(7,B1:B1025,0),SUM(B1:B1025))+IFNA(#N/A,0)"
    sheet["D42"] = "=IF(A1>0,MATCH(7,B1:B1025,0),IF(A1,1,0))+IF(A1<0,0,SUM(B1:B1025))"
    sheet["D43"] = "=IF(A1>0,MATCH(7,B1:B1025,0),IF(A1,1,0))+IF(A1<0,SUM(B1:B1025),0)"
    sheet["D44"] = "=MATCH(7,B1:B1025,0)+IF(A1<0,1)+IFERROR(IF(#N/A,1,0),SUM(B1:B1025))"
    sheet["G1"] = ArrayFormula("G1:H2", "=E1:F2+1")
    sheet["J1"] = ArrayFormula("J1:J1026", "=B1:B1026+$B$2")
    _check_observed_targets(tmp_path, book, outputs, contributing)


@pytest.mark.parametrize("outputs,contributing", [
    (["D1", "D2", "D3", "D4", "D5", "D6", "D7"], []),
    (["D8", "D9", "D10", "D11", "D12"], ["D8", "D9", "D10", "D11"]),
    (["D13", "D14", "D15"], ["D14", "D15"]),
    (["D16"], ["D16"]),
    (["D17", "D18", "D19"], ["D18", "D19"]),
    (["D20", "D21"], ["D20"]),
    (["D22", "D23", "D24"], []),
    (["D25", "D26"], ["D25", "D26"]),
])
def test_fixed_iferror_credits_only_observed_positions(tmp_path, outputs, contributing):
    book = Workbook()
    sheet = book.active
    sheet.title = "Model"
    sheet["A1"], sheet["B1"] = 1, 7
    for row, value in enumerate([*range(-512, 0), *range(1, 513)], 2):
        sheet[f"A{row}"] = value
        sheet[f"B{row}"] = f"=A{row}*2"
    # All three are zero. Only the last depends on the computed vector.
    sheet["K1"], sheet["L1"], sheet["M1"] = 0, "=A1-1", "=B2+1024"
    sheet["D1"] = "=IFERROR(1/0+SUM(B2:B1025),7)"
    sheet["D2"] = "=IFERROR(SUM(B2:B1025)+1/0,7)"
    sheet["D3"] = "=IFERROR(SUM(B2:B1025)/0,7)"
    sheet["D4"] = "=IFERROR(SUM(B2:B1025)/K1,7)"
    sheet["D5"] = "=IFERROR(SUM(B2:B1025)/L1,7)"
    sheet["D6"] = "=IFERROR(SUM(B2:B1025)/0,IF(A1>0,7,SUM(B2:B1025)))"
    sheet["D7"] = "=IFERROR(2*(B2-1/0),7)"
    sheet["D8"] = "=IFERROR(SUM(B2:B1025)/A1,7)"
    sheet["D9"] = "=IFERROR(1/M1,7)"
    sheet["D10"] = "=IFERROR(SUM(B2:B1025)/0,SUM(B2:B1025))"
    sheet["D11"] = "=IFERROR(SUM(B2:B1025)/0,7)+SUM(B2:B1025)"
    sheet["D12"] = "=IFERROR(SUM(B1:B1025)/0,7)+MATCH(7,B1:B1025,0)"
    sheet["D13"] = "=IFERROR(MATCH(1024,B1:B1025,0)/0,7)+MATCH(7,B1:B1025,0)"
    sheet["D14"] = "=IFERROR(MATCH(7,B1:B1025,0)/0,7)+MATCH(1024,B1:B1025,0)"
    sheet["D15"] = "=IFERROR(B2/0,B2)"
    sheet["D16"] = "=IFERROR(1/SUM(B2:B1025),7)"
    sheet["D17"] = "=IFERROR(SUM(B2:B1025)/-0,7)"
    sheet["D18"] = "=IFERROR(IFERROR(1/0,1)+SUM(B2:B1025),7)"
    sheet["D19"] = "=IFERROR(SUM(B2:B1025)/0,B1025)"
    sheet["D20"] = "=IFERROR((SUM(B1:B1025)+B1025)/0,INDEX(B1:B1025,1025))"
    sheet["D21"] = "=IFERROR((SUM(B1:B1025)+B1025)/0,INDEX(B1:B1025,1))"
    sheet["N1"] = "#N/A"
    sheet["D22"] = "=IFERROR(#N/A+SUM(B2:B1025),7)"
    sheet["D23"] = "=IFERROR(SUM(B2:B1025)+#VALUE!,7)"
    sheet["D24"] = "=IFERROR(N1+SUM(B2:B1025),7)"
    sheet["D25"] = "=IFERROR(IFERROR(#N/A,1)+SUM(B2:B1025),7)"
    sheet["D26"] = "=IFERROR(#N/A+SUM(B2:B1025),SUM(B2:B1025))"
    _check_observed_targets(tmp_path, book, outputs, contributing)


@pytest.mark.parametrize("outputs,contributing", [
    (["D1"], []),
    (["D2", "D3", "D4", "D5"], ["D2", "D3", "D4", "D5"]),
    (["D6", "D7", "D8", "D9"], ["D8", "D9"]),
    (["D10", "D11", "D12", "D13", "D14"], ["D11", "D12", "D13", "D14"]),
    (["C1"], []), (["C1025"], ["C1025"]), (["G1"], ["G1"]),
    (["G1", "G2"], ["G1", "G2"]),
    (["H1025", "I1025"], ["H1025"]),
])
def test_index_match_and_array_if_observed_positions(tmp_path, outputs, contributing):
    book = Workbook()
    sheet = book.active
    sheet.title = "Model"
    sheet["A1"], sheet["B1"] = 1, 7
    for row in range(2, 1026):
        sheet[f"A{row}"] = row
        sheet[f"B{row}"] = f"=A{row}*2"
    first = "MATCH(7,B1:B1025,0)"
    last = "MATCH(2050,B1:B1025,0)"
    sheet["D1"] = f"=INDEX(B1:B1025,{first})"
    sheet["D2"] = f"=INDEX(B1:B1025,{last})"
    sheet["D3"] = f"={first}+SUM(INDEX(B1:B1025,0))"
    sheet["D4"] = f"={first}+SUM(INDEX(A1:B1025,0,2))"
    sheet["D5"] = f"=INDEX(A1:A1025,{last})"
    sheet["D6"] = f"=SUM(INDEX(B1:B1025,{first}))"
    sheet["E1"], sheet["F1"] = 7, "=SUM(B2:B1025)"
    sheet["E2"], sheet["F2"] = 3, 4
    sheet["D7"] = "=INDEX(E1:F1,MATCH(7,E1:F1,0))"
    sheet["D8"] = "=MATCH(7,E1:F1,0)+SUM(INDEX(E1:F2,1,0))"
    sheet["D9"] = "=MATCH(7,E1:F1,0)+SUM(INDEX(E1:F2,1))"
    sheet["D10"] = f"=INDEX(B1:B1025,{first},1)+IF(A1<0,SUM(B1:B1025),0)"
    sheet["D11"] = f"=INDEX(B1:B1025,{first},1)+IF(A1>0,SUM(B1:B1025),0)"
    sheet["D12"] = f"=IFERROR((SUM(B1:B1025)+B2)/0,INDEX(B2:B1025,{first}))"
    sheet["D13"] = f"=INDEX(B2:B1025,{first})"
    sheet["D14"] = "=IFERROR(INDEX(B1:B1025,MATCH(19,B1:B1025,0)),7)"
    sheet["C1"] = ArrayFormula("C1:C1025", "=IF(B1:B1025>1000,7,8)")
    sheet["G1"], sheet["G2"] = "=SUM(C1:C1025)", "=SUM(B1:B1025)"
    sheet["H1"] = ArrayFormula("H1:H1025", "=IF(1000<B1:B1025,7,8)")
    sheet["I1"] = ArrayFormula("I1:I1025", "=IF(B1:B1025>1000,7,7)")
    _check_observed_targets(tmp_path, book, outputs, contributing)


@pytest.mark.parametrize("outputs,contributing", [
    (["D1"], []), (["D2"], []), (["D3"], []),
    (["D4", "D5", "D6", "D7"], ["D4", "D5", "D6"]),
    (["D8", "D9", "D10"], ["D8", "D10"]),
    (["D11"], []), (["D12", "D13", "D14"], ["D12", "D13", "D14"]),
    (["D15", "D16"], ["D16"]),
])
def test_ifna_priority_and_locked_index_observed_positions(tmp_path, outputs, contributing):
    book = Workbook()
    sheet = book.active
    sheet.title = "Model"
    sheet["A1"], sheet["B1"], sheet["N1"] = 1, 7, "#N/A"
    for row in range(2, 1026):
        sheet[f"A{row}"] = 0.5 if row == 2 else row
        sheet[f"B{row}"] = f"=A{row}*2"
    total = "SUM(B2:B1025)"
    sheet["D1"] = f"=_xlfn.IFNA({total}+N1,7)"
    sheet["D2"] = f"=IFNA(N1+{total},7)"
    sheet["D3"] = f"=IFNA({total}+#N/A,7)"
    sheet["D4"] = f"=IFNA({total}+N1,{total})"
    sheet["D5"] = f"=IFNA(#N/A+{total},7)+{total}"
    sheet["D6"] = "=IFNA(MATCH(2050,B1:B1025,0),7)"
    sheet["D7"] = "=IFNA(SUM(B1:B1025)+N1,7)"
    # The unmodified vector sums to 1051645. Adding one changes only the first operand's error.
    other = f"IF({total}>1051645,#VALUE!,0)"
    sheet["D8"] = f"=IFNA({other}+#N/A,7)"
    sheet["D9"] = f"=IFNA(#N/A+{other},7)"
    sheet["D10"] = f"=IFNA(1/({total}-1051646)+N1,7)"
    first = "MATCH(7,B1:B1025,0)"
    sheet["J1"], sheet["K1"] = 1025, 0
    sheet["D11"] = f"=INDEX(B1:B1025,A1)+{first}"
    sheet["D12"] = f"=INDEX(B1:B1025,J1)+{first}"
    sheet["D13"] = f"=INDEX(B1:B1025,B2)+{first}"
    sheet["D14"] = f"=SUM(INDEX(B1:B1025,K1))+{first}"
    sheet["E1"], sheet["F1"], sheet["L1"] = 7, f"={total}", 2
    sheet["D15"] = "=INDEX(E1:F1,1,A1)+MATCH(7,E1:F1,0)"
    sheet["D16"] = "=INDEX(E1:F1,1,L1)+MATCH(7,E1:F1,0)"
    _check_observed_targets(tmp_path, book, outputs, contributing)


def _check_observed_targets(tmp_path, book, outputs, contributing):
    path = tmp_path / "observed.xlsx"
    book.save(path)
    book.close()
    targets = ["Model!" + cell for cell in outputs]
    _, trace = read_source(path, targets, complete_arrays=True)
    raw = {c["address"]: c["value"] for c in trace["cells"] if c["role"] == "source_value"}
    built = generate_standalone(path, standalone_plan(trace, raw), trace, source_programs(trace),
                                raw, targets, "fixed", tmp_path, hybrid=True)
    path.unlink()
    bundle = Path(built["bundle"])
    groups = json.loads((bundle / "hybrid_plan.json").read_bytes())["groups"]
    vector, = [g for g in groups if g.get("lanes") == 1024]
    if contributing:
        assert vector["device"] == "cuda"
        assert vector["direct"] == []
        assert [outputs[i] for i in vector["downstream"]] == contributing
    else:
        assert vector["reason"] == "no_target_dependency"
    if os.environ.get("EXCEL_TO_ACT_TEST_HYBRID") == "1":
        subprocess.run([sys.executable, "-I", "-B", "-c", f"""
import sys
sys.path.insert(0, ".")
from hybrid import HybridModel
with HybridModel() as runner:
    cpu = runner.run_model("cpu")
    auto = runner.run_model("auto")
    assert auto["targets"] == cpu["targets"]
    assert auto["hybrid"]["kernel_count"] == {int(bool(contributing))}
    assert auto["hybrid"]["downstream_targets"] == {len(contributing)}
    if {bool(contributing)}:
        assert runner.run_model("require-device")["targets"] == cpu["targets"]
    else:
        try:
            runner.run_model("require-device")
        except RuntimeError as exc:
            assert "requires CUDA" in str(exc)
        else:
            raise AssertionError("unobserved outputs cannot satisfy require-device")
"""], cwd=bundle, check=True, timeout=90)
    return trace


def test_fixed_error_requires_an_error_value_and_the_locked_source():
    ref = _parse_reference("Model!B1", "Model")
    error = {"excel_error": "#N/A"}
    trace = {"cells": [{"address": ref.address, "role": "source_value", "value": error}],
             "branches": [{"formula_cell": "Model!D1", "function": "IFERROR",
                           "selected_argument": 2, "caught_error": "#N/A"}]}
    member = {"reference_bindings": {ref: [[SourceCell("x", (), (), "raw_input")]]}}
    for locked in ("#N/A", {"excel_error": "#VALUE!"}, error):
        plan = HybridPlan(trace, {}, [], {"model!B1": locked})
        assert plan._fixed_error(("reference", ref), "#N/A", member, {}) is (locked == error)
        assert plan._fixed_error(("literal", ExcelError("#N/A")), "#N/A", member, {})
        assert not plan._fixed_error(("literal", "#N/A"), "#N/A", member, {})


def test_ifna_right_error_requires_a_proven_finite_left_sum():
    ref = _parse_reference("Model!B1:B2", "Model")
    total = ("call", "SUM", [("reference", ref)])
    error = ("literal", ExcelError("#N/A"))
    primary = ("binary", "+", total, error)
    member = {"reference_bindings": {ref: [[SourceCell("x", (i,), ("row",), "raw_input")] for i in range(2)]}}
    event = {"formula_cell": "Model!D1", "function": "IFNA", "selected_argument": 2, "caught_error": "#N/A"}
    for value, guard, proved in [(3, 3, True), (3, None, False), (3, 4, False), (1e308, 1e308, False)]:
        trace = {"branches": [event], "cells": [
            {"address": "Model!B1", "role": "source_value", "value": value},
            {"address": "Model!B2", "role": "source_value", "value": 1}]}
        plan = HybridPlan(trace, {}, [], {"model!B1": guard, "model!B2": 1})
        assert plan._fixed_error(primary, "#N/A", member, {}, "IFNA") is proved
        assert plan._fixed_error(("binary", "+", error, total), "#N/A", member, {}, "IFNA")
        assert plan._fixed_error(primary, "#N/A", member, {}, "IFERROR")
    for wrong in (dict(event, caught_error="#VALUE!"), dict(event, selected_argument=1), {}):
        missing = {"branches": [wrong] if wrong else []}
        assert not HybridPlan(missing, {}, [], {}).fallbacks


def test_index_selector_requires_a_locked_number_and_the_observed_window():
    source = _parse_reference("Model!B1:B5", "Model")
    row = _parse_reference("Model!A1", "Model")
    key = source.address.casefold()
    index = ("call", "INDEX", [("reference", source), ("reference", row)])
    lookup = ("call", "MATCH", [("literal", 7), ("reference", source), ("literal", 0)])
    hits = [{"matched_index": 1}]
    trace = {"lookups": [{"formula_cell": "Model!D1", "function": "MATCH", "lookup_range": source.address}],
             "cells": [{"address": row.address, "role": "source_value", "value": 1}]}
    for guard, role, selected, proved in [
        (1, "raw_input", "model!b1", True), (1, "raw_input", "model!b2", False),
        (None, "raw_input", "model!b1", False), (True, "raw_input", "model!b1", False),
        (1, "formula_output", "model!b1", False),
    ]:
        plan = HybridPlan(trace, {}, [], {"model!A1": guard})
        member = {"formula": ("binary", "+", index, lookup),
                  "reference_bindings": {row: [[SourceCell("x", (), (), role)]]}}
        observed = _observed_reads(member, key, [], None, {key: hits}, {key, selected}, plan.locked_inputs)
        assert observed == (hits if proved else None)


def test_match_observations_pair_each_key_with_its_position():
    na, div = {"excel_error": "#N/A"}, {"excel_error": "#DIV/0!"}

    def prefix(keys, indices):
        return _match_prefix({"lookup_value": keys, "matched_index": indices, "match_type": 0}, 5)

    assert prefix([[7, na], [div, 10]], [[1, na], [div, 5]]) == 5
    assert prefix([[7, na], [div, 0]], [[1, na], [div, na]]) == 5
    assert prefix([[7, na], [10, 0]], [[1, na], [5, na]]) == 5
    assert prefix([[7, na], [div, 7]], [[1, na], [div, 1]]) == 1
    assert prefix([[na, div]], [[na, div]]) == 0
    assert prefix([[7, 10]], [[1], [5]]) == 0
    assert prefix([[10, div]], [[5, na]]) == 0
    assert prefix(7, [[1]]) == prefix(7, True) == prefix(7, 6) == 0
    assert _match_prefix({"match_type": 0, "matched_index": na}, 5) == 0


def test_match_sibling_needs_consistent_decisions_to_prove_a_conditional_read():
    ref = _parse_reference("Model!B1:B5", "Model")
    key = ref.address.casefold()
    value = ("reference", ref)
    zero = ("literal", 0)
    total = ("call", "SUM", [value])
    lookup = ("call", "MATCH", [("literal", 7), value, zero])
    nested = ("call", "IF", [zero, zero, ("literal", 1)], "model.output:2:if")
    branch = ("call", "IF", [nested, total, zero], "model.output:1:if")
    member = {"formula": ("binary", "+", lookup, branch)}
    inner = {"function": "IF", "selected_argument": 2, "site": "2:if"}
    outer = {"function": "IF", "selected_argument": 1, "site": "1:if"}
    hits = [{"matched_index": 1}]
    assert _observed_reads(member, key, [inner, outer], None, {key: hits}, {key}, {}) is None
    for events in ([inner], [inner, outer, outer], [outer, inner], [inner, dict(outer, function="IFNA")],
                   [inner, dict(outer, selected_argument=True)], [inner, dict(outer, array_condition=True)]):
        assert _observed_reads(member, key, events, None, {key: hits}, {key}, {}) == hits
    member["formula"] = ("binary", "+", member["formula"], total)
    assert _observed_reads(member, key, [inner], None, {key: hits}, {key}, {}) is None


@pytest.fixture(scope="module")
def large(tmp_path_factory):
    return _build(tmp_path_factory.mktemp("large"), 1024)


def test_device_unavailable_and_forced_cpu(large):
    _isolated(large, """
with hybrid.HybridModel() as runner:
    cpu = runner.run_model("cpu")
    assert cpu["targets"] == model.run_model()["targets"]
    assert cpu["hybrid"]["initialization_ns"] == 0
    auto = runner.run_model("auto")
    assert cpu["targets"] == auto["targets"]
    assert any(g["reason"] == "device_unavailable" for g in auto["hybrid"]["groups"])
    assert not auto["hybrid"]["kernel_count"]
    try:
        runner.run_model("require-device")
    except RuntimeError as exc:
        assert "requires CUDA" in str(exc)
    else:
        raise AssertionError("device required")
""")


def test_device_values_reach_downstream_groups_and_targets(large):
    _isolated(large, """
class Device:
    def execute(self, group, packed, stats):
        stats["kernel_count"] += 1
        if group["members"] == 2048:
            assert 3 in packed
            return [9.] * 1024 + [13.] * 1024
        assert 13 in packed
        return [77.] * 1024
    def close(self):
        pass
hybrid._Device = Device
with hybrid.HybridModel() as runner:
    result = runner.run_model("require-device")
    targets, evidence = result["targets"], result["hybrid"]
    assert targets["First!C3"] == 13
    assert targets["Inputs!D1"] == 77
    assert targets["Inputs!E3"] == 308
    assert evidence["kernel_count"] == 2
    assert evidence["direct_targets"] == 3072 and evidence["downstream_targets"] >= 3
    assert runner.run_model("cpu")["targets"] == model.run_model()["targets"]
""")


@pytest.mark.skipif(os.environ.get("EXCEL_TO_ACT_TEST_HYBRID") != "1", reason="requires CUDA driver and NVRTC")
def test_real_device_recomputes_two_stages(large):
    subprocess.run([sys.executable, "-I", "-B", "-c", """
import sys
sys.path.insert(0, ".")
from hybrid import HybridModel
with HybridModel() as runner:
    expected = runner.run_model("cpu")
    for i in range(6):
        result = runner.run_model("require-device")
        assert expected["targets"] == result["targets"]
        stats = result["hybrid"]
        assert stats["kernel_count"] == stats["synchronized_round_trips"] == 2
        assert stats["direct_targets"] == 3072
        assert stats["host_to_device_bytes"] == 8 * (2049 if i == 0 else 1025)
        assert stats["device_to_host_bytes"] == 8 * 3072
"""], cwd=large, check=True, timeout=90)


def test_ordered_rows_remain_on_cpu(tmp_path):
    bundle = _build(tmp_path, 16, recurrent=True)
    plan = json.loads((bundle / "hybrid_plan.json").read_bytes())
    assert any(g["reason"] == "ordered" for g in plan["groups"])
    _isolated(bundle, """
with hybrid.HybridModel() as runner:
    output = runner.run_model()
    assert output["targets"] == model.run_model()["targets"]
    assert output["targets"]["First!B16"] == 138
""")


def test_nonfinite_device_result_replays_original_cpu_before_iferror(tmp_path):
    bundle = _build(tmp_path, 1024, overflow=True)
    _isolated(bundle, """
class Device:
    def execute(self, group, packed, stats):
        stats["kernel_count"] += 1
        return [float("inf")] + [0.] * (group["members"] - 1)
    def close(self):
        pass
hybrid._Device = Device
with hybrid.HybridModel() as runner:
    result = runner.run_model()
    assert result["targets"] == model.run_model()["targets"]
    assert result["targets"]["Inputs!C1"] == 17
    stats = result["hybrid"]
    assert stats["kernel_count"] == 1 and stats["direct_targets"] == 0
    assert {"nonfinite_result", "non_numeric_input"} <= {g["reason"] for g in stats["groups"]}
""")


@pytest.mark.parametrize("field", ["host_to_device_bytes", "kernel_count", "direct_targets", "downstream_targets", "correct"])
def test_public_replay_checks_every_round(field, monkeypatch):
    monkeypatch.syspath_prepend(str(Path(__file__).resolve().parents[1]))
    from tools.research.samples24.loops import hybrid_replay

    data = json.loads((hybrid_replay.HERE / "hybrid-results.json").read_bytes())
    hybrid_replay.validate(data)
    gpu = next(row["auto"] for row in data["workbooks"] if row["auto"]["placement"] == "cuda")
    gpu["rounds"][-1][field] = 1 if field == "downstream_targets" else 0
    with pytest.raises(ValueError):
        hybrid_replay.validate(data)


def test_downstream_union_deduplicates_direct_and_shared_targets(monkeypatch):
    monkeypatch.syspath_prepend(str(Path(__file__).resolve().parents[1]))
    from tools.research.samples24.loops import hybrid_replay

    groups = [dict(id=i, members=1024, device="cuda", reason="parallel_numeric", lanes=1024,
                   operations=1024, direct_targets=2, downstream_targets=n) for i, n in enumerate((5, 2))]
    row = dict(targets=20, checked=20, allocation=dict(groups=2, candidates=[
        dict(g, input_bytes=8192, output_bytes=8192) for g in groups]))
    sample = dict(correct=20, ns=1, candidates=groups, cpu_groups=0, kernel_count=2, device_to_host_calls=2,
                  synchronized_round_trips=2, device_to_host_bytes=16384, host_to_device_bytes=16384,
                  host_to_device_calls=2, reserved_peak_bytes=32768, device_imported=True, kernel_sync_ns=1,
                  device_to_host_ns=1, direct_targets=4)
    # Five downstream targets may include the other two direct targets and both shared downstream targets.
    for count in (3, 7):
        hybrid_replay._validate_round(row, "auto", dict(sample, downstream_targets=count), {})
    for count in (2, 8):
        with pytest.raises(ValueError):
            hybrid_replay._validate_round(row, "auto", dict(sample, downstream_targets=count), {})
