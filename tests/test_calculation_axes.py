from copy import deepcopy
from hashlib import file_digest

from openpyxl import Workbook
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.formula import ArrayFormula, DataTableFormula

from excel_to_act.steps import conversion_workflow
from excel_to_act.steps.calculation_plan import build_plan, plan_markdown, plan_status
from excel_to_act.steps.step3.operators import formula_program


def _input(name, source, binding="request", dimensions=()):
    return {
        "binding": binding,
        "value": {"name": name, "sources": [source], "shape": [],
                  "axes": [{"name": dimension} for dimension in dimensions]},
    }


def _calc(source, shape, *formulas, time_origin=None, index_axis=None):
    return {
        "output": {"shape": shape, "sources": [source],
                   "kind": "projection_series" if shape else "scalar"},
        "execution": "review",
        "formulas": [{"origin": origin, "fill": fill,
                      "program": formula_program(expression, origin, projection=False)}
                     for expression, origin, fill in formulas],
        "time_origin": time_origin,
        "index_axis": index_axis,
    }


def test_axes_follow_guarded_dependencies_and_reductions():
    inputs = {
        "age": _input("IssueAge", "M!A1"),
        "discount": _input("Shock", "M!A2", "direct_external"),
        "seed": _input("Opening", "M!A3", "fixed_source"),
        "unknown": _input("Input", "M!A4"),
    }
    calculations = {
        "fixed": _calc("M!B1", [], ("=A3*2", "M!B1", "M!B1")),
        "p": _calc("M!C1", [], ("=A1+1", "M!C1", "M!C1")),
        "s": _calc("M!D1", [], ("=A2+1", "M!D1", "M!D1")),
        "ps": _calc("M!E1", [], ("=IF(A1>0,1,A2/0)", "M!E1", "M!E1")),
        "t": _calc("M!B5:B7", [3], ("=A$3", "M!B5", "M!B5:B7"), time_origin=5),
        "pt": _calc("M!C5:C7", [3], ("=C$1+B5", "M!C5", "M!C5:C7"), time_origin=5),
        "st": _calc("M!D5:D7", [3], ("=D$1+B5", "M!D5", "M!D5:D7"), time_origin=5),
        "pst": _calc("M!E5:E7", [3], ("=C5+D5", "M!E5", "M!E5:E7"), time_origin=5),
        "result": _calc("M!F1", [], ("=SUM(E5:E7)", "M!F1", "M!F1")),
        "untyped": _calc("M!G1", [], ("=A4", "M!G1", "M!G1")),
        "indexed": _calc("M!F5:F7", [3], ("=$A$3", "M!F5", "M!F5:F7"), index_axis="age"),
        "row": _calc("M!G5:G7", [3], ("=$A$3", "M!G5", "M!G5:G7")),
    }
    source_analysis = {
        "ps": {"observed_cases": 1, "dependencies": [{"id": "age"}]},
        "indexed": {"variation_axes": {"discount": "fixed"}},
        "p": {"variation_axes": {"conservative": "PS"}},
    }
    plan = build_plan({
        "ontology": {"inputs": inputs, "calculations": calculations},
        "object_analysis": {"objects": source_analysis},
        "design": {"object_model": {"profiles": {"discount": {"age": "P", "discount": "S", "seed": "fixed"}}}},
    }, {"design_sha256": "design"})

    assert {k: item["axes"] for k, item in plan["objects"].items()} == {
        "fixed": "fixed", "p": "P", "s": "S", "ps": "PS", "t": "T", "pt": "PT",
        "st": "ST", "pst": "PST", "result": "PS", "untyped": "review", "indexed": "fixed", "row": "review",
    }
    assert plan["summary"]["axes_classified"] == 10
    assert plan["summary"]["axes_observed_classified"] == 1
    assert plan["summary"]["axes_previously_classified"] == 1
    assert plan["summary"]["reuse_candidates"] == 7
    assert plan["summary"]["input_axes"] == {"fixed": 1, "P": 1, "S": 1, "review": 1}
    assert plan["optimization"]["reuse_axes"] == {
        "fixed": "fixed", "p": "P", "s": "S", "t": "T", "pt": "PT", "st": "ST", "indexed": "fixed",
    }
    assert "实际触发的对象中已识别维度" in plan_markdown(plan)


def test_verified_period_grid_names_order_and_unknown_reads(tmp_path):
    book = Workbook()
    sheet = book.active
    sheet.title = "M"
    sheet["A1"], sheet["A2"] = "Policy Year", 0
    sheet["A3"], sheet["A4"], sheet["A5"] = 1, 2, 3
    sheet["A6"], sheet["B1"] = 4, 50
    sheet["A8"], sheet["B8"] = "Projection Month", "Payment"
    sheet["A9"], sheet["A10"], sheet["A11"] = 1, 2, 3
    sheet["B3"], sheet["B4"], sheet["B5"] = "=StartAge+A3", "=StartAge+A4", "=StartAge+A5"
    book.defined_names.add(DefinedName("StartAge", attr_text="M!$B$1"))
    path = tmp_path / "verified.xlsx"
    book.save(path)
    book.close()
    with path.open("rb") as stream:
        signature = file_digest(stream, "sha256").hexdigest()

    inputs = {f"year{row}": _input("Period", f"M!A{row}", "fixed_source") for row in range(2, 7)}
    inputs["age"] = _input("IssueAge", "M!B1")
    calculations = {
        "aligned": _calc("M!B3:B5", [3], ("=StartAge+A3", "M!B3", "M!B3:B5")),
        "follow": _calc("M!C3:C5", [3], ("=B3*2", "M!C3", "M!C3:C5")),
        "recurrence": _calc("M!D3:D5", [3], ("=B3", "M!D3", "M!D3"),
                            ("=D3+B4", "M!D4", "M!D4:D5")),
        "forward": _calc("M!E3:E5", [3], ("=E5+B3", "M!E3", "M!E3"),
                         ("=E3+B4", "M!E4", "M!E4:E5"), time_origin=3),
        "dynamic": _calc("M!F1", [], ("=INDIRECT(B1)", "M!F1", "M!F1")),
        "literal_reference": _calc("M!H1", [], ('=INDIRECT("B1")', "M!H1", "M!H1")),
        "downstream": _calc("M!F2", [], ("=F1+1", "M!F2", "M!F2")),
        "outside": _calc("M!G1", [], ("=A1+1", "M!G1", "M!G1")),
        "sparse": _calc("M!H3:H5", [3], ("=A3", "M!H3", "M!H3"),
                        ("=0", "M!H4", "M!H4"), ("=A5", "M!H5", "M!H5")),
        "payment": _calc("M!B9:B11", [3], ("=$B$1*2", "M!B9", "M!B9:B11")),
    }
    design = {"source": {"step1_source_copy_path": str(path)},
              "ontology": {"inputs": inputs, "calculations": calculations}}
    valid = build_plan(design, {"source_sha256": signature})["objects"]
    assert [valid[k]["axes"] for k in ("aligned", "follow", "recurrence", "payment")] == ["PT"] * 4
    assert valid["literal_reference"]["axes"] == "P"
    assert valid["recurrence"]["method"] == "row_recurrence"
    assert any("ordered evaluation" in value for value in valid["recurrence"]["axis_evidence"])
    assert all(valid[k]["axes"] == "review"
               for k in ("forward", "dynamic", "downstream", "outside", "sparse"))
    changed = build_plan(design, {"source_sha256": "different"})["objects"]
    assert changed["aligned"]["axes"] == "review"


def test_observed_dynamic_dependencies_do_not_enable_reuse():
    calculations = {
        "selected": _calc("M!C1", [], ("=INDIRECT(A1)", "M!C1", "M!C1")),
        "incomplete": _calc("M!D1", [], ("=INDIRECT(A1)", "M!D1", "M!D1")),
    }
    analysis = {
        "selected": {"observed_cases": 2, "dependencies": [{"id": "age"}, {"id": "selector"}],
                     "input_lineage": ["age", "selector"]},
        "incomplete": {"observed_cases": 1, "dependencies": [{"id": "age"}, {"id": "selector"}],
                       "input_lineage": ["age", "selector"], "issues": ["unmapped source read"]},
    }
    plan = build_plan({
        "ontology": {"inputs": {"age": _input("IssueAge", "M!B1"),
                                "selector": _input("Selector", "M!A1", "fixed_source")},
                     "calculations": calculations},
        "object_analysis": {"basis": "observed_union", "objects": analysis},
    }, {})
    selected = plan["objects"]["selected"]
    incomplete = plan["objects"]["incomplete"]
    assert selected["axes"] == incomplete["axes"] == "review"
    assert selected["observed_axes"] == "P"
    assert incomplete["observed_axes"] == "review"
    assert incomplete["observed_known_axes"] == "P"
    assert plan["summary"]["observed_path_axes"] == {"P": 1, "review": 1}
    assert plan["optimization"]["reuse_axes"] == {}


def test_verified_blanks_exclude_writable_and_formula_owned_cells(tmp_path):
    book = Workbook()
    sheet = book.active
    sheet.title = "M"
    sheet["A2"], sheet["A3"] = 0, '=IF(TRUE,"",0)'
    sheet["D1"] = ArrayFormula("D1:D2", "=TRANSPOSE(H1:I1)")
    sheet["E1"] = DataTableFormula("E1:E2", r1="$I$1")
    path = tmp_path / "blank.xlsx"
    book.save(path)
    book.close()
    with path.open("rb") as stream:
        signature = file_digest(stream, "sha256").hexdigest()

    references = {
        "blank": 'IF(A1="",1,2)', "literal": "A2", "formula": "A3", "request": "A4",
        "array_follower": "D2", "table_follower": "E2", "false_guard": "IF(TRUE,A1,A3)",
        "dynamic": "INDIRECT(A1)", "missing_sheet": "'Other Sheet'!A1",
    }
    calculations = {key: _calc(f"M!B{row}", [], (f"={ref}", f"M!B{row}", f"M!B{row}"))
                    for row, (key, ref) in enumerate(references.items(), 1)}
    item = _input("IssueAge", "M!A4")
    item["boundary_id"] = "age"
    design = {
        "source": {"step1_source_copy_path": str(path)},
        "design": {"tool_interface": {"support_domain": {"status": "exact_cases"},
                                      "objects": [{"variable_id": "age", "mutability": "mutable"}]}},
        "ontology": {"source_sha256": signature, "scope": "exact_cases", "review": [],
                     "inputs": {"age": item}, "calculations": calculations},
        "object_analysis": {"basis": "observed_union", "objects": {
            "blank": {"observed_cases": 1, "input_lineage": [], "issues": ["unmapped source read"]},
        }},
    }
    binding = {"source_sha256": signature}
    objects = build_plan(design, binding)["objects"]
    assert {key: row["axes"] for key, row in objects.items() if row["axes"] != "review"} == {
        "blank": "fixed", "request": "P",
    }
    assert any("blank in the verified workbook" in line for line in objects["blank"]["axis_evidence"])
    assert objects["blank"]["observed_axes"] == "review"

    unbound = deepcopy(design)
    unbound["design"]["tool_interface"]["objects"] = []
    assert build_plan(unbound, binding)["objects"]["blank"]["axes"] == "review"
    path.write_bytes(path.read_bytes() + b"different workbook hash")
    assert build_plan(design, binding)["objects"]["blank"]["axes"] == "review"


def test_legacy_calculation_plan_needs_refresh_only_before_initial_generation(tmp_path):
    binding = {"source_sha256": "source", "design_revision": 1,
               "design_sha256": "design-json", "design_md_sha256": "design-md"}
    design = {"revision": 1, "artifact": {"json_sha256": "design-json", "md_sha256": "design-md"}}
    summary = {"classified": 3}
    artifact = {"json": "calculation_plan.json", "md": "calculation_plan.md"}
    (tmp_path / artifact["json"]).write_bytes(conversion_workflow.json_bytes(
        {"schema_version": "calculation.plan.v1", "binding": binding, "summary": summary},
    ))
    (tmp_path / artifact["md"]).write_text("# Saved classification\n", encoding="utf-8")
    for kind in ("json", "md"):
        artifact[kind + "_sha256"] = conversion_workflow.hash_file(tmp_path / artifact[kind])
    manifest = {
        "schema_version": "conversion.workflow.v2", "origin": "native",
        "source": {"workbook_sha256": "source"},
        "stages": {"3": {"current_revision": 1, "revisions": [design]}},
        "calculation_plan": {"revision": 1, "artifact": artifact, "binding": binding, "summary": summary},
    }

    initial = plan_status(tmp_path, manifest, "approved")
    assert initial["status"] == "stale"
    assert "Run workflow calculate" in initial["reasons"][0]

    manifest["stages"]["4"] = {
        "current_revision": 1, "revisions": [{"revision": 1, "decisions": [{"decision": "approve"}]}],
    }
    saved = deepcopy(manifest)
    generated = plan_status(tmp_path, manifest, "approved")
    assert generated["status"] == "pass"
    assert generated["summary"] == summary
    assert manifest == saved
