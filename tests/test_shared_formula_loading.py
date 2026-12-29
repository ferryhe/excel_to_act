"""Shared formulas follow workbook geometry rather than sheet XML order."""
from contextlib import closing
from pathlib import Path
from types import SimpleNamespace
import json
from zipfile import ZipFile
from xml.etree import ElementTree as ET

from openpyxl import Workbook
import pytest

from excel_parity_support import build_plan, read_source, run_standalone, source_programs
from excel_to_act.graph.builder import RegexFormulaGraphBuilder
from excel_to_act.ingest.openpyxl_reader import OpenpyxlWorkbookReader
from excel_to_act.ingest import shared_formulas
from excel_to_act.ingest.shared_formulas import load_formula_workbook
from excel_to_act.inventory.extractor import OpenpyxlInventoryExtractor
from excel_to_act.references import a1_reference
from excel_to_act.steps.conversion_workflow import hash_file
from excel_to_act.steps.step1.source_scan import SourceScanError, scan_step1_source
from excel_to_act.steps.step3 import calculation
from excel_to_act.steps.step3.calculation import CalculationBlocked, ExcelError
from excel_to_act.steps.step3.design import _check_scenario_source_literals
from excel_to_act.views import studio_excel
from excel_to_act.views.studio_candidates import _resolver


SHEET = "Intake Annex"
RATES = "Owner's Rates"
QUALIFIED = "'Owner''s Rates'!$C6:'OWNER''S RATES'!D$5"
NS = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"


def _book(path, input_value=2, *, second_ref="J10:J11", stray=False, sheet_encoding="utf-8", escape_type=False, master_row=9, moved_left=False):
    book = Workbook()
    sheet = book.active
    sheet.title = SHEET
    rates = book.create_sheet(RATES)
    master = f"G{master_row}"
    for addr, value in {"B8": input_value, "B9": 3, "B10": 4, "B11": 5, "E4": 10,
                        "C11": 1, "D11": 2, "C12": 3, "D12": 4,
                        "G8": "=0", master: f"=$B{master_row}+$E$4", "J10": "=$B10+20", "J11": "=0",
                        "F14": "=SUM(D12:C11)", "G14": f"=SUM({QUALIFIED})", "G15": "=0",
                        "K14": "=SUM('Intake Annex'!C11:'Owner''s Rates'!D5)",
                        "K15": "=SUM('Intake Annex:Owner''s Rates'!C11:D12)"}.items():
        sheet[addr] = value
    if stray:
        sheet["J12"] = "=0"
    if moved_left:
        for addr, value in {"C20": 2, "C21": 4, "E34": 6, "E35": 8,
                            "N20": "=C20+3", "N21": "=0", "F34": "=E34+5", "F35": "=0"}.items():
            sheet[addr] = value
        sheet["D36"].number_format = "0.00"
    for addr, value in {"C5": 1, "D5": 2, "C6": 3, "D6": 4, "C7": 5, "D7": 6,
                        "H8": "=$C5+1", "H9": "=0"}.items():
        rates[addr] = value
    book.save(path)
    parts = {
        "xl/worksheets/sheet1.xml": {"G8": ("5", None), master: ("5", f"G8:{master}"),
                                    "J10": ("5", second_ref), "J11": ("5", None),
                                    "G14": ("7", "G14:G15"), "G15": ("7", None)},
        "xl/worksheets/sheet2.xml": {"H8": ("5", "H8:H8"), "H9": ("5", None)},
    }
    if stray:
        parts["xl/worksheets/sheet1.xml"]["J12"] = ("5", None)
    if moved_left:
        parts["xl/worksheets/sheet1.xml"].update(
            N20=("21", "N20:N21"), N21=("21", None), F34=("21", "F34:F35"), F35=("21", None))
    with ZipFile(path) as archive:
        data = {name: archive.read(name) for name in archive.namelist()}
    for name, groups in parts.items():
        tree = ET.fromstring(data[name])
        for cell in tree.iter(f"{NS}c"):
            address = cell.get("r")
            if address in groups:
                formula = cell.find(f"{NS}f")
                index, span = groups[address]
                formula.set("t", "shared")
                formula.set("si", index)
                if span is None:
                    formula.text = None
                else:
                    formula.set("ref", span)
        data[name] = ET.tostring(tree, encoding=sheet_encoding)
        if escape_type:
            data[name] = data[name].replace(b't="shared"', b't="shar&#101;d"')
    with ZipFile(path, "w") as archive:
        for name, xml in data.items():
            archive.writestr(name, xml)
    return path


@pytest.mark.parametrize(("address", "formula", "wanted"), [
    (f"{SHEET}!G8", "=$B8+$E$4", 12),
    (f"{SHEET}!J10", "=$B10+20", 24),
    (f"{SHEET}!J11", "=$B11+20", 25),
    (f"{RATES}!H9", "=$C6+1", 4),
    (f"{SHEET}!F14", "=SUM(D12:C11)", 10),
    (f"{SHEET}!G14", f"=SUM({QUALIFIED})", 10),
    (f"{SHEET}!G15", f"=SUM({QUALIFIED.replace('$C6', '$C7')})", 21),
])
def test_shared_source_and_active_formula_match(tmp_path, address, formula, wanted):
    path = _book(tmp_path / "work.xlsx")
    results, trace = read_source(path, [address])
    assert results[address] == wanted
    record = next(cell for cell in trace["cells"] if cell["address"] == address)
    assert record["formula"] == formula
    if address == f"{SHEET}!G8":
        assert record["shared_formula_origin"] == f"{SHEET}!G9"
    facts = scan_step1_source(path)
    sheet, coord = address.split("!")
    fact = next(cell for cell in facts["cells"] if (cell["sheet"], cell["address"]) == (sheet, coord))
    assert fact["normalized_formula"] == formula
    if coord == "G8":
        assert fact["raw_formula_text"] is None
        assert fact["raw_formula_attributes"] == {"t": "shared", "si": "5"}
        assert facts["shared_formula_masters"][fact["identity"]] == "G9"


@pytest.mark.parametrize(("address", "prerequisites"), [
    ("G8", (f"{SHEET}!B8", f"{SHEET}!E4")),
    ("J11", (f"{SHEET}!B11",)),
    ("F14", (f"{SHEET}!C11:D12",)),
    ("G15", (f"{RATES}!C5:D7",)),
])
def test_shared_formula_static_and_active_dependencies_agree(tmp_path, address, prerequisites):
    path = _book(tmp_path / "work.xlsx")
    location = f"{SHEET}!{address}"
    manifest = OpenpyxlWorkbookReader().read_manifest(path)
    inventory = OpenpyxlInventoryExtractor().extract(path, manifest)
    graph = RegexFormulaGraphBuilder().build(inventory)
    labels = {node.id: node.label for node in graph.nodes}
    static_edges = {labels[edge.target] for edge in graph.edges if edge.source == f"cell:{location}"}
    assert static_edges == set(prerequisites)
    _, trace = read_source(path, [location])
    assert {edge["prerequisite"] for edge in trace["edges"] if edge["consumer"] == location} == static_edges


@pytest.mark.parametrize(("kwargs", "follower"), [
    ({"second_ref": "G8:J11"}, "G8"),
    ({"stray": True}, "J12"),
])
def test_conflicting_groups_have_located_blockers(tmp_path, kwargs, follower):
    path = _book(tmp_path / "invalid.xlsx", **kwargs)
    detail = rf"Intake Annex!{follower}.*\b5\b.*G9.*J10"
    with pytest.raises(SourceScanError, match=detail):
        scan_step1_source(path)
    with pytest.raises(CalculationBlocked, match=detail):
        read_source(path, [f"{SHEET}!{follower}"])


@pytest.mark.parametrize("address", ["K14", "K15"])
def test_different_sheets_are_not_one_range(tmp_path, address):
    path = _book(tmp_path / "cross.xlsx")
    with pytest.raises(CalculationBlocked, match=rf"{SHEET}!{address}: unsupported or external reference syntax"):
        read_source(path, [f"{SHEET}!{address}"])
    inventory = OpenpyxlInventoryExtractor().extract(path, OpenpyxlWorkbookReader().read_manifest(path))
    graph = RegexFormulaGraphBuilder().build(inventory)
    assert not any(edge.source == f"cell:{SHEET}!{address}" for edge in graph.edges)
    assert any(issue.source_location.address == address for issue in graph.unsupported_features)


@pytest.mark.parametrize("read_only", [False, True])
@pytest.mark.parametrize("encoding", ["utf16", "escaped-shared-type"])
def test_formula_reader_handles_encoded_parts(tmp_path, encoding, read_only):
    path = _book(tmp_path / "encoded.xlsx", sheet_encoding="utf-16" if encoding == "utf16" else "utf-8",
                 escape_type=encoding == "escaped-shared-type")
    original = path.read_bytes()
    with closing(load_formula_workbook(path, read_only=read_only)) as book:
        assert book[SHEET]["G8"].value == "=$B8+$E$4"
        assert book[SHEET]["J11"].value == "=$B11+20"
        assert book[SHEET]["G15"].value == f"=SUM({QUALIFIED.replace('$C6', '$C7')})"
        resolve = _resolver(book)
        assert resolve(SHEET, "D12:C11") == (SHEET, 3, 11, 4, 12)
        assert resolve(SHEET, QUALIFIED) == (RATES, 3, 5, 4, 6)
    assert path.read_bytes() == original


def test_eager_formula_reader_streams_ordinary_worksheets(tmp_path, monkeypatch):
    path = tmp_path / "ordinary-eager.xlsx"
    book = Workbook()
    sheet = book.active
    sheet["A1"], sheet["A2"] = '="shared"', "échéance"
    book.save(path)
    book.close()

    def no_overlay(*_):
        pytest.fail("ordinary eager worksheet was materialized for formula expansion")

    monkeypatch.setattr(shared_formulas, "_expanded_sheet", no_overlay)
    with closing(load_formula_workbook(path)) as loaded:
        assert loaded.active["A1"].value == '="shared"'
        assert loaded.active["A2"].value == "échéance"


def _studio_grid(tmp_path, monkeypatch, path, sheet):
    manifest = tmp_path / studio_excel.wf.MANIFEST_NAME
    manifest.write_text("{}", encoding="utf-8")
    source = {"step1_source_copy_path": str(path), "workbook_sha256": studio_excel.wf.hash_file(path)}
    monkeypatch.setattr(studio_excel.wf, "load_workflow", lambda _: (tmp_path, {"source": source}))
    return studio_excel.read_excel(tmp_path, {"op": "grid", "sheet": sheet,
                                              "manifest": studio_excel.wf.hash_file(manifest)})


def test_studio_grid_streams_ordinary_top_rows(tmp_path, monkeypatch):
    path = tmp_path / "ordinary.xlsx"
    book = Workbook()
    sheet = book.active
    sheet["A1"], sheet["A2"], sheet["A200"] = "=A2+1", 5, "outside viewport"
    book.save(path)

    def no_full_sheet(*_):
        pytest.fail("ordinary viewport materialized the whole worksheet")

    monkeypatch.setattr(shared_formulas, "_expanded_sheet", no_full_sheet)
    grid = _studio_grid(tmp_path, monkeypatch, path, sheet.title)
    assert grid["rowCount"] == 32 and grid["maxRow"] == 200
    assert [(item["address"], item["formula"], item["value"]) for item in grid["cells"]] == [
        ("Sheet!A1", "=A2+1", ""), ("Sheet!A2", "", "5"),
    ]


@pytest.mark.parametrize("encoding", ["utf-16", "escaped-shared-type"])
def test_studio_grid_reads_a_shared_master_after_the_window(tmp_path, monkeypatch, encoding):
    path = _book(tmp_path / "delayed.xlsx", master_row=42, sheet_encoding="utf-16" if encoding == "utf-16" else "utf-8",
                 escape_type=encoding == "escaped-shared-type")
    grid = _studio_grid(tmp_path, monkeypatch, path, SHEET)
    cells = {item["address"]: item for item in grid["cells"]}
    assert grid["rowCount"] == 32 and grid["maxRow"] == 42
    assert cells[f"{SHEET}!G8"]["formula"] == "=$B8+$E$4"
    assert f"{SHEET}!G42" not in cells


def test_a1_cache_keeps_context_bounds_and_invalid_results():
    operand = "D12:$C$11"
    for sheet in (SHEET, RATES):
        area, anchors = a1_reference(operand, sheet)
        assert area.address == f"{sheet}!C11:D12"
        assert anchors == operand
        assert a1_reference(operand, sheet) == (area, anchors)
    for _ in range(2):
        assert a1_reference("A1048577:B2", SHEET) is None
        assert a1_reference(f"{SHEET}!A1:'Owner''s Rates'!B2", SHEET) is None


@pytest.mark.parametrize(("change", "expected"), [(2, 12), (30, 40), (2, 12), ("#DIV/0!", {"excel_error": "#DIV/0!"})],
                         ids=["original", "changed", "restored", "error"])
def test_isolated_python_replays_shared_formulas(tmp_path, change, expected):
    path = _book(tmp_path / "scenario.xlsx", change)
    output = {addr: f"{SHEET}!{addr}" for addr in ("G8", "J11", "F14", "G15")}
    values, trace = read_source(path, output.values())
    source = {cell["address"]: cell["value"] for cell in trace["cells"] if cell["role"] == "source_value"}
    raw = {f"entry_{index}": key for index, key in enumerate(source)}
    plan, _ = build_plan(trace, raw, output)
    portable = run_standalone(path, plan, trace, source_programs(trace), source, output.values(), "shared", tmp_path)
    assert not path.exists()
    wanted = {"G8": expected, "J11": 25, "F14": 10, "G15": 21}
    assert portable["targets"] == {output[name]: value for name, value in wanted.items()}
    assert {name: {"excel_error": value.code} if isinstance(value, ExcelError) else value
            for name, addr in output.items() if (value := values[addr]) is not None} == wanted


@pytest.mark.parametrize("route", ["design", "bundle", "varied-oracle"])
def test_leftward_shared_group_survives_workflow_reopens(tmp_path, monkeypatch, route):
    path = _book(tmp_path / "moved-left.xlsx", moved_left=True)
    targets = {"initial": f"{SHEET}!N21", "renewal": f"{SHEET}!F35"}
    values, trace = read_source(path, targets.values())
    assert values == {f"{SHEET}!N21": 7, f"{SHEET}!F35": 13}
    assert {row["address"]: row["formula"] for row in trace["cells"] if row["role"] == "calculated_formula"} == {
        f"{SHEET}!N21": "=C21+3", f"{SHEET}!F35": "=E35+5",
    }

    if route == "design":
        scenario = {"scenario_id": "renewal", "primary_inputs": {
            "base": {"source_cell": f"{SHEET}!E35", "source_literal": 8},
        }}
        receipt = _check_scenario_source_literals({"scenarios": [scenario]}, path, hash_file(path))
        assert receipt["status"] == "pass" and receipt["assertion_count"] == 1
        scenario["primary_inputs"]["base"]["source_cell"] = f"{SHEET}!F35"
        with pytest.raises(ValueError, match=r"is a formula, not a source literal"):
            _check_scenario_source_literals({"scenarios": [scenario]}, path, hash_file(path))
    elif route == "bundle":
        raw = {cell["address"]: cell["value"] for cell in trace["cells"] if cell["role"] == "source_value"}
        plan, _ = build_plan(trace, {f"input_{idx}": key for idx, key in enumerate(raw)}, targets)
        isolated = run_standalone(path, plan, trace, source_programs(trace), raw, targets.values(), "moved", tmp_path)
        assert not path.exists()
        assert isolated["targets"] == values
    else:
        monkeypatch.setattr(calculation, "os", SimpleNamespace(name="nt"))
        monkeypatch.setattr(calculation.shutil, "which", lambda _: "powershell.exe")
        requests = []

        def native_boundary(args, **_kwargs):
            request = Path(args[args.index("-RequestPath") + 1])
            requests.append(json.loads(request.read_bytes()))
            return SimpleNamespace(returncode=1, stderr="source checks passed", stdout="")

        monkeypatch.setattr(calculation.subprocess, "run", native_boundary)
        result = calculation.capture_excel_oracle(
            path, tmp_path.parent / f"{tmp_path.name}-oracle", targets=[], ranges=[f"{SHEET}!F35"],
            input_overrides=[{"address": f"{SHEET}!E35", "value": 9}], input_sha256="a" * 64,
            scenario_id="override",
        )
        assert result["reason"] == "native Excel oracle failed: source checks passed"
        assert requests[0]["input_overrides"] == [
            {"sheet": SHEET, "address": "E35", "qualified_address": f"{SHEET}!E35", "value": 9},
        ]


@pytest.mark.parametrize(("field", "replacement", "accept"), [
    ("legacy", None, True),
    ("current", None, True),
    ("shared_formula_origin", f"{SHEET}!G10", False),
    ("shared_formula_origin", None, False),
    ("formula", "=13", False),
    ("value", 13, False),
])
def test_exact_case_replays_sealed_shared_formula_trace(tmp_path, monkeypatch, field, replacement, accept):
    from hashlib import sha256

    from excel_to_act.steps.step4 import modular_bundle as bundle

    source = _book(tmp_path / "shared.xlsx")
    target = f"{SHEET}!G8"
    results, trace = read_source(source, [target], complete_arrays=True)
    assert results[target] == 12
    record = next(cell for cell in trace["cells"] if cell["address"] == target)
    assert record["shared_formula_origin"] == f"{SHEET}!G9"
    if field in {"legacy", "formula", "value"}:
        del record["shared_formula_origin"]
    if field not in {"legacy", "current"}:
        record[field] = replacement
    values = {bundle._address_key(cell["address"]): cell["value"] for cell in trace["cells"]
              if cell["role"] == "source_value"}
    plan, _ = build_plan(trace, {"amount": f"{SHEET}!B8", "addend": f"{SHEET}!E4"}, {"out": target})
    profile = {"source_sha256": trace["source_sha256"]}
    boundary = "a" * 64
    refs = {}

    def bind(name, value):
        path = tmp_path / f"{name}.json"
        path.write_text(json.dumps(value), encoding="utf-8")
        refs[name] = {"path": str(path), "sha256": hash_file(path)}
        return path

    bind("plan", plan)
    bind("profile", profile)
    bind("raw_request", {"input_overrides": []})
    bind("public_request", {"inputs": {}, "external_data": {}})
    input_hash = sha256(b"[]").hexdigest()
    bind("producer", {"source_sha256": trace["source_sha256"], "input_sha256": input_hash,
                      "cuts": {}, "boundary_json": {"sha256": boundary}})
    trace.update(input_sha256=input_hash, request_sha256=refs["raw_request"]["sha256"],
                 producer_sha256=refs["producer"]["sha256"])
    sealed_trace = bind("trace", trace)
    monkeypatch.setattr(bundle, "verify_case_semantic_pair", lambda *_: (plan, profile, {}))
    monkeypatch.setattr(bundle, "verify_native_case_producer", lambda *_: None)
    monkeypatch.setattr(bundle, "validate_family_coverage", lambda *_: None)
    variants = []

    def generate():
        return bundle._verified_case_layout([refs], {}, [], source, plan, profile, trace, [target], {},
                                            values, variants, boundary_artifact_sha256=boundary)

    if accept:
        proof, = generate()
        assert len(variants) == 1
        assert proof["trace_sha256"] == refs["trace"]["sha256"] == variants[0]["metadata"]["trace_sha256"]
    else:
        with pytest.raises(CalculationBlocked, match="exact-case source cells closure differs from trace"):
            generate()
        assert not variants
    assert hash_file(sealed_trace) == refs["trace"]["sha256"]
    assert hash_file(source) == trace["source_sha256"]
