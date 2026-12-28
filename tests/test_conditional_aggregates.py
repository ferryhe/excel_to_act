from datetime import datetime
import json
import subprocess
import sys

from openpyxl import Workbook
from openpyxl.styles import PatternFill
from openpyxl.utils.cell import get_column_letter
from openpyxl.utils.datetime import CALENDAR_MAC_1904, CALENDAR_WINDOWS_1900, to_excel
from openpyxl.workbook.defined_name import DefinedName
import pytest

from excel_parity_support import build_plan, read_source, run_standalone, source_programs
from excel_to_act.steps.conversion_workflow import hash_file
from excel_to_act.steps.step3.calculation import ExcelError
from excel_to_act.steps.step4.generalize import _prepare
from excel_to_act.steps.step5.output_scope import OutputScope
from excel_to_act.steps.step5.workflow import _active_dependency_graph, _address_key, _verify_python


def make_workbook(path, sheet, ledger, row, col, result_row, result_col, case):
    book = Workbook()
    output = book.active
    output.title = sheet
    data = book.create_sheet(ledger)
    c, d, e, f, g = [get_column_letter(col + i) for i in range(5)]
    target = get_column_letter(result_col)
    quoted = "'" + ledger.replace("'", "''") + "'"
    criterion = f"${target}{result_row}"
    output[criterion.replace("$", "")] = "beta" if case == "changed" else "alpha"
    rows = [
        ("Alpha", 1, 10),
        ("alpha", 2, 20),
        ("beta", 2 if case != "changed" else 0, 30),
        ("beta" if case == "changed" else "no", 2, "#N/A" if case == "error" else 50),
        ("a*b", 2, 11),
        ("a?b", 2, "75"),
        ("=\"\"", 0, 8),
        (None, 0, 5),
        (2, 0, 12),
        ("2", 0, 13),
        ("#DIV/0!", 0, "#REF!"),
        ("0", True, 0),
    ]
    if case == "error":
        rows[3] = ("alpha", 2, "#N/A")
    for y, values in enumerate(rows, row):
        for x, value in enumerate(values, col):
            data.cell(y, x).value = value
    data.cell(row + 60, col, "alpha")
    end = row + len(rows) - 1
    keys = f"{quoted}!${c}${row}:${c}${end}"
    flags = f"{quoted}!{d}${row}:{d}${end}"
    values = f"{quoted}!${e}${row}:${e}${end}"
    full = f"{quoted}!${c}:${c}"
    whole_flags = f"{quoted}!${d}:${d}"
    book.defined_names.add(DefinedName("ItemTags", attr_text=keys))
    book.defined_names.add(DefinedName("Amounts", attr_text=values))
    cancellation = get_column_letter(col + 6)
    for index, number in enumerate((10**16, 1, -(10**16), 739), row):
        data[f"{cancellation}{index}"] = number
    cases = {
        "sum_selected": (f'SUMIFS({values},{keys},{criterion},{flags},">1")',
                         {"changed": 50, "error": "#N/A"}.get(case, 20)),
        "count_selected": (f'COUNTIFS({keys},{criterion},{flags},">1")', 2 if case == "error" else 1),
        "average_selected": (f'AVERAGEIFS({values},{keys},{criterion},{flags},">1")',
                             {"changed": 50, "error": "#N/A"}.get(case, 20)),
        "absolute_column": (f"COUNTIF({full},{criterion})", 2 if case == "changed" else (4 if case == "error" else 3)),
        "blank_full": (f'COUNTIF({full},"")', 1_048_565),
        "two_columns": (f'COUNTIF({quoted}!${f}:${g},"=")', 2_097_152),
        "full_block": (f'COUNTIFS({full},"",{whole_flags},"")', 1_048_563),
        "fixed_result_error": (f'SUMIFS({values},{keys},#DIV/0!)', "#REF!"),
        "blank_criterion": (f'SUMIFS({values},{keys},"")', 13),
        "no_matches": (f'SUMIFS({values},{keys},"missing")', 0),
        "no_average": (f'AVERAGEIFS({values},{keys},"missing")', "#DIV/0!"),
        "wrong_shape": (f'COUNTIFS({keys},"alpha",{quoted}!{d}{row}:{e}{row},"<>")', "#VALUE!"),
        "whole_finite_shape": (f'COUNTIFS({full},"alpha",{flags},"<>")', "#VALUE!"),
        "escaped_star": (f'COUNTIF({keys},"a~*b")', 1),
        "escaped_question": (f'COUNTIF({keys},"a~?b")', 1),
        "wildcard": (f'COUNTIF({keys},"A?b")', 2),
        "numeric_equality": (f'COUNTIF({keys},"02")', 2),
        "numeric_order": (f'COUNTIF({keys},">1")', 1),
        "numeric_inequality": (f'COUNTIF({keys},"<>2")', len(rows) - 1),
        "empty_string": (f'COUNTIF({keys},"")', 2),
        "empty_cell": (f'COUNTIF({keys},"=")', 1),
        "present": (f'COUNTIF({keys},"<>")', len(rows) - 1),
        "text_order": (f'COUNTIF({keys},"<alpha")', 5),
        "bool_equality": (f'COUNTIF({flags},"TRUE")', 1),
        "source_error": (f'COUNTIF({keys},"#DIV/0!")', 1),
        "average_numeric_text": (f'AVERAGEIFS({values},{keys},"a?b")', 11),
        "named_result": (f'SUMIFS(Amounts,ItemTags,{criterion},{flags},">1")',
                         {"changed": 50, "error": "#N/A"}.get(case, 20)),
        "offset_result": (f'SUMIFS(OFFSET({quoted}!${e}${row},0,0,{len(rows)},1),{keys},{criterion},{flags},">1")',
                          {"changed": 50, "error": "#N/A"}.get(case, 20)),
        "full_explicit_span": (f'COUNTIFS({full},"",{quoted}!${d}$1:${d}$1048576,"")', 1_048_563),
        "accumulation_order": (
            f'SUMIFS({quoted}!{cancellation}{row}:{cancellation}{row + 3},{quoted}!{cancellation}{row}:{cancellation}{row + 3},"<>")',
            739,
        ),
    }
    extents = {}
    expected = {}
    for index, (name, (formula, value)) in enumerate(cases.items(), result_row + 1):
        address = f"{target}{index}"
        output[address] = "=" + formula
        extents[name] = f"{sheet}!{address}"
        expected[f"{sheet}!{address}"] = {"excel_error": value} if isinstance(value, str) else value
    raw = {
        "labels": f"{ledger}!{c}{row}:{c}{row + 5}",
        "other_labels": f"{ledger}!{c}{row + 7}:{c}{end}",
        "flags": f"{ledger}!{d}{row}:{d}{end}",
        "amounts": f"{ledger}!{e}{row}:{e}{end}",
        "distant_label": f"{ledger}!{c}{row + 60}",
        "criterion": f"{sheet}!{target}{result_row}",
        "cancellation": f"{ledger}!{cancellation}{row}:{cancellation}{row + 3}",
    }
    extents["empty_formula"] = f"{ledger}!{c}{row + 6}"
    book.save(path)
    book.close()
    return raw, extents, expected


@pytest.mark.parametrize("sheet,ledger,row,col,result_row,result_col", [
    ("Summary", "Ledger", 2, 1, 1, 5),
    ("Variance Panel", "April's detail", 18, 7, 6, 17),
])
@pytest.mark.parametrize("case", ["original", "changed", "restored", "error"])
def test_conditional_aggregates_native_cases(tmp_path, sheet, ledger, row, col, result_row, result_col, case):
    path = tmp_path / "conditions.xlsx"
    raw, outputs, expected = make_workbook(path, sheet, ledger, row, col, result_row, result_col, case)
    actual, trace = read_source(path, [*expected, outputs["empty_formula"]])
    assert {key: {"excel_error": value.code} if isinstance(value, ExcelError) else value
            for key, value in actual.items() if key in expected} == expected
    active = {edge["prerequisite"] for edge in trace["edges"] if edge["consumer"] == outputs["sum_selected"]}
    key_column, flag_column, value_column = map(get_column_letter, (col, col + 1, col + 2))
    selected_row = row + (3 if case == "changed" else 1)
    assert {f"{ledger}!{key_column}{row + 3}", f"{ledger}!{flag_column}{row + 2}",
            f"{ledger}!{value_column}{selected_row}"} <= active
    assert f"{ledger}!{value_column}{row + 2}" not in active
    assert len(trace["cells"]) < 100

    plan, _ = build_plan(trace, raw, outputs)
    first, last = get_column_letter(col), get_column_letter(col + 2)
    end = row + 11
    plan["reference_resolution"] = {"named_references": [
        {"name": name, "source_ref": f"{ledger}!{column}{row}:{column}{end}", "table_binding": {}}
        for name, column in (("ItemTags", first), ("Amounts", last))
    ]}
    inputs = {cell["address"]: cell["value"] for cell in trace["cells"] if cell["role"] == "source_value"}
    isolated = run_standalone(path, plan, trace, source_programs(trace), inputs, expected, case, tmp_path)
    assert isolated["targets"] == expected


def test_unstored_finite_blanks_need_no_raw_input_binding(tmp_path):
    path = tmp_path / "sparse.xlsx"
    book = Workbook()
    sheet = book.active
    sheet.title = "Gaps"
    sheet["C3"] = 12
    sheet["C9"] = 18
    sheet["H4"] = '=AVERAGEIFS(C3:C9,F3:F9,"")'
    book.save(path)
    book.close()

    outputs = {"average": "Gaps!H4"}
    expected = {"Gaps!H4": 15}
    values, trace = read_source(path, expected)
    assert values == expected
    reads = {cell["address"]: cell["value"] for cell in trace["cells"] if cell["role"] == "source_value"}
    assert reads == {"Gaps!C3": 12, "Gaps!C9": 18}
    cells = {_address_key(cell["address"]): cell for cell in trace["cells"]}
    assert cells["gaps!F3"]["role"] == cells["gaps!C8"]["role"] == "structural_blank"
    assert {"gaps!F3", "gaps!C8"} <= _active_dependency_graph(trace, cells)["gaps!H4"]
    scope = OutputScope.__new__(OutputScope)
    scope.roots = {"gaps!H4"}
    scope.programs = {"gaps!H4": ("average", ())}
    scope.formulas, scope.cases = set(), {}
    scope.check_case({**trace, "case_id": "blank", "branches": []}, {})
    assert scope.formulas == {"gaps!H4"}
    plan, _ = build_plan(trace, {"start": "Gaps!C3", "end": "Gaps!C9"}, outputs)
    isolated = run_standalone(path, plan, trace, source_programs(trace), reads, expected, "implicit blanks", tmp_path)
    assert isolated["targets"] == expected


@pytest.mark.parametrize("form", ["direct", "named", "whole_name"])
@pytest.mark.parametrize("mapped_blank", [False, True])
def test_styled_blank_in_approved_criteria_range(tmp_path, form, mapped_blank):
    path = tmp_path / "service.xlsx"
    book = Workbook()
    data = book.active
    data.title = "Service Orders"
    dashboard = book.create_sheet("Dashboard")
    data["C3"], data["C9"] = "Open", "Closed"
    data["C5"].fill = PatternFill("solid", fgColor="23ADFA")
    data["C7"] = '=""'
    raw = {"first": "Service Orders!C3", "last": "Service Orders!C9"}
    target = "Dashboard!H4"
    outputs = {"result": target, "empty_formula": "Service Orders!C7"}
    if form == "whole_name":
        ref, expected = "$C:$C", 1_048_573
        data["C700000"] = "Open"
        raw["distant"] = "Service Orders!C700000"
    else:
        ref, expected = "$C$3:$C$9", 5
    if mapped_blank:
        raw["optional"] = "Service Orders!C5"
    book.defined_names.add(DefinedName("ServiceTags", attr_text=f"'Service Orders'!{ref}"))
    dashboard["H4"] = f'=COUNTIF(\'Service Orders\'!{ref},"")' if form == "direct" else '=COUNTIF(servicetags,"")'
    book.save(path)
    book.close()

    _, trace = read_source(path, outputs.values())
    saved = {cell["address"]: cell["value"] for cell in trace["cells"] if cell["role"] == "source_value"}
    assert "Service Orders!C5" not in saved
    cells = {cell["address"]: cell for cell in trace["cells"]}
    if form != "whole_name":
        assert cells["Service Orders!C5"]["role"] == "structural_blank"
    else:
        assert "Service Orders!C5" not in cells
        assert {"consumer": target, "prerequisite": "Service Orders!C700000", "relationship": "cell_reference"} in trace["edges"]
        assert len(cells) < 12
    assert cells["Service Orders!C7"]["role"] == "calculated_formula"
    plan, _ = build_plan(trace, raw, outputs)
    if form != "direct":
        plan["reference_resolution"] = {"named_references": [
            {"name": "ServiceTags", "kind": "range", "source_ref": f"Service Orders!{ref}",
             "table_binding": {"kind": "table"}},
        ]}
    result = run_standalone(path, plan, trace, source_programs(trace), saved, [target], form, tmp_path)
    assert result["targets"] == {target: expected}
    bundle = tmp_path / "isolated"
    manifest = json.loads((bundle / "model_manifest.json").read_bytes())
    assert _verify_python(bundle, manifest) == []
    saved_values = json.loads((bundle / "source_values.json").read_bytes())
    if mapped_blank:
        assert saved_values["service orders!C5"] is None
        assert _isolated_edits(bundle, "service orders!C5", (None, "New label", None), ["result"]) == [
            [expected], [expected - 1], [expected],
        ]
    else:
        assert "service orders!C5" not in saved_values


@pytest.mark.parametrize("epoch", [CALENDAR_WINDOWS_1900, CALENDAR_MAC_1904])
def test_conditional_criteria_numeric_date_formats(tmp_path, epoch):
    path = tmp_path / "calendar.xlsx"
    book = Workbook()
    book.epoch = epoch
    data = book.active
    data.title = "Schedule"
    serial = to_excel(datetime(2026, 1, 1, 12), epoch)
    for row, value in enumerate((serial, serial + 1, serial, serial + 2), 7):
        cell = data.cell(row, 2, value)
        cell.number_format = "yyyy-mm-dd hh:mm"
        data.cell(row, 3, "yes" if row < 10 else "no")
    formulas = [
        (f"COUNTIF(B7:B10,{serial})", 2),
        ("COUNTIF(B7:B10,B7)", 2),
        ('SUMIFS(B7:B10,C7:C10,"yes")', serial * 3 + 1),
        ('AVERAGEIFS(B7:B10,C7:C10,"yes")', serial + 1 / 3),
    ]
    outputs, expected = {}, {}
    for index, (formula, value) in enumerate(formulas, 2):
        address = f"Schedule!H{index}"
        data[f"H{index}"] = "=" + formula
        outputs[f"out_{index}"] = address
        expected[address] = value
    book.save(path)
    book.close()
    actual, trace = read_source(path, expected)
    assert actual == expected
    raw = {"dates": "Schedule!B7:B10", "flags": "Schedule!C7:C10"}
    plan, _ = build_plan(trace, raw, outputs)
    saved = {cell["address"]: cell["value"] for cell in trace["cells"] if cell["role"] == "source_value"}
    assert isinstance(saved["Schedule!B7"], str)
    result = run_standalone(path, plan, trace, source_programs(trace), saved, expected, "numeric dates", tmp_path)
    assert result["targets"] == expected


def _isolated_edits(bundle, address, edits, outputs):
    code = '''
import json
import sys
sys.path.insert(0, ".")
from formula_families import FAMILY_FUNCTIONS
from input_adapter import build_values
from model import METADATA_SEED_BINDINGS_SHA256, SCENARIO_GUARD_SHA256, _json_value
from modular_runtime import CalculationBlocked
from pricing import run_pricing
address, edits, outputs = json.loads(sys.argv[1])
results = []
for edit in edits:
    values = build_values(scenario_guard_sha256=SCENARIO_GUARD_SHA256,
                          metadata_seed_bindings_sha256=METADATA_SEED_BINDINGS_SHA256,
                          raw_overrides={address: edit})
    try:
        result = run_pricing(values, FAMILY_FUNCTIONS)
        results.append([_json_value(result[key]) for key in outputs])
    except CalculationBlocked as exc:
        results.append({"blocked": str(exc)})
print(json.dumps(results))
'''
    request = json.dumps([address, edits, list(outputs)])
    run = subprocess.run([sys.executable, "-I", "-S", "-c", code, request], cwd=bundle,
                         capture_output=True, text=True, timeout=15, check=True)
    return json.loads(run.stdout)


def test_ordered_criteria_with_blank_filter_use_native_no_match(tmp_path):
    book = Workbook()
    data = book.active
    data.title = "Orders"
    for row, (label, amount) in enumerate(zip(("Open", "Closed", "Pending", "Withdrawn"), (10, 20, 30, 40)), 2):
        data.cell(row, 1, label)
        data.cell(row, 2, amount)
    formulas = {
        "count": '=COUNTIF(A2:A5,">="&D2)',
        "count_multiple": '=COUNTIFS(A2:A5,">"&D2,B2:B5,">10")',
        "total": '=SUMIFS(B2:B5,A2:A5,">="&D2)',
        "average": '=AVERAGEIFS(B2:B5,A2:A5,">="&D2)',
        "bare_ge": '=COUNTIF(A2:A5,">=")',
        "bare_lt": '=COUNTIF(A2:A5,"<")',
        "bare_le": '=COUNTIF(A2:A5,"<=")',
        "bare_gt": '=COUNTIF(A2:A5,">")',
    }
    outputs = {}
    for row, (key, formula) in enumerate(formulas.items(), 2):
        data[f"H{row}"] = formula
        outputs[key] = f"Orders!H{row}"
    blank = [0, 0, 0, {"excel_error": "#DIV/0!"}, 0, 0, 0, 0]
    changed = [2, 1, 70, 35, 0, 0, 0, 0]
    edits = (None, "Pending", None)
    for index, (selector, expected) in enumerate(zip(edits, (blank, changed, blank), strict=True)):
        source = tmp_path / f"filter-{index}.xlsx"
        data["D2"] = selector
        book.save(source)
        values, trace = read_source(source, outputs.values())
        assert [{"excel_error": value.code} if isinstance(value, ExcelError) else value
                for value in values.values()] == expected
        if index == 0:
            base, base_trace = source, trace
    book.close()

    plan, _ = build_plan(base_trace, {"labels": "Orders!A2:A5", "amounts": "Orders!B2:B5",
                                      "selector": "Orders!D2"}, outputs)
    saved = {cell["address"]: cell["value"] for cell in base_trace["cells"] if cell["role"] == "source_value"}
    result = run_standalone(base, plan, base_trace, source_programs(base_trace), saved, outputs.values(),
                            "blank ordered criterion", tmp_path)
    assert result["targets"] == dict(zip(outputs.values(), blank, strict=True))
    assert _isolated_edits(tmp_path / "isolated", "orders!D2", edits, outputs) == [blank, changed, blank]


def test_dynamic_offset_criteria_preserve_verified_blanks_after_a_shift(tmp_path):
    book = Workbook()
    data = book.active
    data.title = "Orders"
    data["F2"], data["F4"], data["G2"], data["H2"], data["H3"] = 12, 18, 21, 30, 31
    data["F3"].fill = PatternFill("solid", fgColor="23ADFA")
    data["J2"] = '=COUNTIF(OFFSET(F2,0,$B$1,3,1),"")'
    outputs = {"result": "Orders!J2"}
    raw = {"selector": "Orders!B1", "start": "Orders!F2", "end": "Orders!F4",
           "shifted": "Orders!G2", "other_start": "Orders!H2"}
    for index, (shift, target_column, expected) in enumerate(((0, "F", 1), (1, "G", 2), (0, "F", 1))):
        source = tmp_path / f"offset-{index}.xlsx"
        data["B1"] = shift
        book.save(source)
        values, trace = read_source(source, outputs.values())
        assert values == {"Orders!J2": expected}
        assert trace["dynamic_ranges"][0]["selected_range"] == f"Orders!{target_column}2:{target_column}4"
        cells = {cell["address"]: cell for cell in trace["cells"]}
        assert cells[f"Orders!{target_column}3"]["role"] == "structural_blank"
        if index == 0:
            base, base_trace = source, trace
    book.close()

    plan, _ = build_plan(base_trace, raw, outputs)
    saved = {cell["address"]: cell["value"] for cell in base_trace["cells"] if cell["role"] == "source_value"}
    result = run_standalone(base, plan, base_trace, source_programs(base_trace), saved, outputs.values(),
                            "dynamic criterion range", tmp_path)
    assert result["targets"] == {"Orders!J2": 1}
    assert _isolated_edits(tmp_path / "isolated", "orders!B1", (0, 1, 0, 2), outputs) == [
        [1], [2], [1], {"blocked": "worksheet coordinate is missing or ambiguous: orders, row 3, column 8"},
    ]


def test_native_wildcard_and_financial_criteria_in_isolated_bundle(tmp_path):
    path = tmp_path / "financial-criteria.xlsx"
    book = Workbook()
    sheet = book.active
    sheet.title = "Transactions"
    rows = [
        ("A~B", 5, 2), ("ab", 12, "2"), ("AB", 20, "$2"), ("ZZ", True, "$$2"),
        ("a~bravo", 3, "2$"), ("abacus", 30, "$2%"), ("abacus", False, "-$2"),
        ("a*b", 100, "$ - 2"), ("a?b", 100, "(200 %)"),
    ]
    for row, (code, amount, value) in enumerate(rows, 3):
        for col, cell in enumerate((code, amount, "yes", value), 1):
            sheet.cell(row, col, cell)
    checks = [
        ('COUNTIF(A3:A9,"a~b*")', 4),
        ('COUNTIFS(A3:A9,"a~b*",C3:C9,"yes")', 4),
        ('SUMIFS(B3:B9,A3:A9,"a~b*")', 62),
        ('AVERAGEIFS(B3:B9,A3:A9,"a~b*")', 62 / 3),
        ('COUNTIF(A3:A9,"a~b")', 1),
        ('COUNTIF(A3:A9,"*~")', 7),
        ('COUNTIF(A3:A11,"a~*b")', 1),
        ('COUNTIF(A3:A11,"a~?b")', 1),
        ('COUNTIF(D3:D11,"$2")', 3),
        ('COUNTIF(D3:D11,2)', 3),
        ('COUNTIFS(D3:D11,"200 %",C3:C11,"yes")', 3),
        ('COUNTIF(D3:D11,"($2)")', 3),
    ]
    outputs, wanted = {}, {}
    for row, (formula, expected) in enumerate(checks, 1):
        address = f"Transactions!H{row}"
        sheet[f"H{row}"] = "=" + formula
        outputs[f"out_{row}"] = address
        wanted[address] = expected
    book.save(path)
    book.close()

    actual, trace = read_source(path, wanted)
    assert actual == wanted
    raw = {key: f"Transactions!{col}3:{col}11" for key, col in
           (("codes", "A"), ("amounts", "B"), ("flags", "C"), ("numbers", "D"))}
    plan, _ = build_plan(trace, raw, outputs)
    saved = {cell["address"]: cell["value"] for cell in trace["cells"] if cell["role"] == "source_value"}
    isolated = run_standalone(path, plan, trace, source_programs(trace), saved, wanted, "native formats", tmp_path)
    assert isolated["targets"] == wanted


def test_named_header_criteria_read_only_selected_returns_and_keep_shape(tmp_path):
    path = tmp_path / "fees.xlsx"
    book = Workbook()
    desk = book.active
    desk.title = "Operations"
    for col, (name, amount) in enumerate((("open", 10), ("hold", "=20+1"), ("gap", None), ("done", 30)), 3):
        desk.cell(2, col, name)
        desk.cell(4, col, amount)
    desk["E4"].fill = PatternFill("solid", fgColor="23ADFA")
    panel = book.create_sheet("Summary")
    panel["D8"] = "open"
    names = {"Charges": "$C$4:$F$4", "FeeClasses": "$C$2:$F$2"}
    for name, span in names.items():
        book.defined_names.add(DefinedName(name, attr_text=f"Operations!{span}"))
    checks = {
        "selected": ('SUMIFS(Charges,FeeClasses,$D$8)', 10),
        "average": ('AVERAGEIFS(Charges,FeeClasses,$D$8)', 10),
        "gap": ('SUMIFS(Charges,FeeClasses,"gap")', 0),
        "ordinary_match": ('MATCH("open",FeeClasses,0)', 1),
        "different_shape": ('COUNTIFS(FeeClasses,"<>",Operations!C7:C10,"<>")', ExcelError("#VALUE!")),
    }
    outputs, expected = {}, {}
    for row, (key, (formula, value)) in enumerate(checks.items(), 2):
        panel[f"J{row}"] = "=" + formula
        outputs[key] = f"Summary!J{row}"
        expected[f"Summary!J{row}"] = value
    book.save(path)
    book.close()
    actual, trace = read_source(path, outputs.values())
    assert actual == expected
    cells = {record["address"]: record for record in trace["cells"]}
    assert cells["Operations!E4"]["role"] == "structural_blank"
    assert "Operations!D4" not in cells
    raw = {"status": "Operations!C2:F2", "opening": "Operations!C4",
           "closing": "Operations!F4", "selector": "Summary!D8"}
    plan, _ = build_plan(trace, raw, outputs)
    plan["reference_resolution"] = {"named_references": [
        {"name": name, "kind": "range", "source_ref": f"Operations!{span}",
         "table_binding": {"kind": "header_vector"}} for name, span in names.items()
    ]}
    saved = {record["address"]: record["value"] for record in trace["cells"] if record["role"] == "source_value"}
    result = run_standalone(path, plan, trace, source_programs(trace), saved, outputs.values(),
                            "named horizontal ranges", tmp_path)
    shape_error = {"excel_error": "#VALUE!"}
    assert result["targets"] == {**expected, outputs["different_shape"]: shape_error}
    bundle = tmp_path / "isolated"
    assert _isolated_edits(bundle, "summary!D8", ("done", "open", "hold"), outputs) == [
        [30, 30, 0, 1, shape_error], [10, 10, 0, 1, shape_error],
        {"blocked": "active source or formula value is missing: operations!D4"},
    ]

    layout = json.loads((bundle / "input_layout.json").read_bytes())
    checked = layout["named_bindings"]
    assert checked["charges"]["criteria_shape"] == [1, 4]
    assert checked["charges"]["items"][2] == {"criteria_blank": True, "missing_address": "operations!E4"}
    case = tmp_path / "plan.json"
    layout["variable_contract"] = {
        "external_source_mode": "rate_file", "mutable": {}, "external_specs": {},
        "support_domain": {"status": "exact_cases", "external_policy": {},
                           "cases": [{"plan": {"path": str(case), "sha256": hash_file(case)}}]},
    }
    values = json.loads((bundle / "source_values.json").read_bytes())
    assert not path.exists()
    _prepare(plan, layout, values, path, {"source_sha256": trace["source_sha256"]}, {})
    assert layout["named_bindings"] == checked
