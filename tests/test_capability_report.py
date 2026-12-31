import asyncio
from contextlib import contextmanager
import json
from pathlib import Path
import sys
from threading import Thread
from zipfile import ZipFile

from openpyxl import Workbook
from openpyxl.worksheet.formula import ArrayFormula
from openpyxl.worksheet.table import Table
import pytest
from typer.testing import CliRunner

from excel_to_act.interfaces.cli import app
from excel_to_act.report.capabilities import capability_report
from excel_to_act.steps import conversion_workflow as workflow
from excel_to_act.views.studio_server import make_server


@pytest.fixture
def book(tmp_path):
    path = tmp_path / "mixed.xlsx"
    wb = Workbook()
    ws = wb.active
    ws.title = "Model"
    for row in [("Rate", 3, "yes"), (20, 2, "YES"), (30, 1, None)]:
        ws.append(row)
    ws.add_table(Table(displayName="Rates", ref="A1:A3"))
    ws["D1"] = '=IF(TRUE, SUM(Rates[Rate]), MYSTERY(LOWER(C1), MORE(2^3)))'
    ws["D2"] = '=C1="YES"'
    ws["D3"] = ArrayFormula("D3:E4", '=TRANSPOSE({1,2;3,4})')
    ws["D5"] = "=SUM('Missing sheet'!B1,UNKNOWN(2))"
    ws["D6"] = "=SUM(LooseName,'[other.xlsx]Sheet'!A1)"
    ws["D7"] = "=SUM(B1) B2"
    ws["D8"] = '=IF(B1>2,B2+1,B3*4)'
    ws["D9"] = '=IF(B1>2,2,OTHER(1))'
    ws["D10"] = '=D2+1'
    ws["D11"] = '=SUM(B2:B3)'
    ws["D12"] = '=SUM(B2:C3)'
    wb.save(path)
    wb.close()
    return path


def test_scans_all_branches_and_keeps_denominators_separate(book, monkeypatch):
    def unexpected(*args, **kwargs):
        pytest.fail("static analysis must not evaluate a workbook")

    from excel_to_act.steps.step3.calculation import FormulaEvaluator

    monkeypatch.setattr(FormulaEvaluator, "__init__", unexpected)
    targets = ["Model!E4", "Model!D10", "Model!E5", "Model!D8"]
    report = capability_report(book, targets=targets, selector="Model!B1", bounds=(1, 10))
    assert report["schema_version"] == "excel.formula_capabilities.v1"
    assert report["coverage"]["formula_cells"] == 11
    assert report["coverage"]["parsed_formula_cells"] == 10
    assert report["coverage"]["recovered_expressions"] == 3
    assert report["coverage"]["array_anchors"] == 1
    assert report["coverage"]["array_followers"] == 3
    assert report["targets"]["counts"] == {"array_follower": 1, "formula": 2, "missing": 1}
    usage = {(row["kind"], row["operation"]): row for row in report["operations"]}
    assert usage["function", "LOWER"]["examples"] == ["Model!D1"]
    assert usage["function", "IF"]["count"] == 3
    assert usage["table", "structured_reference"]["count"] == 1
    assert usage["operator", "^"]["examples"] == ["Model!D1"]
    assert usage["array", "constant"]["count"] == 1
    gaps = {(row["backend"], row["code"], row["operation"]): row for row in report["gaps"]}
    assert gaps["python_modular", "unsupported_operation", "MORE"]["examples"] == ["Model!D1"]
    assert capability_report(book, targets=["Model!D2"])["backends"]["rust_generic"]["selected_targets"]["supported"] == 1
    assert gaps["cuda_hybrid_cpu", "unsupported_shape", "SUM"]["examples"] == ["Model!D12"]
    assert gaps["all", "external_reference", "reference"]["examples"] == ["Model!D6"]
    assert gaps["all", "missing_input", "reference"]["examples"] == ["Model!D5"]
    assert gaps["all", "parse_error", "formula"]["examples"] == ["Model!D7"]
    assert gaps["python_selector", "unsupported_context", "structured_reference"]["examples"] == ["Model!D1"]
    assert report["backends"]["rust_generic"]["selected_targets"]["unsupported"] >= 1
    assert report["backends"]["ruby"]["independent_run"]["status"] == "unverified"
    for name in ("python_modular", "rust_generic", "python_selector", "rust_selector", "cuda_device", "cuda_hybrid_cpu"):
        assert report["backends"][name]["independent_run"]["status"] == "unverified"
        assert report["backends"][name]["reconciliation"] == "unverified"
        assert sum(report["backends"][name]["formula_cells"].values()) == 11
    assert capability_report(book, targets=targets, selector="Model!B1", bounds=(1, 10)) == report


def test_selector_bounds_and_python_geometry_context(tmp_path):
    path = tmp_path / "selector.xlsx"
    wb = Workbook()
    ws = wb.active
    for value in (1, 3, 4):
        ws.append([value])
    ws["B1"] = "=IF(A1>1,INDEX(A2:A3,A1),0)"
    ws["B2"] = "=ROWS(IF(A1>1,A:A,B:B))"
    wb.save(path)
    wb.close()

    report = capability_report(path, targets=["Sheet!B1"], selector="Sheet!A1", bounds=(1, 2))
    assert {"python_selector", "rust_selector"} <= set(report["recommendation"]["candidates"])
    assert report["backends"]["rust_selector"]["code_generation"] == "not_attempted"
    assert report["backends"]["rust_generic"]["selected_targets"]["unsupported"] == 1
    geometry = capability_report(path, targets=["Sheet!B2"])
    assert geometry["backends"]["python_modular"]["selected_targets"]["supported"] == 1
    assert geometry["backends"]["python_selector"]["selector_context"] == "selector_and_integer_bounds_missing"


def test_capability_report_uses_cuda_sumproduct_geometry_and_read_limit(tmp_path):
    path = tmp_path / 'device-sumproduct.xlsx'
    workbook = Workbook()
    sheet = workbook.active
    for _ in range(5):
        sheet.append([1, 2, None, None, 3, 4])
    sheet['D1'] = '=SUMPRODUCT(A1:B2,E1:F2)'
    sheet['D2'] = '=SUMPRODUCT(A1:B2,A1:A4)'
    sheet['D3'] = '=SUMPRODUCT(A1:A5,B1:B5)'
    sheet['D4'] = '=SUMPRODUCT(A1:B2,A1:B2)+E1'
    sheet['D5'] = '=SUMPRODUCT(A1:B1,E1:F1,E2:F2)'
    sheet['D6'] = '=SUMPRODUCT(A1:B1,E1:F1,E2:F2,A2:B2,A3:B3)'
    workbook.save(path)
    workbook.close()

    report = capability_report(path, targets=[f'Sheet!D{row}' for row in range(1, 7)])
    assert report['backends']['cuda_device']['selected_targets'] == {'supported': 3, 'unverified': 0, 'unsupported': 3}
    assert report['backends']['rust_generic']['selected_targets']['supported'] == 6
    ruby = report['backends']['ruby']
    assert ruby['selected_targets'] == {'supported': 6, 'unverified': 0, 'unsupported': 0}
    assert ruby['code_generation'] == 'not_attempted'
    assert ruby['reconciliation'] == 'unverified'
    assert not any(gap['backend'] == 'ruby' and gap['code'] == 'unsupported_shape' for gap in report['gaps'])
    gaps = [row for row in report['gaps'] if row['backend'] == 'cuda_device']
    assert any('equally shaped' in gap['reason'] for gap in gaps)
    assert any('one to eight' in gap['reason'] for gap in gaps)


def test_rust_reports_numeric_dates_and_direct_reference_modes(tmp_path):
    path = tmp_path / 'references.xlsx'
    wb = Workbook()
    ws = wb.active
    ws['A1'], ws['A2'], ws['A1048576'] = 'alpha', True, 7
    for row, formula in enumerate((
        '=YEAR(DATE(2024,13,1))+DAY(60)', '=MATCH("ALPHA",A1:A2,0)', '=ROWS(A:A)+COUNT(A:A)',
        '=MATCH("A*",A1:A2,0)', '=MATCH(3,A1:A2,1)', '=MATCH(3,A:A,0)',
        '=YEAR("2024-01-15")', '=ROWS(IF(TRUE,A:A,B:B))', '=MATCH("Ａ",A1:A2,0)',
    ), 1):
        ws.cell(row, 2, formula)
    wb.save(path)
    wb.close()

    supported = capability_report(path, targets=['Sheet!B1', 'Sheet!B2', 'Sheet!B3', 'Sheet!B4', 'Sheet!B9'])
    assert supported['backends']['rust_generic']['selected_targets']['supported'] == 5
    assert supported['backends']['rust_selector']['selected_targets']['supported'] == 0
    limited = capability_report(path, targets=[f'Sheet!B{row}' for row in range(5, 9)])
    assert limited['backends']['rust_generic']['selected_targets']['unsupported'] == 4
    gaps = [gap for gap in limited['gaps'] if gap['backend'] == 'rust_generic']
    assert any(gap['operation'] == 'MATCH' and 'literal mode 0' in gap['reason'] for gap in gaps)
    assert any(gap['operation'] == 'YEAR' and 'date text' in gap['reason'] for gap in gaps)


@pytest.mark.parametrize(('formula', 'status'), [
    ('=MATCH("Al"&"*",A1:A3,0)', 'supported'),
    ('=YEAR("2024-01-"&"15")', 'unsupported'),
    ('=COUNT(C1&"")', 'unsupported'),
    ('=MATCH("ALPHA",A4:A4,0)', 'supported'),
    ('=COUNT("1,00"&C7)', 'unsupported'),
    ('=MATCH("BETA",A1:A2,0)', 'supported'),
    ('=MATCH(C2&"",A1:A3,0)', 'supported'),
    ('=YEAR(C3&"")', 'unverified'),
    ('=COUNT(C4&"")', 'unverified'),
    ('=MATCH("Al"&"pha",A1:A1,0)', 'supported'),
    ('=MATCH(C5,A1:A1,0)', 'supported'),
    ('=MATCH("BETA",A5:A5,0)', 'supported'),
    ('=MATCH(60,A1:A3,0)', 'supported'),
    ('=YEAR(DATE(2024,13,1))+DAY(C6)', 'supported'),
    ('=COUNT("1,000",C1,"7","1e2",1&"")', 'supported'),
    ('=COUNT(IF(TRUE,C1,"1,000"),C6+1)', 'supported'),
])
def test_rust_capabilities_distinguish_computed_text_modes(tmp_path, formula, status):
    path = tmp_path / 'computed-text.xlsx'
    wb = Workbook()
    ws = wb.active
    ws['A1'], ws['A2'], ws['A3'] = 'Alpha', '=IF(D1>0,"Beta","Ａlpha")', 60
    ws['A4'], ws['A5'] = '="Ａlpha"', '="Be"&"ta"'
    ws['C1'], ws['D1'] = '1,000', 1
    ws['C2'] = '=IF(D1>0,"Alpha","Al*")'
    ws['C3'] = '=IF(D1>0,"60","2024-01-15")'
    ws['C4'] = '=IF(D1>0,"7","1,000")'
    ws['C5'], ws['C6'] = '="Al"&"pha"', '=DATE(2024,2,29)'
    ws['C7'] = '=D2'
    ws['B1'] = formula
    wb.save(path)
    wb.close()

    report = capability_report(path, targets=['Sheet!B1'], selector='Sheet!D1', bounds=(1, 2))
    backends = report['backends']
    assert backends['rust_generic']['selected_targets'][status] == 1
    assert ('rust_generic' in report['recommendation']['candidates']) == (status == 'supported')
    text_gaps = {gap['code']: gap['status'] for gap in report['gaps']
                 if gap['backend'] == 'rust_generic' and 'Sheet!B1' in gap['examples']}
    assert text_gaps == {
        'supported': {},
        'unsupported': {'unsupported_context': 'unsupported'},
        'unverified': {'text_operand_unverified': 'unverified'},
    }[status]
    assert backends['python_modular']['selected_targets']['supported'] == 1
    assert all(backends[name]['selected_targets']['unsupported'] == 1
               for name in ('python_selector', 'rust_selector'))


@pytest.mark.parametrize(('formula', 'python_status', 'rust_status'), [
    ('=YEAR("45292"+0)', 'supported', 'supported'),
    ('=COUNT("7"+0)', 'supported', 'supported'),
    ('=YEAR(C2)', 'supported', 'supported'),
    ('=COUNT(C3)', 'supported', 'supported'),
    ('=YEAR(C4)', 'supported', 'supported'),
    ('=COUNT(IF("TrUe",C1*1,0))', 'supported', 'supported'),
    ('=MATCH(("6"&"0")+0,A1:A2,0)', 'supported', 'supported'),
    ('=YEAR("2024-01-15"+0)', 'supported', 'unsupported'),
    ('=COUNT(7+0)+YEAR(45292+0)', 'supported', 'supported'),
    ('=COUNT("7")+YEAR("45292")', 'supported', 'supported'),
    ('=COUNT("bad"+0)', 'supported', 'supported'),
    ('=COUNT(IF("FaLsE",C1*1,0))', 'supported', 'supported'),
    ('=YEAR(IFERROR(45292,"45292"+0))', 'supported', 'supported'),
    ('=YEAR(IFNA(#DIV/0!,"45292"+0))', 'supported', 'supported'),
    ('=COUNT(IFERROR(#VALUE!,"7"+0))', 'supported', 'supported'),
    ('=COUNT(C5)+YEAR(C5)', 'supported', 'supported'),
    ('=YEAR(C6)', 'unverified', 'unverified'),
    ('="7"+0', 'supported', 'supported'),
])
def test_known_arithmetic_text_limits_in_numeric_formula_arguments(tmp_path, formula, python_status, rust_status):
    path = tmp_path / 'arithmetic-text.xlsx'
    wb = Workbook()
    ws = wb.active
    ws['A1'], ws['A2'], ws['C1'], ws['B1'] = 60, 61, '7', formula
    ws['C2'], ws['C3'], ws['C4'], ws['C5'] = '="45292"+0', '="7"+0', '=C2', '=45292+0'
    ws['C6'], ws['C7'] = '=C7', '=C6'
    wb.save(path)
    wb.close()

    report = capability_report(path, targets=['Sheet!B1'])
    for backend, status in (('python_modular', python_status), ('rust_generic', rust_status)):
        assert report['backends'][backend]['selected_targets'][status] == 1
        assert (backend in report['recommendation']['candidates']) == (status == 'supported')
        assert any(gap['backend'] == backend and gap['code'] == 'arithmetic_text_coercion'
                   for gap in report['gaps']) == (status == 'unsupported')


@pytest.mark.parametrize(('formula', 'status'), [
    ('=COUNT(IF(TRUE,A:A,0))', 'supported'),
    ('=COUNT(IF(FALSE,0,IF(FALSE,0,A:A)))', 'supported'),
    ('=COUNT(IF(A:A,1,0))', 'unsupported'),
    ('=IF(TRUE,A:A,0)', 'unsupported'),
    ('=COUNT(A:A+0)', 'unsupported'),
])
def test_python_reports_whole_columns_in_count_value_branches(tmp_path, formula, status):
    path = tmp_path / 'count-columns.xlsx'
    wb = Workbook()
    ws = wb.active
    ws['A1'], ws['A1048576'], ws['B1'] = 4, 3, formula
    wb.save(path)
    wb.close()

    report = capability_report(path, targets=['Sheet!B1'])
    for backend in ('python_modular', 'rust_generic'):
        assert report['backends'][backend]['selected_targets'][status] == 1
        assert (backend in report['recommendation']['candidates']) == (status == 'supported')


@pytest.mark.parametrize(('formula', 'limited'), [
    ('=COUNT(A1:A2)', True),
    ('=MATCH(7,A1:A2,0)', True),
    ('=COUNT(A:A)', True),
    ('=COUNT(A1:A1048576)', True),
    ('=COUNT(IF(TRUE,A:A,0))', True),
    ('=COUNT(A1048575:A1048576)', True),
    ('=ROWS(A:A)', False),
    ('=ROWS(A1:A2)', False),
    ('=COUNT(A2:A3,B1:B2)', False),
    ('=COUNT(D:D)', False),
    ('=MATCH(7,D1:D2,0)', False),
    ('=MATCH(#N/A,A1:A2,0)', False),
    ('=COUNT(IF("bad",A:A,0))', False),
])
def test_arithmetic_text_limits_in_sparsely_consumed_ranges(tmp_path, formula, limited):
    path = tmp_path / 'sparse-ranges.xlsx'
    wb = Workbook()
    ws = wb.active
    ws['A1'], ws['A2'], ws['A3'] = '=B1*1', 7, '=4+1'
    ws['B1'], ws['A1048576'], ws['C1'] = '2024-01-15', '=B1*1', formula
    wb.save(path)
    wb.close()

    report = capability_report(path, targets=['Sheet!C1'])
    status = 'unsupported' if limited else 'supported'
    for backend in ('python_modular', 'rust_generic'):
        assert report['backends'][backend]['selected_targets'][status] == 1
        assert (backend in report['recommendation']['candidates']) == (not limited)
        assert any(gap['backend'] == backend and gap['code'] == 'arithmetic_text_coercion'
                   for gap in report['gaps']) == limited


@pytest.mark.parametrize(('condition', 'rust_status'), [
    ('"bad"', 'supported'),
    ('#N/A', 'supported'),
    ('"FALSE"', 'supported'),
    ('"TRUE"', 'unsupported'),
])
def test_count_report_ignores_text_arms_when_if_condition_errors(tmp_path, condition, rust_status):
    path = tmp_path / 'if-conditions.xlsx'
    wb = Workbook()
    wb.active['A1'] = f'=COUNT(IF({condition},"1,000"&"",0))'
    wb.save(path)
    wb.close()

    report = capability_report(path, targets=['Sheet!A1'])
    assert report['backends']['python_modular']['selected_targets']['supported'] == 1
    assert report['backends']['rust_generic']['selected_targets'][rust_status] == 1
    assert ('rust_generic' in report['recommendation']['candidates']) == (rust_status == 'supported')


def test_spill_reference_keeps_the_other_formula_branches(tmp_path):
    from excel_to_act.steps.step3.calculation import CalculationBlocked, _parse_formula

    path = tmp_path / "spill.xlsx"
    wb = Workbook()
    ws = wb.active
    ws.title = "Model"
    ws["A1"] = 1
    formula = '=IF(A1>0,SUM(B2#),MYSTERY(LOWER("B2#")))'
    ws["E1"] = formula
    wb.save(path)
    wb.close()
    with pytest.raises(CalculationBlocked):
        _parse_formula(formula, "Model", False)

    report = capability_report(path, targets=["Model!E1"])
    assert report["coverage"]["unparsed_formula_cells"] == 1
    operations = {(row["kind"], row["operation"]) for row in report["operations"]}
    assert {("operator", ">"), ("function", "LOWER"), ("function", "MYSTERY")} <= operations
    gaps = {(row["backend"], row["code"], row["operation"]): row for row in report["gaps"]}
    assert gaps["all", "spill_reference", "spill_reference"]["status"] == "unverified"
    assert gaps["python_modular", "unsupported_operation", "MYSTERY"]["examples"] == ["Model!E1"]


def test_index_reports_known_selector_bounds_and_preserves_guards(tmp_path):
    path = tmp_path / "selector.xlsx"
    wb = Workbook()
    ws = wb.active
    ws.title = "Model"
    for value in (1, 10, 20):
        ws.append([value])
    ws["B1"] = "=INDEX(A2:A3,A1)"
    ws["B2"] = "=IF(A1<=2,INDEX(A2:A3,A1),0)"
    ws["B3"] = "=INDEX(A2:A3,A1+1)"
    ws["B4"] = "=IF(2<A1,0,INDEX(A2:A3,A1))"
    ws["B5"] = "=IF(A1<=3,INDEX(A2:A3,A1),0)"
    ws["B6"] = "=IF(A1+1<=3,INDEX(A2:A3,A1),0)"
    ws["B7"] = "=IF(A1<1,INDEX(A2:A3,0),A1)"
    ws["B8"] = "=IF(A1<=2,B1,0)"
    ws["B9"] = "=B1+1"
    wb.save(path)
    wb.close()

    for row, expected in ((1, "unsupported"), (2, "supported"), (3, "unverified"),
                          (4, "supported"), (5, "unsupported"), (6, "unverified"),
                          (7, "supported"), (8, "unverified"), (9, "unsupported")):
        report = capability_report(path, targets=[f"Model!B{row}"], selector="Model!A1", bounds=(1, 3))
        for backend in ("python_selector", "rust_selector"):
            assert report["backends"][backend]["selected_targets"][expected] == 1, (row, backend)
            assert (backend in report["recommendation"]["candidates"]) == (expected == "supported")


def test_circular_selector_dependencies_reach_only_dependent_targets(tmp_path):
    path = tmp_path / "cycles.xlsx"
    wb = Workbook()
    ws = wb.active
    ws.title = "Model"
    ws["A1"] = 1
    ws["B1"] = "=B1+A1"
    ws["C1"] = "=D1+A1"
    ws["D1"] = "=C1+1"
    ws["E1"] = "=IF(A1>0,C1,0)"
    ws["F1"] = "=A1+1"
    ws["F2"] = "=F1+A1"
    wb.calculation.iterate = True
    wb.save(path)
    wb.close()

    options = {"selector": "Model!A1", "bounds": (1, 3)}
    cycle = capability_report(path, targets=["Model!B1", "Model!E1"], **options)
    acyclic = capability_report(path, targets=["Model!F2"], **options)
    unscoped = capability_report(path)
    for backend in ("python_selector", "rust_selector"):
        assert cycle["backends"][backend]["selected_targets"]["unsupported"] == 2
        assert backend not in cycle["recommendation"]["candidates"]
        assert backend in acyclic["recommendation"]["candidates"]
        gap = next(row for row in unscoped["gaps"] if (row["backend"], row["code"]) == (backend, "circular_reference"))
        assert set(gap["examples"]) == {"Model!B1", "Model!C1", "Model!D1"}
    assert cycle["backends"]["python_modular"]["selected_targets"]["unverified"] == 2
    gap = next(row for row in cycle["gaps"] if (row["backend"], row["code"]) == ("python_modular", "circular_reference"))
    assert "iterative calculation" in gap["reason"]


def test_selector_reports_fixed_zero_divisors_and_keeps_guards(tmp_path):
    path = tmp_path / "divisors.xlsx"
    wb = Workbook()
    ws = wb.active
    ws.title = "Model"
    ws["A1"], ws["B1"], ws["B2"] = 0, 0, 2
    ws["D1"] = "=A1/$B$1"
    ws["D2"] = "=MOD(A1,$B$1)"
    ws["D3"] = "=MOD(A1,-0)"
    ws["D4"] = "=IF(A1<1,A1/B1,A1/B2)"
    ws["D5"] = "=IF(A1<1,D1,A1)"
    ws["D6"] = "=MOD(1,A1)"
    ws["D7"] = "=IF(A1-1,MOD(A1,B1),0)"
    ws["D8"] = "=A1/(A1+1)"
    ws["D9"] = "=A1/0"
    wb.save(path)
    wb.close()

    for row, status in ((1, "unsupported"), (2, "unsupported"), (3, "unsupported"), (4, "supported"),
                        (5, "unverified"), (6, "supported"), (7, "unverified"), (8, "unverified"),
                        (9, "unsupported")):
        report = capability_report(path, targets=[f"Model!D{row}"], selector="Model!A1", bounds=(1, 2))
        for backend in ("python_selector", "rust_selector"):
            assert report["backends"][backend]["selected_targets"][status] == 1, (row, backend)
            assert (backend in report["recommendation"]["candidates"]) == (status == "supported")
        assert report["backends"]["python_modular"]["selected_targets"]["supported"] == 1
        assert report["backends"]["rust_generic"]["selected_targets"]["supported"] == 1
    zero = {(row["backend"], row["operation"]): set(row["examples"]) for row in report["gaps"]
            if row["code"] == "zero_divisor"}
    assert zero == {(backend, op): examples for backend in ("python_selector", "rust_selector")
                   for op, examples in (("/", {"Model!D1", "Model!D9"}), ("MOD", {"Model!D2", "Model!D3"}))}


def test_deleted_reference_is_unverified_even_in_an_unselected_branch(tmp_path):
    path = tmp_path / "deleted-reference.xlsx"
    wb = Workbook()
    ws = wb.active
    ws.title = "Model"
    ws["A1"] = 1
    ws["D1"] = "=IF(A1>0,12,#REF!)"
    ws["D2"] = '=IF(A1>0,12,"#REF!")'
    ws["D3"] = "=IF(A1>0,12,#DIV/0!)"
    wb.save(path)
    wb.close()

    report = capability_report(path, targets=["Model!D1", "Model!D3"])
    assert report["coverage"]["expressions"] == 18
    assert {row["operation"]: row["count"] for row in report["operations"] if row["kind"] == "literal"}["error"] == 2
    gap = next(row for row in report["gaps"] if (row["backend"], row["code"]) == ("all", "unresolved_reference"))
    assert gap["status"] == "unverified" and gap["examples"] == ["Model!D1"]
    for backend in ("python_modular", "rust_generic"):
        assert report["backends"][backend]["selected_targets"] == {"supported": 1, "unverified": 1, "unsupported": 0}


def test_selector_power_checks_finite_domain_and_preserves_guards(tmp_path):
    path = tmp_path / "power.xlsx"
    wb = Workbook()
    ws = wb.active
    ws.title = "Model"
    ws["A1"] = 1
    formulas = {
        "B1": ("=(A1-2)^0.5", "unsupported"),
        "B2": ("=IF(A1>=2,(A1-2)^0.5,0)", "supported"),
        "B3": ("=(A1-2)^2", "supported"),
        "B4": ("=A1^0.5", "supported"),
        "B5": ("=(A1*2)^0.5", "unverified"),
        "B6": ("=(A1-1)^-1", "unsupported"),
        "B7": ("=A1^(A1/2)", "unverified"),
        "B8": ("=IF(A1>=2,B1,0)", "unverified"),
        "B9": ("=B1+1", "unsupported"),
        "B10": ("=(A1-2)^A1", "supported"),
        "B11": ("=(A1+1E200)^2", "unsupported"),
    }
    for address, (formula, _) in formulas.items():
        ws[address] = formula
    wb.save(path)
    wb.close()

    for address, (_, status) in formulas.items():
        report = capability_report(path, targets=[f"Model!{address}"], selector="Model!A1", bounds=(1, 2))
        for backend in ("python_selector", "rust_selector"):
            assert report["backends"][backend]["selected_targets"][status] == 1, (address, backend)
            assert (backend in report["recommendation"]["candidates"]) == (status == "supported")
        assert report["backends"]["python_modular"]["selected_targets"]["supported"] == 1
        assert report["backends"]["rust_generic"]["selected_targets"]["supported"] == 1
    gaps = {(row["backend"], row["code"]): row for row in report["gaps"] if row["operation"] == "^"}
    for backend in ("python_selector", "rust_selector"):
        assert set(gaps[backend, "power_domain"]["examples"]) == {"Model!B1", "Model!B6", "Model!B11"}
        assert set(gaps[backend, "power_domain_unverified"]["examples"]) == {"Model!B5", "Model!B7"}


def test_a1_range_operators_are_counted_without_extra_ast_nodes(tmp_path):
    path = tmp_path / "ranges.xlsx"
    wb = Workbook()
    ws = wb.active
    ws.title = "Model"
    ws["B1"], ws["B2"] = "Rate: Basis", 2
    ws.add_table(Table(displayName="Rates", ref="B1:B2"))
    for index, formula in enumerate(("SUM(A1:A2)", "SUM(A1)", "ROWS(1:2)", "ROWS(A:B)",
                                     "SUM(A1:OFFSET(A1,1,0))", "SUM(Rates[Rate: Basis])",
                                     'LEN(":")', "SUM(A1:A1)"), 1):
        ws.cell(index, 4, "=" + formula)
    wb.save(path)
    wb.close()

    report = capability_report(path)
    assert report["coverage"]["expressions"] == 21
    operation = next(row for row in report["operations"] if (row["kind"], row["operation"]) == ("operator", ":"))
    assert operation["count"] == 5
    assert set(operation["examples"]) == {"Model!D1", "Model!D3", "Model!D4", "Model!D5", "Model!D8"}


def test_cli_validates_strict_bound_text_before_conversion(book):
    runner = CliRunner()
    command = ["capabilities", str(book), "--target", "Model!D8", "--selector", "Model!B1"]
    for lower, upper in (("1.0", "2"), ("1", "2.0"), ("True", "2")):
        result = runner.invoke(app, [*command, "--selector-min", lower, "--selector-max", upper])
        assert result.exit_code == 2, (lower, upper, result.output)
    result = runner.invoke(app, [*command, "--selector-min", "1", "--selector-max", "2"])
    assert result.exit_code == 0, result.output
    assert json.loads(result.stdout) == capability_report(book, targets=["Model!D8"], selector="Model!B1", bounds=(1, 2))


def test_invalid_inputs_and_cli_parity(book, tmp_path):
    runner = CliRunner()
    report = runner.invoke(app, ["capabilities", str(book), "--target", "Model!D1"])
    assert report.exit_code == 0, report.output
    assert json.loads(report.stdout) == capability_report(book, targets=["Model!D1"])
    with pytest.raises(ValueError, match="qualified"):
        capability_report(book, targets=["D1"])
    for value in (True, 1.0, "1"):
        with pytest.raises(ValueError, match="integer bounds"):
            capability_report(book, selector="Model!B1", bounds=(value, 2))
    for value in ("True", "1.0"):
        result = runner.invoke(app, ["capabilities", str(book), "--selector", "Model!B1",
                                     "--selector-min", value, "--selector-max", "2"])
        assert result.exit_code == 2
    assert runner.invoke(app, ["capabilities", str(book), "--selector", "Model!B1"]).exit_code == 2
    bad = tmp_path / "bad.xlsx"
    bad.write_text("not a workbook", encoding="utf-8")
    with pytest.raises(ValueError, match="workbook"):
        capability_report(bad)
    assert runner.invoke(app, ["capabilities", str(bad)]).exit_code == 2


def test_orphan_shared_formula_does_not_hide_other_gaps(book, tmp_path):
    from excel_to_act.ingest.shared_formulas import SharedFormulaError, load_formula_workbook

    broken = tmp_path / "shared.xlsx"
    with ZipFile(book) as source, ZipFile(broken, "w") as target:
        for part in source.namelist():
            content = source.read(part)
            if part == "xl/worksheets/sheet1.xml":
                content = content.replace(b"<f>SUM(B1) B2</f>", b'<f t="shared" si="55"/>')
                content = content.replace(b"<f>SUM(B2:B3)</f>", b'<f t="shared" si="4" ref="D11:D12">SUM(B2:B3)</f>')
                content = content.replace(b"<f>SUM(B2:C3)</f>", b'<f t="shared" si="4"/>')
            target.writestr(part, content)
    with pytest.raises(SharedFormulaError, match="D7"):
        load_formula_workbook(broken)
    report = capability_report(broken)
    assert report["coverage"]["parsed_formula_cells"] == 10
    assert next(row for row in report["gaps"] if row["code"] == "parse_error")["examples"] == ["Model!D7"]
    assert any(row["operation"] == "MYSTERY" and row["backend"] == "python_modular" for row in report["gaps"])


@pytest.fixture
def project(book, tmp_path):
    source = {"source_id": "model", "run_id": "run", "workbook_sha256": workflow.hash_file(book),
              "step1_source_copy_path": str(book)}
    root, _ = workflow.create_workflow(tmp_path / "demo" / "workflow", source)
    return root


def test_project_mcp_same_report_and_expected_manifest(book, project):
    pytest.importorskip("mcp")
    from mcp import ClientSession, StdioServerParameters
    from mcp.client.stdio import stdio_client
    from mcp.server.fastmcp.exceptions import ToolError
    from excel_to_act.interfaces.mcp_server import make_mcp

    before = (project / "workflow.json").read_bytes()

    async def exercise():
        params = StdioServerParameters(command=sys.executable,
            args=["-m", "excel_to_act.interfaces.cli", "mcp", "--projects", str(project.parent.parent),
                  "--project", "demo"], env={"PYTHONPATH": str(Path(__file__).resolve().parents[1] / "src")})
        async with stdio_client(params) as pair, ClientSession(*pair) as session:
            await session.initialize()
            tool = next(item for item in (await session.list_tools()).tools if item.name == "read_formula_capabilities")
            assert tool.annotations.readOnlyHint
            assert not {"project", "workbook", "path"} & tool.inputSchema["properties"].keys()
            reply = await session.call_tool(tool.name, {"targets": ["Model!D1"]})
            assert not reply.isError, reply.content
            assert reply.structuredContent == capability_report(book, targets=["Model!D1"])
            assert (await session.call_tool(tool.name, {"targets": ["D1"]})).isError
            assert (await session.call_tool(tool.name, {"manifest": "stale"})).isError
            options = {"targets": ["Model!D8"], "selector": "Model!B1"}
            valid = await session.call_tool(tool.name, {**options, "bounds": [1, 2]})
            assert not valid.isError
            assert valid.structuredContent == capability_report(book, **options, bounds=(1, 2))
            invalid = [await session.call_tool(tool.name, {**options, "bounds": [value, 2]}) for value in (True, 1.0, "1")]
            assert [reply.isError for reply in invalid] == [True, True, True]
        server = make_mcp(project.parent.parent, "demo", expected_manifest="stale")
        with pytest.raises(ToolError, match="版本"):
            await server.call_tool("read_formula_capabilities", {})

    asyncio.run(exercise())
    assert (project / "workflow.json").read_bytes() == before


@contextmanager
def studio_server(project):
    with make_server(project.parent.parent, "demo") as server:
        thread = Thread(target=server.serve_forever, daemon=True)
        thread.start()
        try:
            yield server
        finally:
            server.shutdown()
            thread.join()


def test_studio_capabilities_loading_report_and_stale_binding(book, project):
    pw = pytest.importorskip("playwright.sync_api")
    digest = workflow.hash_file(project / "workflow.json")
    with studio_server(project) as server, pw.sync_playwright() as playwright:
        chrome = Path("C:/Program Files/Google/Chrome/Application/chrome.exe")
        browser_path = chrome if sys.platform == "win32" and chrome.exists() else Path(playwright.chromium.executable_path)
        if not browser_path.is_file():
            pytest.skip("Chrome or Chromium required")
        browser = playwright.chromium.launch(executable_path=browser_path)
        page = browser.new_page(http_credentials={"username": "studio", "password": server.password})
        page.set_default_timeout(6000)
        url = f"http://127.0.0.1:{server.server_port}/?project=demo"
        page.goto(url)
        route = "**/api/formula-capabilities?*"
        pending = []
        page.route(route, lambda request: pending.append(request))
        button = page.locator("#formula-capabilities")
        button.click()
        panel = page.locator("#dialog")
        pw.expect(panel.get_by_role("status")).to_contain_text("正在")
        assert len(pending) == 1 and f"manifest={digest}" in pending[0].request.url
        with page.expect_response(lambda response: "/api/formula-capabilities?" in response.url) as response:
            pending.pop().continue_()
        assert response.value.json() == capability_report(book)
        pw.expect(panel).to_contain_text("MYSTERY")
        pw.expect(panel).to_contain_text("Model!D1")
        assert workflow.hash_file(project / "workflow.json") == digest
        panel.get_by_role("button", name="关闭").click()
        page.unroute(route)
        with (project / "workflow.json").open("a", encoding="utf-8") as manifest:
            manifest.write("\n")
        button.click()
        pw.expect(panel.get_by_role("alert")).to_contain_text("刷新")
        browser.close()


def test_reference_sum_and_lazy_forms_match_the_finite_emitters(tmp_path):
    from excel_to_act.schemas.step3_ontology import Formula
    from excel_to_act.steps.step3.operators import formula_program, lower_program
    from excel_to_act.steps.step4.gpu_program import _cpu_expression
    from excel_to_act.steps.step4.rust_project import _expression

    path = tmp_path / "forms.xlsx"
    wb = Workbook()
    ws = wb.active
    ws.append([2, 3, "=_xlfn.SUM(A1:A2)"])
    ws.append([4, 5, "=SUM(A1:B2)"])
    ws["C3"] = "=_xlfn.IF(TRUE,SUM(A1:A2),#DIV/0!)"
    wb.save(path)

    def program(address):
        formula = ws[address].value
        rule = Formula(family_id="forms", origin=f"Sheet!{address}", fill=f"Sheet!{address}",
                       expression=formula, program=formula_program(formula, f"Sheet!{address}", projection=False))
        return lower_program(rule.program, ws[address].row)

    supported = capability_report(path, targets=["Sheet!C1", "Sheet!C3"])["backends"]
    assert supported["rust_generic"]["selected_targets"]["supported"] == 2
    assert supported["cuda_hybrid_cpu"]["selected_targets"]["supported"] == 1
    assert _expression(program("C1"), str, str) == "sum(&[sheet!A1, sheet!A2])"
    assert _cpu_expression(program("C1"), str)({"sheet!A1": 2, "sheet!A2": 4}) == 6
    assert _expression(program("C3"), str, str).startswith("match truth(")

    matrix = capability_report(path, targets=["Sheet!C2"])["backends"]
    assert matrix["rust_generic"]["selected_targets"]["supported"] == 1
    assert _expression(program("C2"), str, str) == "sum(&[sheet!A1, sheet!B1, sheet!A2, sheet!B2])"
    assert matrix["cuda_hybrid_cpu"]["selected_targets"]["unsupported"] == 1
    with pytest.raises(ValueError, match="one-dimensional SUM range"):
        _cpu_expression(program("C2"), str)
    wb.close()


def test_rust_range_capabilities_keep_formal_array_and_cuda_boundaries(tmp_path):
    path = tmp_path / "ranges.xlsx"
    wb = Workbook()
    ws = wb.active
    ws.append([2, 3, "=SUM(A1:A2*B1:B2)", "=SUM(A1:OFFSET(A1,1,0))"])
    ws.append([4, 5, "=MAX(A1:B2)", "=COUNTIF(A:A,2)"])
    ws["C3"] = "=INDEX({2,4},MOD(A1,2)+1)"
    ws["D3"] = ArrayFormula("D3:D4", "=A1:A2*2")
    ws["C4"] = '=COUNTIF(A1:A2,">Banana")'
    ws["C5"] = '=COUNTIF(A1:A2,">1")'
    wb.save(path)
    wb.close()

    targets = ["Sheet!C1", "Sheet!C2", "Sheet!C3", "Sheet!C4", "Sheet!C5", "Sheet!D1", "Sheet!D2", "Sheet!D4"]
    result = capability_report(path, targets=targets)
    rust = result["backends"]["rust_generic"]
    assert rust["selected_targets"] == {"supported": 6, "unverified": 1, "unsupported": 1}
    assert result["backends"]["cuda_hybrid_cpu"]["selected_targets"]["unsupported"] == len(targets)
    gaps = [row for row in result["gaps"] if row["backend"] == "rust_generic"]
    assert any(item["operation"] == "array_formula" and "Formal Rust trials" in item["reason"] for item in gaps)
    assert any(item["operation"] == "OFFSET" and item["status"] == "unverified" for item in gaps)
    assert not any(item["operation"] == "COUNTIF" and "Sheet!C4" in item["examples"] for item in gaps)


@pytest.mark.parametrize(("member", "status"), [
    ("世界", "supported"),
    ('=INDEX({"banana","pear"},1)', "supported"),
    ("banana", "supported"),
])
def test_rust_countif_screens_the_sparse_text_range(tmp_path, member, status):
    path = tmp_path / "countif.xlsx"
    wb = Workbook()
    ws = wb.active
    ws["C1"], ws["C1048576"] = "Hello", member
    ws["D1"] = '=COUNTIF(C:C,"hello")'
    ws["D2"] = '=COUNTIF(C:C,">1")'
    ws["D3"] = '=COUNTIF(C:C,"")'
    wb.save(path)
    wb.close()
    for target, expected in (("D1", status), ("D2", "supported"), ("D3", "supported")):
        result = capability_report(path, targets=[f"Sheet!{target}"])
        assert result["backends"]["rust_generic"]["selected_targets"][expected] == 1


def test_rust_capabilities_report_the_text_version_and_lookup_boundaries(tmp_path):
    from test_excel_text_semantics import with_compatibility_version

    path = tmp_path / 'lookup.xlsx'
    versioned = tmp_path / 'unknown-version.xlsx'
    book = Workbook()
    sheet = book.active
    for row, formula in enumerate((
        '=VLOOKUP("s",{"ſ",1;"s",2},2,FALSE)', '=VLOOKUP("s",{"s",1},2)',
        '=LEN("😀")', '=SEARCH("x","😀x")', '=LENB("😀")', '=EXACT("ﬁ","fi")', '=UPPER("α")',
    ), 1):
        sheet.cell(row, 1, formula)
    book.save(path)
    book.close()
    with_compatibility_version(path, versioned, 3)
    targets = [f'Sheet!A{row}' for row in range(1, 8)]
    normal = capability_report(path, targets=targets)
    unknown = capability_report(versioned, targets=targets)
    assert normal['backends']['rust_generic']['selected_targets'] == {
        'supported': 5, 'unverified': 0, 'unsupported': 2}
    assert unknown['backends']['rust_generic']['selected_targets'] == {
        'supported': 3, 'unverified': 2, 'unsupported': 2}
    gaps = [gap for gap in unknown['gaps'] if gap['backend'] == 'rust_generic']
    assert {gap['operation'] for gap in gaps if gap['code'] == 'unknown_text_version'} == {'LEN', 'SEARCH'}
    assert any(gap['operation'] == 'VLOOKUP' and 'exact mode' in gap['reason'] for gap in gaps)
    assert any(gap['operation'] == 'UPPER' and 'U+03B1' in gap['reason'] for gap in gaps)


def test_rust_recommendation_reports_the_formal_single_cell_cse_boundary(tmp_path):
    path = tmp_path / "single-cell-cse.xlsx"
    wb = Workbook()
    ws = wb.active
    ws.append([2, 7])
    ws.append([3, 11])
    ws["D1"] = ArrayFormula("D1", "=A1:B2")
    ws["D2"] = ArrayFormula("D2", "=SUM(A1:A2*B1:B2)")
    ws["D3"] = "=SUM(A1:A2)"
    wb.save(path)
    wb.close()
    for target in ("D1", "D2"):
        report = capability_report(path, targets=[f"Sheet!{target}"])
        assert "rust_generic" not in report["recommendation"]["candidates"]
        assert report["backends"]["rust_generic"]["selected_targets"]["unsupported"] == 1
    gaps = [row for row in report["gaps"] if row["backend"] == "rust_generic"]
    assert not any(row["operation"] == "reference" and "Sheet!D1" in row["examples"] for row in gaps)
    assert any(row["operation"] == "array_formula" and row["examples"] == ["Sheet!D1", "Sheet!D2"]
               and "logical array axes" in row["reason"] and "Standalone replay" in row["reason"]
               for row in gaps)
    scalar = capability_report(path, targets=["Sheet!D3"])
    assert "rust_generic" in scalar["recommendation"]["candidates"]


def test_selector_zero_to_zero_reports_reachable_error_and_keeps_percent_formal(tmp_path):
    path = tmp_path / "operator-status.xlsx"
    book = Workbook()
    sheet = book.active
    sheet["A1"] = 1
    sheet["B1"] = "=(A1-2)^0"
    sheet["B2"] = "=IF(A1=2,7,(A1-2)^0)"
    sheet["B3"] = "=A1%"
    book.save(path)
    book.close()

    for address, status in {"B1": "unsupported", "B2": "supported", "B3": "unsupported"}.items():
        report = capability_report(path, targets=[f"Sheet!{address}"], selector="Sheet!A1", bounds=(1, 2))
        for backend in ("python_selector", "rust_selector"):
            assert report["backends"][backend]["selected_targets"][status] == 1
        if address == "B3":
            for backend in ("python_modular", "rust_generic"):
                assert report["backends"][backend]["selected_targets"]["supported"] == 1


def test_power_decision_report_preserves_pure_amounts(tmp_path):
    path = tmp_path / "power-decisions.xlsx"
    book = Workbook()
    sheet = book.active
    sheet["C12"], sheet["J15"] = 3, 0.4
    sheet["J16"] = "=(C12/10)^0.5^2"
    sheet["K16"], sheet["K17"] = 33, 44
    sheet["L16"] = '=SUMIF(J16,">=0.3",K16)'
    sheet["L17"] = '=SUMIF(J15,">=0.3",J16)'
    sheet["L18"] = '=SUMIFS(K16:K17,J15:J16,">=0.3")'
    sheet["L19"] = "=IF(OFFSET(J15,1,0)>=0.3,7,0)"
    sheet["L20"] = "=IF(OFFSET(J15,0,0)>=0.3,7,0)"
    book.save(path)
    book.close()

    for row in (16, 18, 19):
        target = f"Sheet!L{row}"
        report = capability_report(path, targets=[target])
        assert report["backends"]["python_modular"]["selected_targets"]["unsupported"] == 1
        assert any(target in gap["examples"] and "unparenthesized power chain" in gap["reason"]
                   for gap in report["gaps"] if gap["backend"] == "python_modular")
    for row, status in ((17, "supported"), (20, "unverified")):
        target = f"Sheet!L{row}"
        report = capability_report(path, targets=[target])
        assert report["backends"]["python_modular"]["selected_targets"][status] == 1
