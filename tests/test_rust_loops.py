"""Compile generated crates and compare every target without the source workbook."""

import json
from pathlib import Path
import shutil
import subprocess
import sys
import tomllib

from openpyxl import Workbook
from openpyxl.utils.datetime import MAC_EPOCH, WINDOWS_EPOCH
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.formula import ArrayFormula
import pytest

from excel_parity_support import build_plan, read_source, run_standalone, source_programs, standalone_plan
from excel_to_act.report.capabilities import capability_report
from excel_to_act.steps.step3.operators import formula_program
from excel_to_act.steps.step4 import rust_project
from test_excel_text_semantics import observed, with_compatibility_version
from test_step4_modular_compiler import _markov_recurrence_fixture

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
try:
    from tools.research.samples24.project_replay import rust_probe
finally:
    sys.path.pop(0)


def generate(directory, book, targets, **options):
    path = directory / "source.xlsx"
    book.save(path)
    book.close()
    _, trace = read_source(path, targets, complete_arrays=True)
    path.unlink()
    rust_probe(trace, source_programs(trace), targets, directory / "rust", **options)
    return (directory / "rust/src/main.rs").read_text(encoding="utf-8").split("fn run_0()", 1)[1].split("const TARGETS")[0]


def execute(directory, expected, *cargo_flags):
    if not shutil.which("cargo"):
        pytest.skip("Requires Cargo to build the generated standalone model")
    output = subprocess.check_output(["cargo", "run", "--locked", "--quiet", *cargo_flags, "--", "requests/0.json"],
                                     cwd=directory / "rust")
    actual = json.loads(output)["targets"]
    assert actual == expected
    assert all(type(actual[k]) is bool for k, v in expected.items() if type(v) is bool)


@pytest.mark.parametrize(('epoch', 'days', 'modern', 'early'), [
    (WINDOWS_EPOCH, [28, 29, 1], 45306, 1463),
    (MAC_EPOCH, [29, 1, 2], 43844, 1),
])
def test_numeric_date_functions_in_standalone_rust(tmp_path, epoch, days, modern, early):
    book = Workbook()
    book.epoch = epoch
    source = book.active
    source.title = 'Inputs'
    model = book.create_sheet('Model')
    overflow = 2958466 if epoch == WINDOWS_EPOCH else 2957004
    num_error = {'excel_error': '#NUM!'}
    for case, serial in enumerate((59, 61), 1):
        source['A1'] = serial
        formulas = [
            ('=DAY(Inputs!A1)', days[serial - 59]),
            ('=YEAR(Inputs!A1)', 1900 if epoch == WINDOWS_EPOCH else 1904),
            ('=DAY(60)', days[1]),
            ('=DAY(61-0.49/86400)', days[2]),
            ('=DAY(61-0.51/86400)', days[1]),
            ('=DATE(2023,13,15)', modern),
            ('=DATE(1904,1,2)', early),
            ('=DATE(1900,3,0)', 60 if epoch == WINDOWS_EPOCH else num_error),
            ('=DATE(2024,0,32)-DATE(2024,1,1)', 0),
            ('=DATE(2024,1,36525)-DATE(2024,1,32767)', 0),
            ('=YEAR(-0.5)', num_error),
            (f'=DAY({overflow}-0.25/86400)', num_error),
            ('=DATE(2024,32767,1)', num_error),
            ('=DATE(2024,#N/A,1)', {'excel_error': '#N/A'}),
            ('=DAY("invalid")', {'excel_error': '#VALUE!'}),
        ]
        expected = {f'Model!A{row}': value for row, (_, value) in enumerate(formulas, 1)}
        for row, (formula, _) in enumerate(formulas, 1):
            model.cell(row, 1, formula)
        directory = tmp_path / str(case)
        directory.mkdir()
        generate(directory, book, list(expected))
        execute(directory, expected)


def test_text_logical_conditions_in_standalone_rust(tmp_path):
    book = Workbook()
    sheet = book.active
    for row, value in enumerate(('tRuE', 'FaLsE', '="Tr"&"Ue"', 'invalid', '1', ' TRUE '), 1):
        sheet.cell(row, 1, value)
    value_error = {'excel_error': '#VALUE!'}
    formulas = [
        ('=COUNT(IF("TRUE",1,"no"))', 1),
        ('=COUNT(IF("FALSE",1,"7"))', 1),
        ('=DAY(IF("TRUE",60,61))', 29),
        ('=DAY(IF("fAlSe",60,61))', 1),
        ('=COUNT(IF(A1,1,"no"))', 1),
        ('=DAY(IF(A2,60,61))', 1),
        ('=DAY(IF(A3,60,61))', 29),
        ('=COUNT(IF(A4,1,"no"))', 0),
        ('=DAY(IF(A4,60,61))', value_error),
        ('=DAY(IF(A5,60,61))', value_error),
        ('=DAY(IF(A6,60,61))', value_error),
        ('=DAY(IF(#N/A,60,61))', {'excel_error': '#N/A'}),
        ('=IF(FALSE,1,2)', 2),
        ('=IF(2,1,2)', 1),
        ('=IF(A7,1,2)', 2),
    ]
    expected = {f'Sheet!B{row}': value for row, (_, value) in enumerate(formulas, 1)}
    for row, (formula, _) in enumerate(formulas, 1):
        sheet.cell(row, 2, formula)
    generate(tmp_path, book, list(expected))
    execute(tmp_path, expected)


def test_exact_match_preserves_positions_and_value_types(tmp_path):
    book = Workbook()
    model = book.active
    model.title = 'Model'
    inputs = book.create_sheet('Inputs')
    for row, value in enumerate((None, '#DIV/0!', 'Alpha', 'alpha', '12', 12, True, 0), 1):
        inputs.cell(row, 1, value)
    formulas = [
        ('=MATCH("ALPHA",Inputs!A1:A8,0)', 3),
        ('=MATCH("12",Inputs!A1:A8,0)', 5),
        ('=MATCH(12,Inputs!A1:A8,0)', 6),
        ('=MATCH(TRUE,Inputs!A1:A8,0)', 7),
        ('=MATCH(Inputs!A1,Inputs!A1:A8,0)', 8),
        ('=MATCH("missing",Inputs!A1:A8,0)', {'excel_error': '#N/A'}),
        ('=MATCH(#DIV/0!,Inputs!A1:A8,0)', {'excel_error': '#DIV/0!'}),
        ('=MATCH(12,Inputs!A6:A6,0)', 1),
    ]
    expected = {f'Model!A{row}': value for row, (_, value) in enumerate(formulas, 1)}
    for row, (formula, _) in enumerate(formulas, 1):
        model.cell(row, 1, formula)
    generate(tmp_path, book, list(expected))
    execute(tmp_path, expected)


@pytest.mark.parametrize('version', [1, 2])
def test_excel_text_in_standalone_rust(tmp_path, version):
    book = Workbook()
    sheet = book.active
    sheet['A1'], sheet['A2'], sheet['A3'], sheet['A4'] = 'ſ', 's', 'S', '＊'
    sheet['B1'], sheet['B2'], sheet['B3'], sheet['B4'] = 'first', '#N/A', 'later', '=1/0'
    sheet['B2'].data_type = 's'
    na = {'excel_error': '#N/A'}
    invalid = {'excel_error': '#VALUE!'}
    formulas = [
        ('="㎏"="kg"', True),
        ('="á̧"="á̧"', True),
        ('="é"<"è"', True),
        ('="a-a"<"aa"', False),
        ('=A5="\u00ad"', True),
        ('=A5=FALSE', True),
        ('=A5=0', True),
        ('=TRUE=1', False),
        ('=EXACT("ﬁle","file")', False),
        ('=EXACT("#N/A",#N/A)', na),
        ('=EXACT(0.00001,"0.00001")', True),
        ('=MATCH("s",A1:A4,0)', 2),
        ('=MATCH("~*",A1:A4,0)', na),
        ('=VLOOKUP("S",A1:B4,"200 %",)', '#N/A'),
        ('=VLOOKUP("＊",A1:B4,2,"false")', {'excel_error': '#DIV/0!'}),
        ('=VLOOKUP("s",A1:B4,2,"")', invalid),
        ('=VLOOKUP("s",A1:B4,2,A5)', '#N/A'),
        ('=VLOOKUP("kg",{"㎏",1;"kg",2},2,FALSE)', 2),
        ('=VLOOKUP("x",{"x",1},2.9,FALSE)', 1),
        ('=VLOOKUP("missing",A1:B4,3,FALSE)', na),
        ('=COUNTIF(A1:A4,"S")', 2),
        ('=COUNTIF(A1:A4,"~*")', 0),
        ('=COUNTIF(A1:A4,">s")', 2),
        ('=COUNTIF(B1:B4,"#N/A")', 0),
        ('=SEARCH("x","😀X")', 3 if version == 1 else 2),
        ('=SEARCH("?x","😀X")', 2 if version == 1 else invalid),
        ('=SEARCH("?x","😀Xax")', 2 if version == 1 else 3),
        ('=SEARCH("??x","😀X")', 1),
        ('=SEARCH("á̧","á̧")', 1),
        ('=SEARCH("x","ax","$2")', 2),
        ('=SEARCH("x","ax",)', invalid),
        ('=SEARCHB("x","😀X")', 3),
        ('=LEN("😀❤️")', 4 if version == 1 else 3),
        ('=LENB("😀")', 2),
        ('=UPPER("éßŁſµｚⅰ𐐨")', 'ÉßŁſµＺⅰ𐐨'),
        ('=LOWER("İẞÉＡⅩ𐐀")', 'iẞéａⅩ𐐀'),
    ]
    expected = {f'Sheet!C{row}': value for row, (_, value) in enumerate(formulas, 1)}
    for row, (formula, _) in enumerate(formulas, 1):
        sheet.cell(row, 3, formula)
    path = tmp_path / 'source.xlsx'
    book.save(path)
    book.close()
    if version == 2:
        versioned = tmp_path / 'versioned.xlsx'
        with_compatibility_version(path, versioned, version)
        path.unlink()
        path = versioned
    actual, trace = read_source(path, list(expected), complete_arrays=True)
    assert {address: observed(value) for address, value in actual.items()} == expected
    path.unlink()
    rust_probe(trace, source_programs(trace), list(expected), tmp_path / 'rust')
    execute(tmp_path, expected)


@pytest.mark.parametrize(('needle', 'first', 'expected'), [
    ('al*', 'alpha', 1),
    ('ＡLPHA', 'alpha', {'excel_error': '#N/A'}),
    ('ALPHA', 'Ａlpha', 2),
])
def test_exact_match_uses_narrow_text_and_returns_first_match(tmp_path, needle, first, expected):
    book = Workbook()
    sheet = book.active
    sheet['A1'], sheet['B1'], sheet['B2'] = needle, first, 'alpha'
    sheet['C1'] = '=MATCH(A1,B1:B2,0)'
    generate(tmp_path, book, ['Sheet!C1'])
    execute(tmp_path, {'Sheet!C1': expected})


def test_array_comparison_keeps_the_same_text_and_value_types(tmp_path):
    book = Workbook()
    sheet = book.active
    sheet['A1'], sheet['A2'], sheet['A3'], sheet['A4'] = 'é', 'É', '#N/A', True
    sheet['B1'], sheet['B2'], sheet['B3'], sheet['B4'] = 'è', 'é', '#N/A', 1
    sheet['A3'].data_type = 's'
    sheet['C1'] = ArrayFormula('C1:C4', '=A1:A4=B1:B4')
    sheet['D1'] = ArrayFormula('D1:D4', '=A1:A4<B1:B4')
    expected = {f'Sheet!{col}{row}': value for col, values in (
        ('C', [False, True, {'excel_error': '#N/A'}, False]),
        ('D', [True, False, {'excel_error': '#N/A'}, False]),
    ) for row, value in enumerate(values, 1)}
    generate(tmp_path, book, list(expected))
    execute(tmp_path, expected)


def test_exact_vlookup_does_not_read_unselected_results(tmp_path):
    book = Workbook()
    sheet = book.active
    sheet['A1'], sheet['A2'], sheet['B1'], sheet['B2'] = 's', 'ſ', 4, '=D1+1'
    sheet['D1'] = '=VLOOKUP("S",A1:B2,2,FALSE)'
    expected = {'Sheet!D1': 4, 'Sheet!B2': 5}
    generate(tmp_path, book, list(expected))
    execute(tmp_path, expected)


@pytest.mark.parametrize('missing_result', [False, True])
def test_exact_vlookup_named_table_only_reads_selected_result(tmp_path, missing_result):
    if not shutil.which('cargo'):
        pytest.skip('Requires Cargo to build the generated standalone model')
    book = Workbook()
    sheet = book.active
    sheet['E1'], sheet['F1'], sheet['E2'], sheet['F2'] = 's', 4, 'other', '=100+3'
    book.defined_names.add(DefinedName('Catalog', attr_text='Sheet!$E$1:$F$2'))
    sheet['A1'] = '=IFERROR(VLOOKUP("s",Catalog,2,FALSE),99)'
    sheet['A2'] = '=VLOOKUP("missing",Catalog,2,FALSE)'
    expected = {'Sheet!A1': 4, 'Sheet!A2': {'excel_error': '#N/A'}}
    source = tmp_path / 'named-lookup.xlsx'
    book.save(source)
    book.close()
    actual, trace = read_source(source, list(expected), complete_arrays=True)
    assert {address: observed(value) for address, value in actual.items()} == expected
    assert capability_report(source, targets=list(expected))['backends']['rust_generic']['selected_targets']['supported'] == 2
    assert all(cell['address'] != 'Sheet!F2' for cell in trace['cells'])
    if missing_result:
        trace['cells'] = [cell for cell in trace['cells'] if cell['address'] != 'Sheet!F1']
    raw = {cell['address']: cell['value'] for cell in trace['cells'] if cell['role'] == 'source_value'}
    plan = standalone_plan(trace, raw)
    programs = source_programs(trace)
    rust_probe(trace, programs, list(expected), tmp_path / 'rust', semantic_plan=plan)
    if not missing_result:
        python = run_standalone(source, plan, trace, programs, raw, expected, 'base', tmp_path)
        assert python['targets'] == expected
        execute(tmp_path, expected)
    else:
        source.unlink()
        result = subprocess.run(['cargo', 'run', '--locked', '--quiet', '--', 'requests/0.json'],
                                cwd=tmp_path / 'rust', capture_output=True, text=True, check=False)
        assert result.returncode == 1 and 'tried to read sheet!F1' in result.stderr


@pytest.mark.parametrize('engine', ['python', 'rust'])
def test_exact_vlookup_scalar_table_uses_native_error_types(tmp_path, engine):
    book = Workbook()
    sheet = book.active
    sheet['E1'] = 7
    formulas = [
        ('=VLOOKUP(7,7,1,FALSE)', '#N/A'),
        ('=VLOOKUP("x",-7,1,FALSE)', '#N/A'),
        ('=VLOOKUP("x",+7,1,FALSE)', '#N/A'),
        ('=VLOOKUP("x",50%,1,FALSE)', '#N/A'),
        ('=VLOOKUP("x",-50%,1,FALSE)', '#N/A'),
        ('=VLOOKUP("x",7,99,FALSE)', '#N/A'),
        ('=VLOOKUP("x","7",1,FALSE)', '#N/A'),
        ('=VLOOKUP("x"," $2 ",1,FALSE)', '#N/A'),
        ('=VLOOKUP("x","2,000",1,FALSE)', '#N/A'),
        ('=VLOOKUP("x",TRUE,1,FALSE)', '#N/A'),
        ('=VLOOKUP("x",,1,FALSE)', '#N/A'),
        ('=VLOOKUP("x","y",1,FALSE)', '#VALUE!'),
        ('=VLOOKUP("x","1,00",1,FALSE)', '#VALUE!'),
        ('=VLOOKUP("x","",1,FALSE)', '#VALUE!'),
        ('=VLOOKUP("x","７",1,FALSE)', '#VALUE!'),
        ('=VLOOKUP("x",#DIV/0!,99,FALSE)', '#DIV/0!'),
        ('=VLOOKUP("x",7,#DIV/0!,FALSE)', '#DIV/0!'),
        ('=VLOOKUP("x",7,"x",FALSE)', '#VALUE!'),
        ('=VLOOKUP("x",7,1,"x")', '#VALUE!'),
        ('=VLOOKUP(7,E1,1,FALSE)', 7),
        ('=VLOOKUP(7,{7},1,FALSE)', 7),
        ('=VLOOKUP(-7,{-7,5},2,FALSE)', 5),
    ]
    for row, (formula, _) in enumerate(formulas, 1):
        sheet.cell(row, 1, formula)
    sheet['B1'], sheet['B2'] = '=VLOOKUP("x",1+6,1,FALSE)', '=VLOOKUP("x",+E1,1,FALSE)'
    expected = {f'Sheet!A{row}': {'excel_error': value} if isinstance(value, str) else value
                for row, (_, value) in enumerate(formulas, 1)}
    if engine == 'rust':
        generate(tmp_path, book, list(expected))
        execute(tmp_path, expected)
    else:
        source = tmp_path / 'scalar-table.xlsx'
        book.save(source)
        book.close()
        assert capability_report(source, targets=list(expected))['backends']['rust_generic']['selected_targets']['supported'] == len(expected)
        assert capability_report(source, targets=['Sheet!B1', 'Sheet!B2'])['backends']['rust_generic']['selected_targets']['unsupported'] == 2
        actual, trace = read_source(source, list(expected), complete_arrays=True)
        raw = {cell['address']: cell['value'] for cell in trace['cells'] if cell['role'] == 'source_value'}
        plan = standalone_plan(trace, raw)
        python = run_standalone(source, plan, trace, source_programs(trace), raw, expected, 'base', tmp_path)
        assert ({address: observed(value) for address, value in actual.items()}, python['targets']) == (expected, expected)


def test_countif_keeps_explicit_empty_condition(tmp_path):
    book = Workbook()
    sheet = book.active
    for row, value in enumerate((0, None, '=""', '#N/A', '#N/A', False, '0x', 9), 1):
        sheet.cell(row, 1, value)
    sheet['A5'].data_type = 's'
    cases = [('', 1), ('0', 1), ('B1', 1), ('""', 2), ('"="', 1), ('"#N/A"', 1), ('#N/A', 1)]
    expected = {}
    for row, (criterion, value) in enumerate(cases, 1):
        sheet.cell(row, 3, f'=COUNTIF(A1:A8,{criterion})')
        expected[f'Sheet!C{row}'] = value
    for row, formula, count in ((1, '=COUNTIF(A1:A8)', 1), (2, '=COUNTIF(A1:A8,0,)', 3)):
        address = f'Sheet!D{row}'
        sheet[address.split('!')[1]] = formula
        with pytest.raises(ValueError, match=f'unsupported function or arity: COUNTIF/{count}'):
            formula_program(formula, address, projection=False)
    source = tmp_path / 'criteria.xlsx'
    book.save(source)
    book.close()
    actual, trace = read_source(source, expected, complete_arrays=True)
    assert actual == expected
    rust = capability_report(source, targets=list(expected))['backends']['rust_generic']['selected_targets']
    assert rust['supported'] == len(expected)
    invalid, _ = read_source(source, ['Sheet!D1', 'Sheet!D2'])
    assert all(observed(value) == {'excel_error': '#VALUE!'} for value in invalid.values())
    raw = {cell['address']: cell['value'] for cell in trace['cells'] if cell['role'] == 'source_value'}
    plan, programs = standalone_plan(trace, raw), source_programs(trace)
    rust_probe(trace, programs, list(expected), tmp_path / 'rust', semantic_plan=plan)
    python = run_standalone(source, plan, trace, programs, raw, expected, 'base', tmp_path)
    assert python['targets'] == expected
    execute(tmp_path, expected)


@pytest.mark.parametrize('missing_result', [False, True])
def test_exact_vlookup_direct_table_keeps_only_active_bindings(tmp_path, missing_result):
    book = Workbook()
    sheet = book.active
    for row, key in enumerate(('#DIV/0!', None, 'b', False, 0, '=""'), 1):
        sheet.cell(row, 1, key)
        sheet.cell(row, 2, row * 10 if row == 3 else '=100+3')
    sheet['D1'] = '=IFERROR(VLOOKUP("b",A1:B6,2,FALSE),99)'
    sheet['D2'] = '=IFERROR(_xlfn.IFNA(VLOOKUP("b",A1:B6,99,FALSE),222),111)'
    sheet['D3'] = '=IFERROR(_xlfn.IFNA(VLOOKUP("missing",A1:B6,99,FALSE),222),111)'
    sheet['C8'] = 0
    sheet['D4'] = '=VLOOKUP("b",A1:B6,2,C8)'
    sheet['D5'] = '=VLOOKUP("b",A1:B6,2,C9)'
    sheet['E1'] = '=100+3'
    sheet['F1'] = '=_xlfn.IFNA(VLOOKUP(#N/A,E1,1,FALSE),88)'
    sheet['J4'], sheet['J5'], sheet['J6'] = 'x', 'X', 'missing'
    sheet['K4'], sheet['K5'], sheet['M4'], sheet['M5'] = 40, 50, 100, 200
    sheet['M3'] = False
    sheet['Q4'] = '=VLOOKUP("x",J4:L5,2,$M$3)+M4'
    sheet['Q5'] = '=VLOOKUP("x",J5:L6,2,$M$3)+M5'
    expected = {'Sheet!D1': 30, 'Sheet!D2': 111, 'Sheet!D3': 222, 'Sheet!D4': 30, 'Sheet!D5': 30,
                'Sheet!F1': 88, 'Sheet!Q4': 140, 'Sheet!Q5': 250}
    source = tmp_path / 'direct-lookup.xlsx'
    book.save(source)
    book.close()
    actual, trace = read_source(source, expected, complete_arrays=True)
    assert actual == expected
    assert all(cell['address'] not in {'Sheet!B6', 'Sheet!E1'} for cell in trace['cells'])
    if missing_result:
        trace['cells'] = [cell for cell in trace['cells'] if cell['address'] != 'Sheet!B3']
    raw = {cell['address']: cell['value'] for cell in trace['cells'] if cell['role'] == 'source_value'}
    plan, programs = standalone_plan(trace, raw), source_programs(trace)
    if missing_result:
        with pytest.raises(AssertionError, match='worksheet coordinate is missing or ambiguous: sheet, row 3, column 2'):
            run_standalone(source, plan, trace, programs, raw, expected, 'base', tmp_path)
    else:
        rust_probe(trace, programs, list(expected), tmp_path / 'rust', semantic_plan=plan)
        python = run_standalone(source, plan, trace, programs, raw, expected, 'base', tmp_path)
        assert python['targets'] == expected
        execute(tmp_path, expected)


def test_partial_direct_table_does_not_allow_approximate_vlookup(tmp_path):
    book = Workbook()
    sheet = book.active
    sheet['A1'], sheet['A2'], sheet['A3'] = 1, 2, 3
    sheet['B1'], sheet['B2'], sheet['B3'], sheet['C1'] = 10, 20, 30, True
    sheet['D1'] = '=IFERROR(VLOOKUP(2,A1:B3,2,C1),99)'
    source = tmp_path / 'approximate-lookup.xlsx'
    book.save(source)
    book.close()
    targets = ['Sheet!D1']
    actual, trace = read_source(source, targets, complete_arrays=True)
    assert actual == {'Sheet!D1': 20}
    raw = {cell['address']: cell['value'] for cell in trace['cells'] if cell['role'] == 'source_value'}
    plan, programs = standalone_plan(trace, raw), source_programs(trace)
    with pytest.raises(AssertionError, match='partially bound worksheet lookup table requires exact VLOOKUP mode'):
        run_standalone(source, plan, trace, programs, raw, targets, 'base', tmp_path)


def test_exact_vlookup_checks_numeric_column_bounds_after_matching(tmp_path):
    book = Workbook()
    sheet = book.active
    sheet['A1'], sheet['B1'] = 's', '=1/0'
    formulas = (
        ('=VLOOKUP("missing",A1:B1,3,FALSE)', '#N/A'),
        ('=VLOOKUP("s",A1:B1,3,FALSE)', '#REF!'),
        ('=VLOOKUP("missing",{"s",1},3,FALSE)', '#N/A'),
        ('=VLOOKUP("s",{"s",1},3,FALSE)', '#REF!'),
        ('=VLOOKUP("missing",A1:B1,0,FALSE)', '#N/A'),
        ('=VLOOKUP("s",A1:B1,-1,FALSE)', '#VALUE!'),
        ('=VLOOKUP("missing",{"s",1},0.9,FALSE)', '#N/A'),
        ('=VLOOKUP("s",{"s",1},0.9,FALSE)', '#VALUE!'),
        ('=VLOOKUP("missing",A1:B1,"x",FALSE)', '#VALUE!'),
        ('=VLOOKUP("missing",A1:B1,#DIV/0!,FALSE)', '#DIV/0!'),
        ('=VLOOKUP(#DIV/0!,A1:B1,3,FALSE)', '#DIV/0!'),
    )
    for row, (formula, _) in enumerate(formulas, 1):
        sheet.cell(row, 3, formula)
    expected = {f'Sheet!C{row}': {'excel_error': error} for row, (_, error) in enumerate(formulas, 1)}
    generate(tmp_path, book, list(expected))
    execute(tmp_path, expected)


@pytest.mark.parametrize('engine', ['python', 'rust'])
def test_exact_vlookup_preserves_blank_column_operand_origin(tmp_path, engine):
    book = Workbook()
    sheet = book.active
    sheet['A1'], sheet['A2'], sheet['B1'], sheet['B2'] = 's', 'other', 4, 7
    sheet['H2'] = '=""'
    book.defined_names.add(DefinedName('Catalog', attr_text='Sheet!$A$1:$B$2'))
    expected = {}
    for table in ('$A$1:$B$2', 'Catalog', '{"s",4;"other",7}'):
        for column, hit, miss in (('', '#VALUE!', '#N/A'), ('H1', '#VALUE!', '#N/A'), ('H2', '#REF!', '#N/A'),
                                  ('""', '#VALUE!', '#VALUE!'), ('0', '#VALUE!', '#N/A'),
                                  ('#DIV/0!', '#DIV/0!', '#DIV/0!')):
            for key, error in (('s', hit), ('missing', miss)):
                row = len(expected) + 1
                sheet.cell(row, 4, f'=VLOOKUP("{key}",{table},{column},FALSE)')
                expected[f'Sheet!D{row}'] = {'excel_error': error}
    if engine == 'rust':
        generate(tmp_path, book, list(expected))
        execute(tmp_path, expected)
    else:
        source = tmp_path / 'column-origin.xlsx'
        book.save(source)
        book.close()
        actual, trace = read_source(source, expected, complete_arrays=True)
        raw = {cell['address']: cell['value'] for cell in trace['cells'] if cell['role'] == 'source_value'}
        plan, programs = standalone_plan(trace, raw), source_programs(trace)
        python = run_standalone(source, plan, trace, programs, raw, expected, 'base', tmp_path)
        assert ({address: observed(value) for address, value in actual.items()}, python['targets']) == (expected, expected)


@pytest.mark.parametrize('engine', ['python', 'rust'])
@pytest.mark.parametrize(('flag', 'column_value'), [(True, '=""'), (False, '=""'), (True, 2)])
def test_exact_vlookup_column_follows_the_selected_if_branch(tmp_path, engine, flag, column_value):
    book = Workbook()
    sheet = book.active
    sheet['A1'], sheet['A2'], sheet['B1'], sheet['B2'] = 's', 'other', 4, 7
    sheet['H1'], sheet['H3'], sheet['H4'] = column_value, flag, '=1/0'
    na, invalid, bad_column = '#N/A', '#VALUE!', '#REF!'
    hit = 4 if column_value == 2 else bad_column
    cases = [
        ('IF(H3,H1,"")', (hit, na) if flag else (invalid, invalid)),
        ('IF(H3,"",H1)', (invalid, invalid) if flag else (hit, na)),
        ('IF(TRUE,IF(H3,IF(FALSE,2,H1),""),H4)', (hit, na) if flag else (invalid, invalid)),
        ('IF(H3,H5,2)', (invalid, na) if flag else (4, na)),
        ('IF(H3,H1&"",2)', (4, na) if column_value == 2 or not flag else (invalid, invalid)),
        ('IF(TRUE,IFERROR(H1,2),H4)', (4, na) if column_value == 2 else (invalid, invalid)),
        ('IFERROR(#DIV/0!,H1)', (4, na) if column_value == 2 else (invalid, invalid)),
        ('IF(TRUE,_xlfn.IFNA(#N/A,H1),H4)', (4, na) if column_value == 2 else (invalid, invalid)),
        ('IF(H3,INDEX({"","x"},1,1),2)', (invalid, invalid) if flag else (4, na)),
        ('IF(#DIV/0!,H4,2)', ('#DIV/0!', '#DIV/0!')),
    ]
    expected = {}
    for column, pair in cases:
        for key, value in zip(('s', 'missing'), pair, strict=True):
            row = len(expected) + 1
            sheet.cell(row, 4, f'=VLOOKUP("{key}",$A$1:$B$2,{column},FALSE)')
            expected[f'Sheet!D{row}'] = {'excel_error': value} if isinstance(value, str) else value
    if engine == 'rust':
        generate(tmp_path, book, list(expected))
        execute(tmp_path, expected)
    else:
        path = tmp_path / 'composed-column.xlsx'
        book.save(path)
        book.close()
        actual, trace = read_source(path, expected, complete_arrays=True)
        assert all(cell['address'] != 'Sheet!H4' for cell in trace['cells'])
        raw = {cell['address']: cell['value'] for cell in trace['cells'] if cell['role'] == 'source_value'}
        plan, programs = standalone_plan(trace, raw), source_programs(trace)
        python = run_standalone(path, plan, trace, programs, raw, expected, 'base', tmp_path)
        assert ({address: observed(value) for address, value in actual.items()}, python['targets']) == (expected, expected)


@pytest.mark.parametrize('table', ['A1:B2', 'Catalog'])
@pytest.mark.parametrize(('feedback', 'key'), [('A2', 's'), ('B2', 's'), ('A2', 'missing')])
def test_exact_vlookup_reads_only_the_active_key_prefix_and_return(tmp_path, table, feedback, key):
    book = Workbook()
    sheet = book.active
    sheet['A1'], sheet['A2'], sheet['B1'], sheet['B2'] = 's', 'other', 4, 7
    sheet[feedback] = '=D1+1'
    sheet['D1'] = f'=VLOOKUP("{key}",{table},2,FALSE)'
    book.defined_names.add(DefinedName('Catalog', attr_text='Sheet!$A$1:$B$2'))
    expected = {'Sheet!D1': 4, f'Sheet!{feedback}': 5}
    source = tmp_path / 'lookup-feedback.xlsx'
    book.save(source)
    book.close()
    if key == 'missing':
        with pytest.raises(ValueError, match='active formula cycle'):
            read_source(source, expected, complete_arrays=True)
        return
    actual, trace = read_source(source, expected, complete_arrays=True)
    assert actual == expected
    raw = {cell['address']: cell['value'] for cell in trace['cells'] if cell['role'] == 'source_value'}
    plan, programs = standalone_plan(trace, raw), source_programs(trace)
    rust_probe(trace, programs, list(expected), tmp_path / 'rust', semantic_plan=plan)
    python = run_standalone(source, plan, trace, programs, raw, expected, 'base', tmp_path)
    assert python['targets'] == expected
    execute(tmp_path, expected)


def test_long_exact_match_and_countif_ranges_share_the_rust_load(tmp_path):
    book = Workbook()
    sheet = book.active
    for row in range(1, 71):
        sheet.cell(row, 1, '㎏' if row < 70 else 'kg')
    sheet['B1'] = '=MATCH("kg",A1:A70,0)'
    sheet['B2'] = '=COUNTIF(A1:A70,"kg")'
    expected = {'Sheet!B1': 70, 'Sheet!B2': 70}
    code = generate(tmp_path, book, list(expected))
    assert code.count('&load_range(') == 2
    execute(tmp_path, expected)


@pytest.mark.parametrize(('formula', 'version', 'diagnostic'), [
    ('=LEN("😀")', 3, 'LEN does not support workbook compatibility version 3 at sheet!B1'),
    ('=SEARCH("x","😀x")', None, 'SEARCH does not support workbook compatibility version None at sheet!B1'),
    ('=UPPER(A1)', 1, 'UPPER has no verified portable casing for U+03B1 at sheet!B1'),
    ('=VLOOKUP("x",{"x",1},2)', 1, 'Rust VLOOKUP requires exact mode at sheet!B1'),
])
def test_text_blockers_cannot_be_swallowed_by_iferror(tmp_path, formula, version, diagnostic):
    if not shutil.which('cargo'):
        pytest.skip('Requires Cargo to build the generated standalone model')
    book = Workbook()
    sheet = book.active
    sheet['A1'], sheet['B1'] = 'a', f'=IFERROR({formula[1:]},99)'
    path = tmp_path / 'source.xlsx'
    book.save(path)
    book.close()
    targets = ['Sheet!B1']
    _, trace = read_source(path, targets, complete_arrays=True)
    path.unlink()
    if formula == '=UPPER(A1)':
        next(cell for cell in trace['cells'] if cell['address'] == 'Sheet!A1')['value'] = 'α'
    trace['text_compatibility_version'] = version
    rust_probe(trace, source_programs(trace), targets, tmp_path / 'rust')
    result = subprocess.run(['cargo', 'run', '--locked', '--quiet', '--', 'requests/0.json'],
                            cwd=tmp_path / 'rust', capture_output=True, text=True, check=False)
    assert result.returncode == 1 and diagnostic in result.stderr


def test_sparse_whole_column_count_and_rows_geometry(tmp_path):
    book = Workbook()
    model = book.active
    model.title = 'Model'
    inputs = book.create_sheet('Inputs')
    for row, value in enumerate((1, True, '12', '#N/A', None, '=1+1'), 1):
        inputs.cell(row, 1, value)
    inputs['A1048576'] = 3
    formulas = [
        ('=COUNT(Inputs!A:A)', 3),
        ('=ROWS(Inputs!A:A)', 1048576),
        ('=ROWS(Inputs!B2:D8)', 7),
        ('=COUNT(Inputs!A1:A6,Inputs!A2,Inputs!A3,TRUE,"12","bad",#N/A)', 4),
        ('=COUNT(Inputs!A5,Inputs!D8)', 0),
        ('=ROWS(Inputs!A4)', 1),
        ('=COUNT(IF(TRUE,Inputs!A3,"text"),IF(FALSE,0,TRUE))', 1),
        ('=COUNT(1&"", " 7 ", "1e2")', 3),
        ('=COUNT(Inputs!A1:A1048576)', 3),
        ('=COUNT(IF(TRUE,Inputs!A:A,0))', 3),
        ('=COUNT(IF(FALSE,0,IF(FALSE,0,Inputs!A:A)))', 3),
    ]
    expected = {f'Model!A{row}': value for row, (_, value) in enumerate(formulas, 1)}
    for row, (formula, _) in enumerate(formulas, 1):
        model.cell(row, 1, formula)
    source = generate(tmp_path, book, list(expected))
    assert len(source) < 5000
    execute(tmp_path, expected)


def test_grouped_rows_distinguishes_moving_and_growing_ranges(tmp_path):
    book = Workbook()
    sheet = book.active
    expected = {}
    for row in range(1, 6):
        sheet.cell(row, 1, f'=ROWS($C$1:C{row})')
        sheet.cell(row, 2, f'=ROWS(D{row}:D{row + 1})')
        expected[f'Sheet!A{row}'] = row
        expected[f'Sheet!B{row}'] = 2
    generate(tmp_path, book, list(expected))
    execute(tmp_path, expected)


@pytest.mark.parametrize("years", [106, 1060])
def test_copied_projection_has_one_computation_and_one_loop(tmp_path, years):
    book = Workbook()
    sheet = book.active
    sheet.title = "Main"
    for row in range(1, years + 1):
        sheet.append([row, f"=A{row}+10"])
    expected = {f"Main!B{i}": i + 10 for i in range(1, years + 1)}
    source = generate(tmp_path, book, list(expected))
    assert source.count("for i in ") == source.count("binary(") == 1
    assert f"for i in 0..{years} " in source
    assert "let mut values = vec![" in source
    assert "if " not in source and "match " not in source
    project = tmp_path / "rust"
    runtime = (project / "src/main.rs").read_text(encoding="utf-8")
    assert "fn concatenate(" not in runtime and "fn reference_sumproduct(" not in runtime
    manifest = tomllib.loads((project / "Cargo.toml").read_text(encoding="utf-8"))
    assert manifest["features"] == {"trace-reads": []}
    assert set(manifest["dependencies"]) == {"serde_json"}
    execute(tmp_path, expected, "--all-features")


def test_snapshot_projection_runs_all_104_periods(tmp_path):
    plan, trace = _markov_recurrence_fixture(104)
    book = Workbook()
    sheet = book.active
    sheet.title = "Main"
    left, right = 1, 2
    sheet["C1"], sheet["D1"] = left, right
    for row in trace["cells"]:
        sheet[row["address"].split("!")[1]] = row["formula"]
    expected = {}
    for row in range(2, 106):
        left, right = right + 1, left + 2
        expected.update({f"Main!C{row}": left, f"Main!D{row}": right})
    assert expected["Main!D2"] != expected["Main!C2"] + 2
    source = generate(tmp_path, book, list(expected), semantic_plan=plan)
    assert source.count("for i in ") == 1
    assert source.count("binary(") == 2
    assert source.rindex("binary(") < source.index("pending.drain")
    execute(tmp_path, expected)


@pytest.mark.parametrize("change", [0, 30, 0], ids=["original", "changed", "restored"])
def test_override_gap_absolute_reference_and_other_sheet(tmp_path, change):
    book = Workbook()
    sheet = book.active
    sheet.title = "Main"
    other = book.create_sheet("Other")
    sheet["A1"], sheet["B1"], other["A1"] = 4, "=A1", 100
    book.defined_names.add(DefinedName("BaseRate", attr_text="'Other'!$A$1"))
    expected = {"Main!B1": 4}
    for row in (2, 3, 4, 5, 6, 8, 9, 10):
        amount = row + (change if row == 3 else 0)
        sheet[f"A{row}"], other[f"A{row}"] = amount, row * 10
        if row == 4:
            formula, answer = "=Other!A4+BaseRate", 140
        elif row == 10:
            formula, answer = "=Other!A10+$A$1", 104
        else:
            formula, answer = f"=A{row}+$A$1", amount + 4
        sheet[f"B{row}"] = formula
        expected[f"Main!B{row}"] = answer
    source = generate(tmp_path, book, list(expected))
    assert "main!B7" not in source
    assert "main!A3" in source and "other!A4" in source
    execute(tmp_path, expected)


def test_same_period_lag_and_scalar_between_loops(tmp_path):
    book = Workbook()
    sheet = book.active
    sheet.title = "Main"
    sheet["B1"] = 10
    sheet["D1"] = "=C4+1"
    expected = {"Main!D1": 15}
    for row in range(2, 5):
        sheet[f"A{row}"] = row
        sheet[f"B{row}"] = f"=B{row-1}+1"
        sheet[f"C{row}"] = f"=B{row}+1"
        sheet[f"E{row}"] = f"=C{row}+$D$1"
        expected.update({f"Main!B{row}": row + 9, f"Main!C{row}": row + 10, f"Main!E{row}": row + 25})
    source = generate(tmp_path, book, list(expected))
    assert source.count("for i in ") == 2
    assert "let mut values = [" in source and "Ok(vec![load(&values" in source
    execute(tmp_path, expected)


@pytest.mark.parametrize("separate_sheets", [False, True], ids=["axis", "checked-cell-order"])
def test_previous_and_current_period_alternate_in_member_order(tmp_path, separate_sheets):
    book = Workbook()
    left = book.active
    left.title = "Left" if separate_sheets else "Main"
    right = book.create_sheet("Right") if separate_sheets else left
    column = "B" if separate_sheets else "C"
    right[f"{column}1"] = 1
    expected = {}
    for row in range(2, 6):
        left[f"B{row}"] = f"=Right!B{row-1}+1" if separate_sheets else f"=C{row-1}+1"
        right[f"{column}{row}"] = f"=Left!B{row}+1" if separate_sheets else f"=B{row}+1"
        expected[f"{left.title}!B{row}"] = 2 * row - 2
        expected[f"{right.title}!{column}{row}"] = 2 * row - 1
    source = generate(tmp_path, book, list(expected))
    schedule, = json.loads((tmp_path / "rust/schedule.json").read_bytes())
    assert schedule["members"] == 8
    if separate_sheets:
        assert "for i in " not in source and source.count("values.push(") == 8
        assert schedule["fallbacks"] == {"checked cell order": 8}
    else:
        # B2 reads the scalar seed C1. The following B cells read the previous computed C.
        assert source.count("for i in 0..4 ") == 1 and source.count("binary(") == 3
        assert "pending" not in source and schedule["fallbacks"] == {"isolated member or variant": 1}
    execute(tmp_path, expected)


def test_member_order_and_reviewed_plan_must_both_satisfy_edges():
    cells = [{"address": f"main!{key}1", "variable_id": key, "indices": [], "role": "ordinary_formula"}
             for key in ("B", "C")]
    steps = [{"loop_axis": None, "nodes": [{"families": [(c["variable_id"], [c])]}]} for c in cells]
    edges = [{"consumer": "Main!C1", "prerequisite": "Main!B1"}]
    plan = {"order": ["B", "C"], "recurrences": []}
    for reviewed, actual in [(None, steps[::-1]), (plan, steps[::-1]), ({**plan, "order": ["C", "B"]}, steps)]:
        with pytest.raises(ValueError, match=r"main!C1.*main!B1 before"):
            rust_project._scheduled_cells(reviewed, cells, edges, actual)


def test_grouped_lazy_reads_typed_errors_blank_bool_and_mod(tmp_path):
    book = Workbook()
    sheet = book.active
    sheet.title = "Main"
    expected = {}
    for i, (a, b, remainder) in enumerate(((-4, 3, 2), (4, -3, -2), (4, 0, {"excel_error": "#DIV/0!"})), 1):
        sheet[f"A{i}"], sheet[f"B{i}"] = a, b
        for column, formula, answer in [
            ("C", f"=IF(A{i}<>0,MOD(A{i},B{i}),Z{i})", remainder),
            ("D", f"=IFERROR(C{i},9)", 9 if not b else remainder),
            ("E", f"=IFNA(#N/A,A{i})", a),
            ("F", f"=IFNA(C{i},99)", remainder),
            ("G", f"=IF(A{i}<0,TRUE,FALSE)", a < 0),
            ("H", f"=I{i}+1", 1),
            ("J", f"=IF(A{i}=0,Z{i},1/0)", {"excel_error": "#DIV/0!"}),
        ]:
            sheet[f"{column}{i}"] = formula
            expected[f"Main!{column}{i}"] = answer
    generate(tmp_path, book, list(expected))
    execute(tmp_path, expected)


def test_members_must_be_unique_complete_and_correctly_bound():
    cells = [{"address": "main!B1", "indices": [0], "variable_id": "out"}]
    call = {**cells[0], "schedule_point": 0, "logical_offset": 0}

    def transfer(calls):
        step = {"loop_axis": "year", "loop_start": 0, "loop_stop": 1,
                "nodes": [{"families": [("family", calls)]}]}
        return rust_project._step_order([step], cells)

    assert transfer([call]) == cells
    for wrong in ([], [call, call], [{**call, "address": "other!B1"}],
                  [{**call, "indices": [1]}], [{**call, "schedule_point": 1}]):
        with pytest.raises(ValueError, match="B1"):
            transfer(wrong)


def test_sum_multiplies_corresponding_range_values(tmp_path):
    book = Workbook()
    sheet = book.active
    sheet.title = "Summary"
    sheet.append([1, 2])
    sheet.append([2, 3])
    sheet["B3"] = "=SUM(A1:A2*B1:B2)"
    generate(tmp_path, book, ["Summary!B3"])
    execute(tmp_path, {"Summary!B3": 8})


@pytest.mark.parametrize("changed", [False, True], ids=["saved", "changed"])
def test_array_members_and_dynamic_ranges_use_bound_values(tmp_path, changed):
    book = Workbook()
    data = book.active
    data.title = "Data"
    model = book.create_sheet("Model")
    data["A1"], data["A2"], data["A3"] = (3, None, 4) if changed else (2, 5, None)
    data["B1"], data["B2"], data["B3"] = 10, 20, 30
    data["C1"], data["D1"], data["E1"], data["F1"] = "east", None, "west", "north"
    data["H1"], data["H2"], data["H3"] = int(changed), 3 if changed else 2, "#N/A"
    data["G1"], data["G50000"], data["G1048576"] = 3, "3", "=2+2" if changed else "=1+2"
    data["G1000"] = "$1,000.00"
    book.defined_names.add(DefinedName("Height", attr_text="Data!$H$2"))
    book.defined_names.add(DefinedName("Displacement", attr_text="Data!$H$1"))
    model["C2"] = ArrayFormula("C2:C4", "=Data!$A1:A3*Data!$B$1:$B$3")
    model["D2"] = ArrayFormula("D2:F2", "=OFFSET(Data!$C$1,0,Displacement,1,3)")
    model["G2"] = "=SUM(C2:C4)"
    model["G3"] = '=E2&":"&F2'
    model["H2"] = ArrayFormula("H2:I3", "={1,2;3,4}*Height")
    model["A3"] = "=OFFSET(Data!$C$1,0,2*Displacement)"
    model["A4"] = "=SUM(OFFSET(Data!$A$1,0,0,Height,1))"
    model["A5"] = "=SUM(Data!$A$1:OFFSET(Data!A1,Height-1,0))"
    model["A6"] = "=MATCH(MAX(Data!A1:A3),Data!A1:A3,0)"
    model["A7"] = "=INDEX({2,4;6,8},MOD(Displacement,2)+1,2)"
    model["A8"] = "=COUNTIF(Data!G:G,3)"
    model["A9"] = '=COUNTIF(Data!G:G,"")'
    model["A10"] = '=COUNTIF(Data!G:G,">=3")'
    model["A11"] = "=COUNTIF(Data!H1:H3,#N/A)"
    model["A12"] = "=MAX(Data!H1:H3)"
    model["A13"] = "=OFFSET(Data!A1,-1,0)"
    model["A14"] = "=INDEX({1,2},3)"
    model["A15"] = ArrayFormula("A15", "=SUM(Data!A1:B2*Data!A1:B2)")
    model["A16"] = ArrayFormula("A16", "=SUM(Data!A1:B3*Data!A1:B2)")
    model["A17"] = '=COUNTIF(Data!G:G,"=$1,000")'
    model["A18"] = '=COUNTIF(Data!H1:H3,"#N/A")'
    expected = {
        "C2": 30 if changed else 20, "C3": 0 if changed else 100, "C4": 120 if changed else 0,
        "D2": 0 if changed else "east", "E2": "west" if changed else 0,
        "F2": "north" if changed else "west", "G2": 150 if changed else 120,
        "G3": "west:north" if changed else "0:west",
        "H2": 3 if changed else 2, "I2": 6 if changed else 4,
        "H3": 9 if changed else 6, "I3": 12 if changed else 8,
        "A3": "west" if changed else "east", "A4": 7, "A5": 7,
        "A6": 3 if changed else 2, "A7": 8 if changed else 4,
        "A8": 2 if changed else 3, "A9": 1_048_572, "A10": 2,
        "A11": 1, "A12": {"excel_error": "#N/A"}, "A13": {"excel_error": "#REF!"},
        "A14": {"excel_error": "#REF!"}, "A15": 509 if changed else 529,
        "A16": {"excel_error": "#N/A"}, "A17": 1, "A18": 1,
    }
    expected = {f"Model!{address}": value for address, value in expected.items()}
    source = generate(tmp_path, book, list(expected))
    assert len(source) < 14000
    assert source.count("let array = spill(") == 3
    execute(tmp_path, expected)


def test_countif_uses_excel_text_ordering(tmp_path):
    book = Workbook()
    sheet = book.active
    sheet["A1"], sheet["A2"] = "Apple", "Cranberry"
    sheet["B1"] = '=COUNTIF(A1:A2,">Banana")'
    generate(tmp_path, book, ["Sheet!B1"])
    execute(tmp_path, {'Sheet!B1': 1})


@pytest.mark.parametrize(("formula", "unbound", "diagnostic"), [
    ("=IFERROR(SUM(OFFSET(A1,0,0,2,1)),99)", "Sheet!A2", "Unavailable worksheet coordinate"),
    ("=IFERROR(OFFSET(OFFSET(A1,0,0),A3,0),99)", "Sheet!A3", "tried to read sheet!A3"),
])
def test_offset_requires_captured_coordinates_even_under_iferror(tmp_path, formula, unbound, diagnostic):
    if not shutil.which("cargo"):
        pytest.skip("Requires Cargo to build the generated standalone model")
    book = Workbook()
    sheet = book.active
    sheet["A1"], sheet["A2"], sheet["A3"] = 1, 2, 1
    sheet["B1"] = formula
    path = tmp_path / "source.xlsx"
    book.save(path)
    book.close()
    targets = ["Sheet!B1"]
    _, trace = read_source(path, targets, complete_arrays=True)
    path.unlink()
    trace["cells"] = [cell for cell in trace["cells"] if cell["address"] != unbound]
    rust_probe(trace, source_programs(trace), targets, tmp_path / "rust")
    result = subprocess.run(["cargo", "run", "--locked", "--quiet", "--", "requests/0.json"],
                            cwd=tmp_path / "rust", capture_output=True, text=True, check=False)
    assert result.returncode == 1
    assert diagnostic in result.stderr


def assert_detached_arrays(tmp_path, book, expected):
    path = tmp_path / "source.xlsx"
    book.save(path)
    book.close()
    targets = list(expected)
    _, trace = read_source(path, targets, complete_arrays=True)
    raw = {cell["address"]: cell["value"] for cell in trace["cells"] if cell["role"] == "source_value"}
    programs = source_programs(trace)
    plan = standalone_plan(trace, raw)
    rust_probe(trace, programs, targets, tmp_path / "rust", semantic_plan=plan)
    result = run_standalone(path, plan, trace, programs, raw, targets, "base", tmp_path)
    assert result["targets"] == expected
    assert not path.exists()
    execute(tmp_path, expected)
    return trace


@pytest.mark.parametrize(("offset", "expected"), [(-1, 42), (0, 3)])
def test_nested_offset_loads_arguments_only_for_a_valid_base(tmp_path, offset, expected):
    book = Workbook()
    sheet = book.active
    sheet["A1"], sheet["A2"], sheet["B1"], sheet["C1"] = 2, 3, 1, offset
    sheet["D1"] = "=IFERROR(OFFSET(OFFSET(A1,C1,0),B1,0),42)"
    trace = assert_detached_arrays(tmp_path, book, {"Sheet!D1": expected})
    assert any(cell["address"] == "Sheet!B1" for cell in trace["cells"]) == (offset == 0)


def test_offset_invalid_text_is_an_excel_error_not_a_trace_failure(tmp_path):
    book = Workbook()
    sheet = book.active
    sheet["A1"], sheet["A2"], sheet["B1"] = 2, 3, "n/a"
    sheet["D1"] = "=IFERROR(SUM(OFFSET(A1,0,0,B1,1)),42)"
    sheet["D2"] = "=SUM(OFFSET(A1,0,0,B1,1))"
    sheet["D3"] = "=OFFSET(A1,B1,0)"
    value_error = {"excel_error": "#VALUE!"}
    assert_detached_arrays(tmp_path, book, {"Sheet!D1": 42, "Sheet!D2": value_error, "Sheet!D3": value_error})


@pytest.mark.parametrize("offset", [False, True], ids=["direct", "offset"])
@pytest.mark.parametrize("selector", [0, 1])
def test_cse_if_reads_only_the_selected_matrix_arm(tmp_path, offset, selector):
    book = Workbook()
    sheet = book.active
    sheet.append([2, 5, selector])
    sheet.append([3, 7])
    yes, no = ("OFFSET(A1,0,0,1,2)", "OFFSET(A2,0,0,1,2)") if offset else ("A1:B1", "A2:B2")
    sheet["D1"] = ArrayFormula("D1:E1", f"=IF(C1,{yes},{no})")
    sheet["F1"] = "=SUM(D1:E1)"
    first, second = (2, 5) if selector else (3, 7)
    trace = assert_detached_arrays(tmp_path, book, {"Sheet!D1": first, "Sheet!E1": second, "Sheet!F1": first + second})
    raw = {cell["address"] for cell in trace["cells"] if cell["role"] == "source_value"}
    assert raw == ({"Sheet!A1", "Sheet!B1", "Sheet!C1"} if selector else {"Sheet!A2", "Sheet!B2", "Sheet!C1"})


def test_cse_if_keeps_default_boolean_and_scalar_condition_error(tmp_path):
    book = Workbook()
    sheet = book.active
    sheet.append([2, 5, False])
    sheet["C2"] = "#N/A"
    sheet["D1"] = ArrayFormula("D1:E1", "=IF(C1,A1:B1)")
    sheet["D2"] = ArrayFormula("D2:E2", "=IF(C2,A1:B1)")
    error = {"excel_error": "#N/A"}
    trace = assert_detached_arrays(tmp_path, book, {"Sheet!D1": False, "Sheet!E1": False, "Sheet!D2": error, "Sheet!E2": error})
    assert all(cell["address"] not in {"Sheet!A1", "Sheet!B1"} for cell in trace["cells"])


def test_cse_if_still_rejects_array_conditions(tmp_path):
    book = Workbook()
    sheet = book.active
    sheet.append([True, False])
    sheet["D1"] = ArrayFormula("D1:E1", "=IF(A1:B1,2,3)")
    with pytest.raises(ValueError, match="unsupported Rust operation reference"):
        generate(tmp_path, book, ["Sheet!D1", "Sheet!E1"])


@pytest.mark.parametrize("changed", [False, True], ids=["narrow-valid-window", "wider-error-window"])
def test_cse_error_handlers_keep_window_coordinates_and_lazy_replacement(tmp_path, changed):
    book = Workbook()
    sheet = book.active
    sheet.append([2, "#N/A" if changed else 5, 2 if changed else 1])
    sheet.append(["#DIV/0!" if changed else 3, 7, 9])
    sheet["D1"] = ArrayFormula("D1:E2", "=IFERROR(OFFSET(A1,0,0,2,$C$1),$C$2)")
    sheet["G1"] = ArrayFormula("G1:H2", "=IFNA(OFFSET(A1,0,0,2,$C$1),$C$2)")
    sheet["J1"] = ArrayFormula("J1:K2", "=IFERROR(OFFSET(A1,-1,0,2,2),8)")
    sheet["F1"] = "=SUM(D1:E1)"
    div_error = {"excel_error": "#DIV/0!"}
    expected = {
        "D1": 2, "E1": 9 if changed else 2, "D2": 9 if changed else 3, "E2": 7 if changed else 3,
        "G1": 2, "H1": 9 if changed else 2, "G2": div_error if changed else 3, "H2": 7 if changed else 3,
        "F1": 11 if changed else 4, "J1": 8, "K1": 8, "J2": 8, "K2": 8,
    }
    trace = assert_detached_arrays(tmp_path, book, {f"Sheet!{address}": value for address, value in expected.items()})
    assert any(cell["address"] == "Sheet!C2" for cell in trace["cells"]) == changed


@pytest.mark.parametrize(("shift", "error"), [(0, False), (0, True), (-1, False)])
def test_cse_offset_checks_replacement_shape_only_when_needed(tmp_path, shift, error):
    book = Workbook()
    sheet = book.active
    sheet.append(["#N/A" if error else 2, 5, 11, 13])
    sheet.append([3, 7, 17, 19])
    sheet["G1"] = ArrayFormula("G1:H2", f"=IFERROR(OFFSET(A1,{shift},0,2,2),C1:D2)")
    if error:
        path = tmp_path / "source.xlsx"
        book.save(path)
        book.close()
        with pytest.raises(ValueError, match="CSE OFFSET error replacement must be a scalar"):
            read_source(path, ["Sheet!G1"], complete_arrays=True)
    else:
        values = (11, 13, 17, 19) if shift == -1 else (2, 5, 3, 7)
        expected = dict(zip(("Sheet!G1", "Sheet!H1", "Sheet!G2", "Sheet!H2"), values, strict=True))
        trace = assert_detached_arrays(tmp_path, book, expected)
        assert any(cell["address"] == "Sheet!D2" for cell in trace["cells"]) == (shift == -1)


@pytest.mark.parametrize("unbound", ["Sheet!A3", "Sheet!B1"], ids=["count-blank", "used-fallback"])
def test_cse_handler_and_count_keep_unbound_reads_as_hard_failures(tmp_path, unbound):
    if not shutil.which("cargo"):
        pytest.skip("Requires Cargo to build the generated standalone model")
    book = Workbook()
    sheet = book.active
    sheet["A1"], sheet["A2"], sheet["B1"] = "#N/A", 2, 8
    sheet["D1"] = ArrayFormula("D1:D2", "=IFERROR(OFFSET(A1,0,0,2,1),B1)")
    sheet["E1"] = "=COUNT(OFFSET(A1,2,0))"
    path = tmp_path / "source.xlsx"
    book.save(path)
    book.close()
    targets = ["Sheet!D1", "Sheet!D2", "Sheet!E1"]
    _, trace = read_source(path, targets, complete_arrays=True)
    path.unlink()
    assert any(cell["address"] == unbound for cell in trace["cells"])
    trace["cells"] = [cell for cell in trace["cells"] if cell["address"] != unbound]
    rust_probe(trace, source_programs(trace), targets, tmp_path / "rust")
    result = subprocess.run(["cargo", "run", "--locked", "--quiet", "--", "requests/0.json"],
                            cwd=tmp_path / "rust", capture_output=True, text=True, check=False)
    assert result.returncode == 1
    diagnostic = "Unavailable worksheet coordinate" if unbound == "Sheet!A3" else "tried to read sheet!B1"
    assert diagnostic in result.stderr


def test_count_offset_counts_only_numeric_reference_cells(tmp_path):
    book = Workbook()
    sheet = book.active
    for row, value in enumerate((2, 3, None, "8", "#N/A", True), 1):
        sheet.cell(row, 1, value)
    sheet["B1"] = 2
    formulas = [
        ("=COUNT(OFFSET(A1,0,0,B1,1))", 2), ("=COUNT(A1:A2)", 2),
        ("=COUNT(OFFSET(A1,B1,0))", 0), ("=COUNT(A3)", 0),
        ("=COUNT(OFFSET(A1,B1+1,0))", 0), ("=COUNT(OFFSET(A1,B1+2,0))", 0),
        ("=COUNT(OFFSET(A1,B1+3,0))", 0), ('=COUNT("8",TRUE)', 2),
        ("=COUNT(OFFSET(A1,-1,0))", 0), ("=SUM(OFFSET(A1,0,0,B1,1))", 5),
    ]
    expected = {}
    for row, (formula, value) in enumerate(formulas, 1):
        sheet.cell(row, 4, formula)
        expected[f"Sheet!D{row}"] = value
    trace = assert_detached_arrays(tmp_path, book, expected)
    blank = next(cell for cell in trace["cells"] if cell["address"] == "Sheet!A3")
    assert blank["role"] == "structural_blank" and blank["value"] is None


def test_single_cell_cse_uses_the_top_left_of_its_array_value(tmp_path):
    book = Workbook()
    sheet = book.active
    sheet.append([2, 7])
    sheet.append([3, 11])
    sheet["D1"] = ArrayFormula("D1", "=A1:B2")
    sheet["D2"] = ArrayFormula("D2", "=OFFSET(A1,0,0,2,2)")
    sheet["D3"] = ArrayFormula("D3", "=SUM(A1:B2*A1:B2)")
    sheet["D4"] = "=D1+D2"
    assert_detached_arrays(tmp_path, book, {"Sheet!D1": 2, "Sheet!D2": 2, "Sheet!D3": 183, "Sheet!D4": 4})


@pytest.mark.parametrize(("left", "right", "expected"), [
    ("1,000", 2, 2012),
    ("1,000", "#N/A", {"excel_error": "#N/A"}),
    ("-1,000.5", 2, -1989),
    ("n/a", 2, {"excel_error": "#VALUE!"}),
    ("10,00", 2, {"excel_error": "#VALUE!"}),
])
def test_cse_product_coerces_grouped_decimal_text_and_preserves_errors(tmp_path, left, right, expected):
    book = Workbook()
    sheet = book.active
    sheet.append([left, right])
    sheet.append([3, 4])
    sheet["D1"] = ArrayFormula("D1", "=SUM(A1:A2*B1:B2)")
    assert_detached_arrays(tmp_path, book, {"Sheet!D1": expected})


def test_offset_defaults_only_omitted_sizes_to_the_base_geometry(tmp_path):
    book = Workbook()
    sheet = book.active
    sheet.append([2, 7])
    sheet.append([3, 11])
    for row, formula in enumerate((
        "=SUM(OFFSET(A1:B2,0,0,,1))",
        "=SUM(OFFSET(A1:B2,0,0,,))",
        "=SUM(OFFSET(A1:B2,1,0,1,))",
        "=SUM(OFFSET(A1:B2,0,0,0,1))",
        "=SUM(OFFSET(A1:B2,0,0,A5,1))",
    ), 1):
        sheet.cell(row, 4, formula)
    ref_error = {"excel_error": "#REF!"}
    expected = {f"Sheet!D{row}": value for row, value in enumerate((5, 23, 14, ref_error, ref_error), 1)}
    assert_detached_arrays(tmp_path, book, expected)


@pytest.mark.parametrize("changed", [False, True], ids=["saved", "changed"])
def test_direct_offset_and_range_endpoint_keep_their_array_layout(tmp_path, changed):
    book = Workbook()
    data = book.active
    data.title = "Data"
    data.append([11 if changed else 3, None if changed else 4])
    data.append([5, 7])
    calc = book.create_sheet("Calc")
    calc["D1"] = ArrayFormula("D1:E2", "=OFFSET(Data!A1,0,0,2,2)")
    calc["G1"] = ArrayFormula("G1:H1", "=OFFSET(Data!A1,0,0,1,2)")
    calc["J1"] = ArrayFormula("J1:K2", "=Data!A1:OFFSET(Data!A1,1,1)")
    calc["A1"] = "=OFFSET(Data!A1,0,1)"
    calc["A2"] = "=OFFSET(Data!A1,-1,0)"
    first, second = (11, 0) if changed else (3, 4)
    expected = {"D1": first, "E1": second, "D2": 5, "E2": 7, "G1": first, "H1": second,
                "J1": first, "K1": second, "J2": 5, "K2": 7, "A1": second, "A2": {"excel_error": "#REF!"}}
    assert_detached_arrays(tmp_path, book, {f"Calc!{address}": value for address, value in expected.items()})


@pytest.mark.parametrize("selector", [0, 1])
def test_index_array_constants_keep_whole_axes_for_cse_results(tmp_path, selector):
    book = Workbook()
    sheet = book.active
    sheet["A1"] = selector
    sheet["B1"] = ArrayFormula("B1:B2", "=INDEX({1,2;3,4},MOD(A1,2),2)")
    sheet["D1"] = ArrayFormula("D1:E1", "=INDEX({2,4;6,8},MOD(A1,2)+1,0)")
    sheet["F1"] = ArrayFormula("F1:G2", "=INDEX({1,2;3,4},0,0)")
    sheet["D4"] = ArrayFormula("D4:E4", "=INDEX({1,2;3,4},3,0)")
    sheet["A4"] = "=INDEX({1,2;3,4},1,2)"
    error = {"excel_error": "#REF!"}
    expected = {"B1": 2, "B2": 2 if selector else 4, "D1": 6 if selector else 2, "E1": 8 if selector else 4,
                "F1": 1, "G1": 2, "F2": 3, "G2": 4, "A4": 2, "D4": error, "E4": error}
    assert_detached_arrays(tmp_path, book, {f"Sheet!{address}": value for address, value in expected.items()})


@pytest.mark.parametrize("changed", [False, True], ids=["saved", "changed"])
def test_worksheet_named_matrix_uses_live_bound_members_in_order(tmp_path, changed):
    book = Workbook()
    data = book.active
    data.title = "Source Data"
    data.append([11 if changed else 3, 4])
    data.append([5, "=A1+4"])
    calc = book.create_sheet("Calc")
    book.defined_names.add(DefinedName("Amount", attr_text="'Source Data'!$A$1:$B$2"))
    book.defined_names.add(DefinedName("Rate", attr_text="'Source Data'!$B$1"))
    calc["D1"] = ArrayFormula("D1:E2", "=Amount*2")
    calc["A1"] = "=Rate+E2"
    expected = {"D1": 22 if changed else 6, "E1": 8, "D2": 10, "E2": 30 if changed else 14,
                "A1": 34 if changed else 18}
    assert_detached_arrays(tmp_path, book, {f"Calc!{address}": value for address, value in expected.items()})


def test_array_result_is_distributed_to_its_fixed_output_geometry(tmp_path):
    book = Workbook()
    sheet = book.active
    sheet["A1"] = ArrayFormula("A1:A2", "={1,2;3,4}")
    sheet["B1"] = ArrayFormula("B1:B3", "={8;9}")
    sheet["C1"] = ArrayFormula("C1:D1", "=A2")
    expected = {"Sheet!A1": 1, "Sheet!A2": 3, "Sheet!B1": 8, "Sheet!B2": 9,
                "Sheet!B3": {"excel_error": "#N/A"}, "Sheet!C1": 3, "Sheet!D1": 3}
    path = tmp_path / "source.xlsx"
    book.save(path)
    book.close()
    _, trace = read_source(path, list(expected), complete_arrays=True)
    programs = source_programs(trace)
    plan = standalone_plan(trace, {})
    rust_probe(trace, programs, list(expected), tmp_path / "rust", semantic_plan=plan)
    assert run_standalone(path, plan, trace, programs, {}, list(expected), "base", tmp_path)["targets"] == expected
    assert not path.exists()
    execute(tmp_path, expected)


def test_unready_array_member_is_rejected_in_the_shared_schedule():
    anchor = {"address": "main!B1", "variable_id": "array", "indices": [0, 0], "role": "ordinary_formula"}
    follower = {**anchor, "address": "main!B2", "indices": [1, 0], "role": "array_follower",
                "array_anchor": anchor["address"]}
    downstream = {"address": "main!C1", "variable_id": "downstream", "indices": [], "role": "ordinary_formula"}
    steps = [{"loop_axis": None, "nodes": [{"families": [(c["variable_id"], [c])]}]} for c in (anchor, downstream)]
    edges = [{"consumer": "Main!B2", "prerequisite": "Main!B1", "relationship": "array_formula_anchor"},
             {"consumer": "Main!C1", "prerequisite": "Main!B2", "relationship": "cell_reference"}]
    cells = [anchor, follower, downstream]
    assert rust_project._scheduled_cells(None, cells, edges, steps)[0] == cells
    with pytest.raises(ValueError, match=r"main!C1.*main!B2 before"):
        rust_project._scheduled_cells(None, cells, edges, steps[::-1])
    with pytest.raises(ValueError, match=r"main!B1.*unsupported Rust shape"):
        rust_project._scheduled_cells({"order": ["array", "downstream"], "recurrences": []}, cells, edges, steps)


@pytest.mark.parametrize("cycle", [False, True])
def test_active_cycle_or_future_index_cannot_become_a_loop(tmp_path, cycle):
    book = Workbook()
    sheet = book.active
    sheet.title = "Main"
    sheet["B1"], sheet["B2"] = "=B2+1", "=B1+1" if cycle else "=1"
    plan, _ = build_plan({"source_sha256": "fixture"}, {}, {"state": "Main!B1:B2"})
    with pytest.raises(ValueError, match="active formula cycle|future-row formula prerequisite"):
        generate(tmp_path, book, ["Main!B1", "Main!B2"], semantic_plan=plan)
    assert not (tmp_path / "rust").exists()

def test_research_rust_groups_without_rendering_python(tmp_path, monkeypatch):
    from excel_to_act.steps.step4 import modular_compiler

    def unexpected(*args, **kwargs):
        pytest.fail("Rust tried to render a Python formula")

    monkeypatch.setattr(modular_compiler, "compile_formula_function", unexpected)
    book = Workbook()
    sheet = book.active
    sheet.title = "Main"
    for row in range(1, 4):
        sheet.append([row, f"=A{row}+1"])
    source = generate(tmp_path, book, ["Main!B1", "Main!B2", "Main!B3"])
    assert source.count("for i in ") == source.count("binary(") == 1
    execute(tmp_path, {f"Main!B{row}": row + 1 for row in range(1, 4)})


def test_rust_shared_operator_order_and_typed_errors(tmp_path):
    book = Workbook()
    ws = book.active
    ws["D7"] = 2
    ws["E7"], ws["E9"], ws["E10"] = 13, "9", 13
    ws["F1048575"], ws["F1048576"] = 23, 24
    cases = (
        ("=D7^2^3", 64),
        ("=(D7^2)^3", 64),
        ("=D7^(2^3)", 256),
        ("=-D7^2", 4),
        ("=-(D7^2)", -4),
        ("=-D7%^2", 0.0004),
        ("=IF(D7=2,7,(D7-2)^0)", 7),
        ("=IF(D7=2,7,(D7-2)^-1)", 7),
        ("=(D7-2)^0", {"excel_error": "#NUM!"}),
        ("=(D7-2)^-1", {"excel_error": "#DIV/0!"}),
        ("=(D7-3)^0.5", {"excel_error": "#NUM!"}),
        ("=#N/A+#VALUE!", {"excel_error": "#N/A"}),
        ("=#VALUE!+#N/A", {"excel_error": "#VALUE!"}),
        ('="bad"+#N/A', {"excel_error": "#VALUE!"}),
        ("=IFERROR(1/(D7-2),7)", 7),
        ("=_xlfn.IFNA(1/(D7-2),7)", {"excel_error": "#DIV/0!"}),
        ("=_xlfn.IFNA(D7,1/0)", 2),
        ("=_xlfn.IFNA(#N/A,7)", 7),
        ("=SUM(E7:E10)", 26),
        ("=SUM(E7,E8,E9,E10)", 26),
        ('=SUM(E7:E10,D7,"9")', 37),
        ("=OFFSET(F1048575,D7-2,0)", 23),
        ("=OFFSET(F1048575,D7-1,0)", 24),
        ("=OFFSET(F1048575,D7,0)", {"excel_error": "#REF!"}),
    )
    expected = {}
    for i, (formula, result) in enumerate(cases, 1):
        ws[f"H{i}"] = formula
        expected[f"Sheet!H{i}"] = result
    generate(tmp_path, book, list(expected))
    execute(tmp_path, expected)
