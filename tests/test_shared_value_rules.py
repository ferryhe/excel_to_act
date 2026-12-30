import json
import os
import shutil
import subprocess

from openpyxl import Workbook
from openpyxl.workbook.defined_name import DefinedName
import pytest

from excel_parity_support import read_source, run_standalone, source_programs, standalone_plan
from excel_to_act.report.capabilities import capability_report
from excel_to_act.steps.step3.calculation import _json_value
from excel_to_act.steps.step4 import ruby_project, rust_project
from tools.research.samples24.project_replay import bound_projection


def error(code):
    return {'excel_error': code}


@pytest.mark.parametrize('condition', [0, 1])
@pytest.mark.parametrize('backend', ['python', 'rust', 'ruby'])
def test_bound_scalar_value_rules(tmp_path, condition, backend):
    command = {'rust': 'cargo', 'ruby': 'ruby'}.get(backend)
    if command and not shutil.which(command):
        pytest.skip(f'{command} is required to run the generated model')
    source = tmp_path / 'source.xlsx'
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = 'Model'
    for address, value in {
        'A1': condition, 'A3': '=""', 'A4': '12', 'A5': '12.5%', 'A6': 'invalid', 'A7': True,
        'B1': '=101+1', 'B2': '=1/0', 'B3': '=1/(A1-1)', 'B4': '=202+1',
        'B5': '=IF(A1,1,#N/A)', 'B6': '=303+1', 'B7': '=IF(A1,#VALUE!,1)', 'B8': '=404+1',
        'B9': '=910+1', 'B10': '=1/0', 'B11': '=100+1', 'B12': '=A2',
    }.items():
        sheet[address] = value
    formulas = {
        'C1': ('=A2+1', 1), 'C2': ('=A3+1', error('#VALUE!')), 'C3': ('=A4+1', 13),
        'C4': ('=A5*8', 1), 'C5': ('=A6+1', error('#VALUE!')), 'C6': ('=+A4', '12'),
        'C7': ('=A2=""', True), 'C8': ('="a"="A"', True), 'C9': ('=A7&A2&A3', 'TRUE'),
        'C10': ('=SUM(A4,A7,A2,"2",TRUE)', 3), 'C11': ('=SUMPRODUCT(A4:A7,A4:A7)', 0),
        'C12': ('=B2+#N/A', error('#DIV/0!')), 'C13': ('=SUM(B2:B2,#N/A)', error('#N/A')),
        'C14': ('=IF(A1,IF(A1,B1,B10),B10)', 102 if condition else error('#DIV/0!')),
        'C15': ('=IFERROR(B3,B4)', 203 if condition else -1),
        'C16': ('=IFNA(B5,B6)', 1 if condition else 304),
        'C17': ('=IFNA(B7,B8)', error('#VALUE!') if condition else 1),
        'C18': ('=IFERROR(B7,B8)', 405 if condition else 1), 'C19': ('=A3', ''),
        'C20': ('=IFNA(A6+#N/A,B9)', error('#VALUE!')),
        'C21': ('=IFNA(SUM(B2:B2,#N/A),B11)', 101),
        'C22': ('=SUM(IF(A1,A4,A7))', 0), 'C23': ('=SUM(IFERROR(A4,B9))', 12),
        'C24': ('=SUMPRODUCT("12",2)', 0), 'C25': ('=SUMPRODUCT(IF(A1,A2,1),2)', error('#VALUE!') if condition else 2),
        'C26': ('=SUMPRODUCT(+A2,2)', error('#VALUE!')),
        'C27': ('=SUMPRODUCT(IFERROR(A2,1),2)', error('#VALUE!')),
        'C28': ('=SUMPRODUCT(IFNA(A2,1),2)', error('#VALUE!')),
        'C29': ('=SUMPRODUCT(+A2,#N/A)', error('#VALUE!')),
        'C30': ('=SUMPRODUCT(IFERROR(1/0,A2),2)', error('#VALUE!')),
        'C31': ('=SUMPRODUCT(IFNA(#N/A,A2),2)', error('#VALUE!')),
        'C32': ('=IFERROR(SUMPRODUCT(+A2,2),42)', 42),
        'C33': ('=SUMPRODUCT(+B12,2)', 0), 'C34': ('=SUMPRODUCT(+B12,#N/A)', error('#N/A')),
        'C35': ('=+A2', 0), 'C36': ('=IFERROR(A2,1)', 0), 'C37': ('=IFNA(A2,1)', 0),
        'C38': ('=SUM(IFNA(#N/A,A2),2)', 2),
    }
    for address, (value, _) in formulas.items():
        sheet[address] = value
    workbook.save(source)
    workbook.close()
    targets = [f'Model!{address}' for address in formulas]
    trace_targets = [*targets, 'Model!B9'] if backend == 'ruby' else targets
    source_results, trace = read_source(source, trace_targets, complete_arrays=True)
    programs = source_programs(trace)
    raw = {cell['address']: cell['value'] for cell in trace['cells'] if cell['role'] == 'source_value'}
    if backend == 'python':
        result = run_standalone(source, standalone_plan(trace, raw), trace, programs, raw, targets, 'base', tmp_path)
        evaluated = {address.upper() for address in result['cells']}
    else:
        directory = tmp_path / backend
        model = bound_projection(trace, programs, targets)
        if backend == 'rust':
            rust_project.write_project(directory, None, *model)
            run = ['cargo', 'run', '--offline', '--locked', '--quiet', '--features', 'trace-reads', '--',
                   'requests/0.json']
        else:
            ruby_project.write_model(directory, None, *model)
            run = ['ruby', 'model.rb', 'requests/0.json']
        source.unlink()
        completed = subprocess.run(run, cwd=directory, env={**os.environ, 'EXCEL_TO_ACT_TRACE_READS': '1'},
                                   capture_output=True, text=True, timeout=120, check=True)
        result = json.loads(completed.stdout)
        evaluated = {line[5:].upper() for line in completed.stderr.splitlines() if line.startswith('eval ')}
        reads = {line[5:].upper() for line in completed.stderr.splitlines() if line.startswith('read ')}
        assert {f'MODEL!{address}' for address in ('B3', 'B5', 'B7', 'B11')} <= reads
    active = ('B1', 'B4', 'B8') if condition else ('B6', 'B10')
    inactive = ('B6', 'B10') if condition else ('B1', 'B4', 'B8')
    assert {f'MODEL!{address}' for address in active} <= evaluated
    assert evaluated.isdisjoint(f'MODEL!{address}' for address in (*inactive, 'B9'))
    for address, (_, expected) in formulas.items():
        actual = result['targets'][f'Model!{address}']
        if type(expected) is int:
            assert type(actual) in (float, int), address
        else:
            assert type(actual) is type(expected), address
        assert actual == expected, address
        assert _json_value(source_results[f'Model!{address}']) == expected, address


@pytest.mark.parametrize(('formula', 'rust_supported', 'ruby_supported'), [
    ('=SUM(A1:A2*B1:B2,1)', False, False),
    ('=SUMPRODUCT(IF(TRUE,A1:A2,A1:A2),B1:B2)', False, False),
    ('=SUM(A1:A2*B1:B2)', True, False),
    ('=SUM(IF(TRUE,A1:A2,B1:B2),1)', True, True),
])
@pytest.mark.parametrize('backend', ['rust_generic', 'ruby'])
def test_aggregate_capability_matches_generated_argument_shape(tmp_path, formula, rust_supported, ruby_supported,
                                                              backend):
    source = tmp_path / 'shape.xlsx'
    workbook = Workbook()
    sheet = workbook.active
    sheet.append([1, 2, formula])
    sheet.append([3, 4])
    workbook.save(source)
    workbook.close()
    targets = ['Sheet!C1']
    _, trace = read_source(source, targets, complete_arrays=True)
    model = bound_projection(trace, source_programs(trace), targets)
    caps = capability_report(source, targets=targets)['backends']
    write, supported = ((rust_project.write_project, rust_supported) if backend == 'rust_generic'
                        else (ruby_project.write_model, ruby_supported))
    output = tmp_path / backend
    if supported:
        assert write(output, None, *model)
    else:
        with pytest.raises(ValueError, match='reference'):
            write(output, None, *model)
        assert not output.exists()
    expected = 'supported' if supported else 'unsupported'
    assert caps[backend]['selected_targets'][expected] == 1


def rust_aggregate_workbook(path, formulas):
    workbook = Workbook()
    sheet = workbook.active
    sheet['D1'], sheet['E1'] = 2, 3
    sheet['D2'] = '2'
    workbook.defined_names.add(DefinedName('InputValue', attr_text='Sheet!$D$1'))
    workbook.defined_names.add(DefinedName('AmountRange', attr_text='Sheet!$D$1:$E$1'))
    for row, formula in enumerate(formulas, 1):
        sheet.cell(row, 3, formula)
    workbook.save(path)
    workbook.close()
    return [f'Sheet!C{row}' for row in range(1, len(formulas) + 1)]


@pytest.mark.parametrize('formula', [
    '=SUMPRODUCT(INDEX({1,2},1,0),D1:E1)',
    '=SUM(INDEX({1,2},1,0),1)',
    '=SUMPRODUCT(INDEX({1,2},1,0),2)',
    '=SUM(OFFSET(D1,0,0,1,2),1)',
    '=SUM(IF(TRUE,{2;3},0),1)',
    '=SUM(IF(TRUE,IF(TRUE,{2;3},0),0),1)',
    '=SUM(IF(TRUE,IF(TRUE,INDEX({1;2},+0,1),0),0),1)',
    '=SUM(INDEX({"2"},1,0),1)',
    '=SUM(INDEX({"2";"3"},1),1)',
    '=SUM(OFFSET(D2,0,0,1,1),1)',
    '=SUMPRODUCT(OFFSET(D3,0,0,1,1),2)',
    '=COUNT(IF(TRUE,AmountRange,0))',
    '=COUNT(InputValue)',
])
def test_rust_reports_and_rejects_unimplemented_range_arguments(tmp_path, formula):
    source = tmp_path / 'shape.xlsx'
    targets = rust_aggregate_workbook(source, [formula])
    _, trace = read_source(source, targets, complete_arrays=True)
    model = bound_projection(trace, source_programs(trace), targets)
    output = tmp_path / 'rust'
    with pytest.raises(ValueError, match='Rust.*aggregate|COUNT requires'):
        rust_project.write_project(output, None, *model)
    assert not output.exists()
    caps = capability_report(source, targets=targets)['backends']['rust_generic']
    assert caps['selected_targets']['unsupported'] == 1


def test_rust_generates_and_runs_supported_range_arguments(tmp_path):
    formulas = [
        ('=SUM(INDEX({1,2},1,2),1)', 3), ('=SUMPRODUCT(INDEX({1,2},1,2),3)', 6),
        ('=SUM(INDEX({1,2},2),1)', 3),
        ('=SUM(INDEX({"2";"3"},1,1),1)', 3),
        ('=SUM(OFFSET(D1,0,0,1,2))', 5), ('=SUM(D1:E1*D1:E1)', 13),
        ('=SUM(OFFSET(D2,0,0,1,1))', 0),
        ('=SUM(IF(TRUE,InputValue,0))', 2), ('=SUM(AmountRange,1)', 6),
        ('=SUM(IF(TRUE,AmountRange,0))', 5), ('=SUM(IF(TRUE,IF(FALSE,0,AmountRange),0),1)', 6),
        ('=SUM(IF(TRUE,D1:E1,0),1)', 6),
    ]
    source = tmp_path / 'shape.xlsx'
    targets = rust_aggregate_workbook(source, [formula for formula, _ in formulas])
    _, trace = read_source(source, targets, complete_arrays=True)
    model = bound_projection(trace, source_programs(trace), targets)
    output = tmp_path / 'rust'
    assert rust_project.write_project(output, None, *model)
    for address, (formula, _) in zip(targets, formulas, strict=True):
        caps = capability_report(source, targets=[address])['backends']['rust_generic']
        status = 'unverified' if 'OFFSET' in formula else 'supported'
        assert caps['selected_targets'][status] == 1, formula
    source.unlink()
    if shutil.which('cargo'):
        command = ['cargo', 'run', '--offline', '--locked', '--quiet', '--', 'requests/0.json']
        results = json.loads(subprocess.check_output(command, cwd=output, timeout=120))
        assert results['targets'] == dict(zip(targets, (expected for _, expected in formulas), strict=True))
