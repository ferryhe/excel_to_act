import json
import shutil
import subprocess

from openpyxl import Workbook
import pytest
from typer.testing import CliRunner

from excel_parity_support import read_source, source_programs
from excel_to_act.interfaces.cli import app
from excel_to_act.report.capabilities import capability_report
from excel_to_act.schemas.step3_ontology import Formula
from excel_to_act.steps.step3.calculation import ExcelError
from excel_to_act.steps.step3.operators import formula_program, lower_program
from excel_to_act.steps.step4.ruby_project import write_model
from tools.research.samples24.project_replay import bound_projection


def _model(path, formulas, value=10, condition=True):
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = 'Quoted Inputs'
    for cell, raw in {'A1': value, 'A2': 4, 'B1': 6, 'B2': 2, 'A3': condition,
                      'A4': True, 'A5': '10', 'A6': '#N/A', 'A7': 'plain', 'A8': '$5.00', **formulas}.items():
        sheet[cell] = raw
    workbook.save(path)
    workbook.close()
    targets = [f'{sheet.title}!{cell}' for cell in formulas]
    _, trace = read_source(path, targets, complete_arrays=True)
    return bound_projection(trace, source_programs(trace), targets)


@pytest.mark.skipif(not shutil.which('ruby'), reason='Ruby is required to run the generated program')
def test_standalone_ruby_exact_requests_and_typed_results(tmp_path):
    formulas = {'D1': '=A1+B1*2', 'D2': '=IF(A3,42,1/0)',
                'D3': '=IF(A3,"#DIV/0!",1/0)', 'D4': '=IF(A3,TRUE,FALSE)',
                'D5': '="Policy "&A1&" / "&A3&" #{中文}"',
                'D6': '=SUM(A1:B2,A4:A5,TRUE,"5")', 'D7': '=SUMPRODUCT(A1:A2,B1:B2)',
                'D8': '=SUMPRODUCT(A1:B2,A1:B2)', 'D9': '=IF(A3,C1,C2)',
                'D10': '=A6', 'D11': '=IF(A1>11,"larger","saved")', 'C2': '=""',
                'D12': '=SUM(SUMPRODUCT(A6:A6,A1:A1),3)'}
    input_path = tmp_path / 'source.xlsx'
    results = []
    for index, (value, checked) in enumerate(((10, True), (19, False))):
        model = _model(input_path, formulas, value, checked)
        output = tmp_path / f'ruby-{index}'
        assert set(write_model(output, None, *model)) == {'model.rb', 'requests/0.json'}
        input_path.unlink()
        run = ['ruby', 'model.rb', 'requests/0.json']
        result = json.loads(subprocess.check_output(run, cwd=output, encoding='utf-8'))
        assert result['schema_version'] == 'excel_to_act.ruby_result.v1'
        assert result['case_id'] == 'base'
        results.append(result['targets'])

        request_file = output / 'requests/0.json'
        request_file.write_text('{"inputs":{"invalid":0}}', encoding='utf-8')
        failure = subprocess.run(run, cwd=output, capture_output=True, text=True, check=False)
        assert failure.returncode == 1 and 'approved frozen case' in failure.stderr and not failure.stdout

    for result, expected in zip(results, (
        (22, 42, '#DIV/0!', True, 'Policy 10 / TRUE #{中文}', 28, 68, 156, 0, {'excel_error': '#N/A'}, 'saved', '', {'excel_error': '#N/A'}),
        (31, {'excel_error': '#DIV/0!'}, {'excel_error': '#DIV/0!'}, False, 'Policy 19 / FALSE #{中文}', 37, 122, 417, '', {'excel_error': '#N/A'}, 'larger', '', {'excel_error': '#N/A'}),
    ), strict=True):
        assert result == dict(zip((f'Quoted Inputs!{cell}' for cell in formulas), expected, strict=True))
        assert type(result['Quoted Inputs!D4']) is bool
        assert type(result['Quoted Inputs!D1']) in (int, float)


@pytest.mark.parametrize(('formula', 'reason'), [
    ('=MAX(A1,A2)', 'unsupported Ruby operation or argument form MAX'),
    ('=SUMPRODUCT(A1:A2,A1:B1)', 'equally shaped direct rectangles'),
])
def test_ruby_unsupported_input_is_rejected_before_writing(tmp_path, formula, reason):
    model = _model(tmp_path / 'source.xlsx', {'D1': formula})
    output = tmp_path / 'ruby'
    with pytest.raises(ValueError, match=reason):
        write_model(output, None, *model)
    assert not output.exists()


@pytest.mark.skipif(not shutil.which('ruby'), reason='Ruby is required to run the generated program')
@pytest.mark.parametrize(('condition', 'outer_guard', 'status', 'expected'), [
    pytest.param('A1="Preferred"', None, 'unsupported', None, id='text'),
    pytest.param('B1=1', None, 'supported', 63, id='number'),
    pytest.param('A2="Preferred"', None, 'unsupported', None, id='blank-left'),
    pytest.param('"Preferred"=A2', None, 'unsupported', None, id='blank-right'),
    pytest.param('A3="Preferred"', None, 'supported', {'excel_error': '#N/A'}, id='error'),
    pytest.param('A1>B1', None, 'supported', 63, id='mixed'),
    pytest.param('A1="Preferred"', 'FALSE', 'supported', 0, id='inactive'),
    pytest.param('A1="Preferred"', 'TRUE', 'unsupported', None, id='active'),
    pytest.param('A1="Preferred"', '#N/A', 'supported', {'excel_error': '#N/A'}, id='guard-error'),
    pytest.param('A1="Preferred"', 'A4', 'unverified', 0, id='guarded'),
    pytest.param('IF(A4,A1,B1)="Preferred"', None, 'unverified', 0, id='computed-type'),
    pytest.param('IF(A4,"Preferred","Standard")="Preferred"', None, 'unsupported', None, id='different-text-false'),
    pytest.param('IF(A9,"Preferred","Standard")="Preferred"', None, 'unsupported', None, id='different-text-true'),
    pytest.param('IF(A3,"Preferred","Standard")="Preferred"', None, 'supported', {'excel_error': '#N/A'},
                 id='computed-text-with-error-guard'),
    pytest.param('IF(IF(A9,A1,B1),"Preferred","Standard")="Preferred"', None, 'unverified',
                 {'excel_error': '#VALUE!'}, id='computed-text-with-unknown-guard'),
    pytest.param('(IF(A4,"Pre","Stand")&"ferred")="Preferred"', None, 'unsupported', None, id='dynamic-concatenation'),
    pytest.param('IF(A4,"Preferred",#N/A)="Preferred"', None, 'unverified', {'excel_error': '#N/A'},
                 id='text-or-error'),
    pytest.param('IF(A4,A2,B1)="Preferred"', None, 'unverified', 0, id='possible-blank'),
    pytest.param('IF(A4,A1,B1)=1', None, 'supported', 63, id='one-known-numeric'),
    pytest.param('+A7="10"', None, 'unsupported', None, id='unary-plus'),
    pytest.param('A5="10"', None, 'unsupported', None, id='computed-text'),
    pytest.param('A8="Preferred"', None, 'unsupported', None, id='concatenated-text'),
    pytest.param('A6="Preferred"', None, 'supported', 0, id='computed-blank'),
])
def test_ruby_report_matches_comparison_runtime(tmp_path, condition, outer_guard, status, expected):
    source = tmp_path / 'source.xlsx'
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = 'Model'
    sheet.append(['Preferred', 1, 3, 5])
    sheet.append([None, 2, 4, 6])
    sheet['A3'], sheet['A4'], sheet['A5'], sheet['A6'], sheet['A7'] = '#N/A', False, '=+A7', '=A2', '10'
    sheet['A8'] = '="Pre"&"ferred"'
    sheet['A9'] = True
    inner = f'IF({condition},SUMPRODUCT(B1:B2,C1:C2,D1:D2),0)'
    sheet['F1'] = f'=IF({outer_guard},{inner},0)' if outer_guard else f'={inner}'
    workbook.save(source)
    workbook.close()
    targets = ['Model!F1']
    report = capability_report(source, targets=targets)
    ruby = report['backends']['ruby']
    assert ruby['selected_targets'] == {key: int(key == status) for key in ('supported', 'unverified', 'unsupported')}
    assert ruby['code_generation'] == 'not_attempted'
    assert ruby['independent_run']['status'] == ruby['reconciliation'] == 'unverified'
    gaps = [gap for gap in report['gaps'] if gap['backend'] == 'ruby' and 'Model!F1' in gap['examples']]
    assert {gap['status'] for gap in gaps} == ({status} if status != 'supported' else set())

    _, trace = read_source(source, targets, complete_arrays=True)
    output = tmp_path / 'ruby'
    write_model(output, None, *bound_projection(trace, source_programs(trace), targets))
    source.unlink()
    run = subprocess.run(['ruby', 'model.rb', 'requests/0.json'], cwd=output, capture_output=True, text=True)
    if expected is None:
        assert run.returncode == 1 and 'Ruby does not support Excel text comparisons.' in run.stderr
    else:
        assert run.returncode == 0, run.stderr
        assert json.loads(run.stdout)['targets'] == {'Model!F1': expected}


@pytest.mark.skipif(not shutil.which('ruby'), reason='Ruby is required to run the generated program')
@pytest.mark.parametrize('problem', ['text', 'rectangle'])
@pytest.mark.parametrize(('guard', 'status'), [('FALSE', 'supported'), ('TRUE', 'unsupported'), ('A2', 'unverified')])
def test_ruby_limits_follow_reference_guard(tmp_path, guard, status, problem):
    source = tmp_path / 'source.xlsx'
    workbook = Workbook()
    sheet = workbook.active
    sheet.append(['Preferred', 1, 3, 5])
    sheet.append([False, 2, 4, 6])
    product = 'SUMPRODUCT(B1:B2,C1:C2,D1:D2)'
    sheet['E1'] = f'=IF({guard},F1,{product})'
    sheet['F1'] = (f'=IF(A1="Preferred",{product},0)' if problem == 'text'
                   else '=SUMPRODUCT(B1:B2,C1:D1,D1:D2)')
    workbook.save(source)
    workbook.close()
    targets = ['Sheet!E1']
    report = capability_report(source, targets=targets)
    ruby = report['backends']['ruby']
    assert ruby['selected_targets'] == {key: int(key == status) for key in ('supported', 'unverified', 'unsupported')}
    code = 'unsupported_type' if problem == 'text' else 'unsupported_shape'
    assert any(gap['backend'] == 'ruby' and gap['code'] == code
               and gap['examples'] == ['Sheet!F1'] for gap in report['gaps'])

    _, trace = read_source(source, targets, complete_arrays=True)
    model = bound_projection(trace, source_programs(trace), targets)
    output = tmp_path / 'ruby'
    if guard == 'TRUE' and problem == 'rectangle':
        with pytest.raises(ValueError, match='equally shaped direct rectangles'):
            write_model(output, None, *model)
        assert not output.exists()
        return
    write_model(output, None, *model)
    source.unlink()
    run = subprocess.run(['ruby', 'model.rb', 'requests/0.json'], cwd=output, capture_output=True, text=True)
    if guard == 'TRUE':
        assert run.returncode == 1 and 'Ruby does not support Excel text comparisons.' in run.stderr
    else:
        assert run.returncode == 0, run.stderr
        assert json.loads(run.stdout)['targets'] == {'Sheet!E1': 63}


def test_ruby_lowers_both_if_arms_in_the_same_formula(tmp_path):
    source = tmp_path / 'source.xlsx'
    model = _model(source, {'D1': '=IF(FALSE,SUMPRODUCT(A1:A2,A1:B1,A1:A2),63)'})
    report = capability_report(source, targets=['Quoted Inputs!D1'])
    assert report['backends']['ruby']['selected_targets']['unsupported'] == 1
    with pytest.raises(ValueError, match='equally shaped direct rectangles'):
        write_model(tmp_path / 'ruby', None, *model)


def test_ruby_generator_command_is_installed():
    cli = CliRunner()
    result = cli.invoke(app, ['step4', 'generate-ruby', '--help'])
    assert result.exit_code == 0 and 'standalone Ruby' in result.stdout
    catalog = json.loads(cli.invoke(app, ['step4', 'tools']).stdout)
    assert any(tool['name'] == 'step4.generate_ruby' for tool in catalog['tools'])


@pytest.mark.skipif(not shutil.which('ruby'), reason='Ruby is required to run the generated program')
def test_ruby_accepts_bound_if_guard_site(tmp_path):
    cell, address = 'D1', 'Quoted Inputs!D1'
    expression = '=SUM(IF(A3,42,A100),1)'
    source = tmp_path / 'source.xlsx'
    layout, cases, programs = _model(source, {cell: expression})
    formula = Formula(family_id='guarded', origin=address, fill=address, expression=expression,
                      program=formula_program(expression, address, projection=False))
    site = 'guarded:1:if'
    bound = lower_program(formula.program, 1, iter([site]), keep_anchors=True)
    assert bound[2][0][3] == site
    assert all(not item['address'].endswith('!A100') for item in cases[0]['trace']['cells'])
    programs['quoted inputs!D1'] = bound
    order = [cases[0]['metadata']['formula_cells'][0]['variable_id']]
    plan = {'order': order, 'recurrences': [], 'partitions': [{'device': 'cpu', 'objects': order}]}
    output = tmp_path / 'ruby'
    write_model(output, plan, layout, cases, programs)
    source.unlink()
    raw = subprocess.check_output(['ruby', 'model.rb', 'requests/0.json'], cwd=output, encoding='utf-8')
    assert json.loads(raw)['targets'] == {address: 43}


@pytest.mark.skipif(not shutil.which('ruby'), reason='Ruby is required to run the generated program')
def test_ruby_numeric_text_and_power_edges_match_native_excel(tmp_path):
    formulas = {'D1': '="2"+1', 'D2': '=+A5', 'D3': '=SUM("12%","1,234.5")',
                'D4': '=0^0', 'D5': '=0^(-1)', 'D6': '=IF(FALSE,1/0)', 'D7': '=SUM(TRUE,1/0)'}
    source = tmp_path / 'source.xlsx'
    output = tmp_path / 'ruby'
    write_model(output, None, *_model(source, formulas))
    source.unlink()
    raw = subprocess.check_output(['ruby', 'model.rb', 'requests/0.json'], cwd=output, encoding='utf-8')
    expected = [3, '10', 1234.62, {'excel_error': '#NUM!'}, {'excel_error': '#DIV/0!'}, False,
                {'excel_error': '#DIV/0!'}]
    assert json.loads(raw)['targets'] == dict(zip((f'Quoted Inputs!{cell}' for cell in formulas), expected, strict=True))


@pytest.mark.skipif(not shutil.which('ruby'), reason='Ruby is required to run the generated program')
@pytest.mark.parametrize(('base', 'power'), [(4, 2), (-4, {'excel_error': '#NUM!'})])
def test_ruby_nonreal_power_survives_shared_tracing(tmp_path, base, power):
    source = tmp_path / 'source.xlsx'
    book = Workbook()
    sheet = book.active
    sheet.title = 'Model'
    for cell, value in {'A1': base, 'A2': 0.5, 'B1': '=A1^A2',
                        'B2': '=IF(FALSE,A1^A100,7)', 'B3': '=A1^2'}.items():
        sheet[cell] = value
    book.save(source)
    book.close()
    expected = {'Model!B1': power, 'Model!B2': 7, 'Model!B3': 16}
    targets = list(expected)
    values, trace = read_source(source, targets, complete_arrays=True)
    assert {key: {'excel_error': value.code} if isinstance(value, ExcelError) else value
            for key, value in values.items()} == expected
    assert all(item['address'] != 'Model!A100' for item in trace['cells'])
    output = tmp_path / 'ruby'
    write_model(output, None, *bound_projection(trace, source_programs(trace), targets))
    source.unlink()
    raw = subprocess.check_output(['ruby', 'model.rb', 'requests/0.json'], cwd=output, encoding='utf-8')
    assert json.loads(raw)['targets'] == expected


@pytest.mark.skipif(not shutil.which('ruby'), reason='Ruby is required to run the generated program')
def test_ruby_coerces_us_financial_text_in_arithmetic_and_sum(tmp_path):
    error = {'excel_error': '#VALUE!'}
    cases = [
        ('=A8+1', 6), ('=20-"+$5.00"', 15), ('="-$5.00"*2', -10), ('=20/"$-5.00"', -4),
        ('=SUM("($5.00)","(5.00)","$ 5.00"," + 5 ")', 0),
        ('=SUM(" 12 % ",1)', 1.12), ('=" 12 % "+1', 1.12), ('=SUM("-1.5 %",1)', 0.985),
        ('="12% "+1', 1.12), ('="1,234.50"+1', 1235.5), ('=SUM("1,234.50%",1)', 13.345),
        ('="5.00 $"+1', error), ('="5 USD"+1', error), ('="N/A"+1', error),
        ('="$5.00%"+1', error), ('=SUM(" $5.00 % ",1)', error), ('="1,23.50"+1', error),
        ('="(12%)"+1', 0.88), ('=SUM("(12%)",1)', 0.88), ('="( 12 % )"+1', 0.88),
        ('="(-$5)"+1', error), ('="($-5)"+1', error), ('="(+5)"+1', error),
        ('="$+5"+1', 6), ('="$5e3"+1', 5001), ('="12%%"+1', error), ('="5 % -"+1', error), ('="5,00"+1', error),
        ('=SUM(A8,1)', 1), ('=SUM(IF(TRUE,A8,0),1)', 1), ('=SUM(+A8,1)', 6),
        ('=A8', '$5.00'), ('="Cost "&A8', 'Cost $5.00'),
    ]
    formulas = {f'D{row}': formula for row, (formula, _) in enumerate(cases, 1)}
    source = tmp_path / 'source.xlsx'
    output = tmp_path / 'ruby'
    write_model(output, None, *_model(source, formulas))
    source.unlink()
    raw = subprocess.check_output(['ruby', 'model.rb', 'requests/0.json'], cwd=output, encoding='utf-8')
    expected = {f'Quoted Inputs!D{row}': result for row, (_, result) in enumerate(cases, 1)}
    assert json.loads(raw)['targets'] == expected


@pytest.mark.skipif(not shutil.which('ruby'), reason='Ruby is required to run the generated program')
def test_ruby_arithmetic_distinguishes_empty_text_from_blank(tmp_path):
    formulas = {
        'A2': '=IF(A1>3,5,"")', 'D1': '=A2+A1', 'D2': '=-A2', 'D3': '=E1+A1',
        'D4': '=SUM(A2,E1,A1)', 'D5': '=A2', 'D6': '=""+A1', 'D7': '=-""',
        'D8': '=A2*A1', 'D9': '=-E1',
    }
    source = tmp_path / 'source.xlsx'
    output = tmp_path / 'ruby'
    write_model(output, None, *_model(source, formulas, value=2))
    source.unlink()
    raw = subprocess.check_output(['ruby', 'model.rb', 'requests/0.json'], cwd=output, encoding='utf-8')
    error = {'excel_error': '#VALUE!'}
    expected = ['', error, error, 2, 2, '', error, error, error, 0]
    assert json.loads(raw)['targets'] == dict(zip((f'Quoted Inputs!{cell}' for cell in formulas), expected, strict=True))


@pytest.mark.skipif(not shutil.which('ruby'), reason='Ruby is required to run the generated program')
def test_ruby_unary_plus_preserves_blank_until_cell_result(tmp_path):
    formulas = {
        'D1': '="Policy "&+A100', 'D2': '=+A100', 'D3': '="x"&+(A100)', 'D4': '=A100',
        'D5': '=+A1', 'D6': '=SUM(+A5,2)', 'D7': '="x"&+(IF(TRUE,A100,C100))',
        'D8': '="x"&IF(TRUE,A100,C100)',
    }
    source = tmp_path / 'source.xlsx'
    output = tmp_path / 'ruby'
    write_model(output, None, *_model(source, formulas))
    source.unlink()
    raw = subprocess.check_output(['ruby', 'model.rb', 'requests/0.json'], cwd=output, encoding='utf-8')
    expected = ['Policy ', 0, 'x', 0, 10, 12, 'x', 'x']
    assert json.loads(raw)['targets'] == dict(zip((f'Quoted Inputs!{cell}' for cell in formulas), expected, strict=True))


@pytest.mark.skipif(not shutil.which('ruby'), reason='Ruby is required to run the generated program')
def test_ruby_sum_keeps_selected_if_references(tmp_path):
    formulas = {
        'D1': '=SUM(IF(A3,A5,A100),2)', 'D2': '=SUM(IF(A3,A7,A100),2)',
        'D3': '=SUM(IF(A3,A4,A100),2)', 'D4': '=SUM(IF(A3,"10",A100),2)',
        'D5': '=SUM(IF(A3,TRUE,A100),2)', 'D6': '=SUM(IF(A3,5+5,A100),2)',
        'D7': '=SUM(IF(FALSE,A100,A5),2)',
    }
    source = tmp_path / 'source.xlsx'
    output = tmp_path / 'ruby'
    write_model(output, None, *_model(source, formulas))
    source.unlink()
    raw = subprocess.check_output(['ruby', 'model.rb', 'requests/0.json'], cwd=output, encoding='utf-8')
    expected = [2, 2, 2, 12, 3, 12, 2]
    assert json.loads(raw)['targets'] == dict(zip((f'Quoted Inputs!{cell}' for cell in formulas), expected, strict=True))


@pytest.mark.skipif(not shutil.which('ruby'), reason='Ruby is required to run the generated program')
def test_ruby_multi_array_sumproduct(tmp_path):
    source = tmp_path / 'source.xlsx'
    output = tmp_path / 'ruby'
    write_model(output, None, *_model(source, {'D1': '=SUMPRODUCT(A1:B1,A2:B2,A1:B1)'}))
    source.unlink()
    raw = subprocess.check_output(['ruby', 'model.rb', 'requests/0.json'], cwd=output, encoding='utf-8')
    assert json.loads(raw)['targets'] == {'Quoted Inputs!D1': 472}
