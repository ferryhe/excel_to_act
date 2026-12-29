"""Exercise the Rust trial using isolated workbook and generated-project evidence."""

import gzip
import json
import os
from pathlib import Path
import shutil
import subprocess
import sys
from threading import Event

from openpyxl import Workbook
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.formula import ArrayFormula
import pytest

from excel_to_act.schemas.step3_ontology import Symbol
from excel_to_act.steps import conversion_workflow as workflow
from excel_to_act.steps.step3.calculation import CellRange
from excel_to_act.steps.step3.operators import lower_program
from excel_to_act.steps.step4 import rust_project
from excel_to_act.steps.step5 import exact_case_trial, rust_trial
from excel_to_act.views import studio_actions, studio_design
from studio_reconciliation_fixture import create_fixture
from test_studio_live import reconciliation_client, reconciliation_server, request_body
from test_studio_matrix_native import _approve, _assert_pass, _matrix, _submit


def test_rust_lowering_rejects_unsupported_work_and_forward_reads():
    literal = ('literal', 1)
    ref = ('reference', CellRange('Sheet', 1, 1, 2, 2))
    with pytest.raises(ValueError, match=r'one-dimensional SUM range.*Sheet!A1:B2'):
        rust_project._expression(('call', 'SUM', [ref]), str, str)
    with pytest.raises(ValueError, match='unsupported Rust operation ABS'):
        rust_project._expression(('call', 'ABS', [literal]), str, str)
    cells = [{'address': f'sheet!A{i+1}', 'variable_id': 'state', 'indices': [i], 'role': 'ordinary_formula'}
             for i in (1, 0)]
    plan = {'order': ['state'], 'recurrences': [{'objects': ['state']}]}
    assert rust_project._scheduled_cells(plan, cells, [])[0] == cells[::-1]
    with pytest.raises(ValueError, match=r'state at sheet!A1.*sheet!A2 before'):
        rust_project._scheduled_cells(plan, cells, [{'consumer': 'Sheet!A1', 'prerequisite': 'Sheet!A2'}])


@pytest.mark.parametrize('reference', ['Sheet!A:A', 'Sheet!A1:A1048576'])
def test_whole_column_order_uses_scheduled_cells(monkeypatch, reference):
    from excel_to_act.steps.step4 import exact_case_schedule

    def expand(*_args, **_kwargs):
        pytest.fail('whole-column dependencies must stay sparse')

    monkeypatch.setattr(exact_case_schedule, 'range_cells', expand)
    cells = [
        {'address': 'sheet!B1', 'variable_id': 'count'},
        {'address': 'sheet!A1048576', 'variable_id': 'source'},
    ]
    edges = [{'consumer': 'Sheet!B1', 'prerequisite': reference}]
    with pytest.raises(ValueError, match=r'sheet!B1.*sheet!A1048576 before'):
        exact_case_schedule.checked_cell_order(cells, edges)
    assert exact_case_schedule.checked_cell_order(cells[::-1], edges)[0] == cells[::-1]


def test_rust_lowering_preserves_step3_excel_error_literals():
    program = lower_program(Symbol(op='error', value='#N/A'), 1)
    assert rust_project._expression(program, str, str) == 'Error("#N/A")'


def test_reviewed_rust_cases_use_bound_text_compatibility(tmp_path):
    if not shutil.which('cargo'):
        pytest.skip('Requires Cargo to build the generated standalone model')
    plan = {'order': ['result'], 'recurrences': []}
    layout = {'raw_bindings': [], 'target_bindings': {'Result': 'result'}, 'text_compatibility_version': 2}
    cases = []
    for i, (case_id, version) in enumerate((('layout', {}), ('variant', {'text_compatibility_version': 1}))):
        request = {'input_overrides': [], 'case': i}
        cases.append({'id': case_id, 'trace': {'edges': [], 'cells': []}, 'raw_request': request,
                      'request': json.dumps(request).encode(), 'metadata': {
                          'formula_cells': [{'address': 'model!B1', 'variable_id': 'result',
                                             'role': 'ordinary_formula', 'indices': []}],
                          'named_bindings': {}, 'fixed_raw_bindings': [], **version}})
    programs = {'model!B1': ('call', 'LEN', [('literal', '😀')])}
    project = tmp_path / 'rust'
    rust_project.write_project(project, plan, layout, cases, programs)
    for index, expected in enumerate((1, 2)):
        result = subprocess.check_output(['cargo', 'run', '--locked', '--quiet', '--', f'requests/{index}.json'],
                                         cwd=project)
        assert json.loads(result)['targets'] == {'Result': expected}


def test_reviewed_rust_named_table_uses_each_cases_captured_cells(tmp_path):
    if not shutil.which('cargo'):
        pytest.skip('Requires Cargo to build the generated standalone model')
    plan = {'order': ['result'], 'recurrences': []}
    layout = {'raw_bindings': [{'address': f'sheet!{cell}', 'variable_id': cell, 'indices': []}
                               for cell in ('A1', 'E1', 'E2', 'F1', 'F2')],
              'target_bindings': {'Result': 'result'}}
    table = {'kind': 'table', 'row_count': 2, 'column_count': 2, 'columns': {
        str(col): [{'variable_id': f'{letter}{row}', 'indices': []} for row in (1, 2)]
        for col, letter in ((1, 'E'), (2, 'F'))}}
    formula = {'address': 'sheet!B1', 'variable_id': 'result', 'role': 'ordinary_formula', 'indices': []}
    steps = [{'loop_axis': None, 'nodes': [{'snapshot': False, 'families': [('lookup', [{**formula, 'group': 0}])]}]}]
    cases = []
    for case_id, key, captured in (('saved', 's', {'F1': 4}), ('changed', 'x', {'F2': 7}), ('missing', 's', {})):
        request = {'input_overrides': [], 'case': case_id}
        raw = {'A1': key, 'E1': 's', 'E2': 'x', **captured}
        trace = {'edges': [], 'cells': [{'address': f'Sheet!{cell}', 'role': 'source_value', 'value': value}
                                       for cell, value in raw.items()]}
        cases.append({'id': case_id, 'raw_request': request, 'request': json.dumps(request).encode(), 'trace': trace,
                      'metadata': {'named_bindings': {'catalog': table}, 'fixed_raw_bindings': [],
                                   'formula_cells': [formula], 'calculation_steps': steps}})
    lookup = ('call', 'VLOOKUP', [('reference', CellRange('Sheet', 1, 1, 1, 1)), ('name', 'Catalog'),
                                  ('literal', 2), ('literal', False)])
    project = tmp_path / 'rust'
    rust_project.write_project(project, plan, layout, cases, {'sheet!B1': lookup})
    for index, expected in enumerate((4, 7, None)):
        result = subprocess.run(['cargo', 'run', '--locked', '--quiet', '--', f'requests/{index}.json'], cwd=project,
                                capture_output=True, text=True, check=False)
        if expected is None:
            assert result.returncode == 1 and 'tried to read sheet!F1' in result.stderr
        else:
            assert result.returncode == 0 and json.loads(result.stdout)['targets'] == {'Result': expected}


def test_formal_rust_requires_sealed_schedule_only_for_new_variants(tmp_path):
    variant = {'variant_id': 'v0001', 'driver_sha256': 'a' * 64}
    files = {}

    def read_steps():
        return exact_case_trial._calculation_steps(tmp_path, files, variant, 'saved')

    assert read_steps() is None
    path = tmp_path / 'schedule_v0001.json.gz'
    data = gzip.compress(b'[{"loop_axis":"row"}]', mtime=0)
    digest = workflow.hash_bytes(data)
    variant.update(schedule_version='step4.calculation_steps.v1', schedule_sha256=digest)
    with pytest.raises(ValueError, match='schedule'):
        read_steps()
    files[path.name] = digest
    path.write_bytes(data)
    assert read_steps() == [{'loop_axis': 'row'}]
    path.write_bytes(gzip.compress(b'[]', mtime=0))
    with pytest.raises(ValueError, match='schedule'):
        read_steps()
    files[path.name] = workflow.hash_file(path)
    with pytest.raises(ValueError, match='schedule'):
        read_steps()
    del variant['schedule_sha256']
    with pytest.raises(ValueError, match='schedule'):
        read_steps()


@pytest.mark.parametrize('mutable', [True, False])
def test_rust_identifies_unsupported_values_at_the_qualified_source(mutable):
    plan = {'order': ['result'], 'recurrences': []}
    layout = {'raw_bindings': [{'address': 'model!A1', 'variable_id': 'amount', 'indices': []}],
              'target_bindings': {'Result': 'result'}}
    case = {'id': 'saved', 'trace': {'cells': [{'address': 'Model!A1', 'role': 'source_value',
                                               'value': ['unsupported']}], 'edges': []},
            'raw_request': {'input_overrides': [{'qualified_address': 'Model!A1', 'value': ['unsupported']}]
                            if mutable else []},
            'metadata': {'formula_cells': [{'address': 'model!B1', 'role': 'ordinary_formula',
                                            'indices': [], 'variable_id': 'result'}],
                         'fixed_raw_bindings': [], 'named_bindings': {}}}
    programs = {'model!B1': ('reference', CellRange('Model', 1, 1, 1, 1))}
    with pytest.raises(ValueError, match=r'Case saved, source Model!A1.*CPU subset'):
        rust_project._case_source(plan, layout, case, programs, 0)


def test_studio_rust_status_distinguishes_active_and_interrupted_trials(tmp_path, monkeypatch):
    root, *_ = create_fixture(tmp_path / 'project', with_ontology=True)
    latest = root / 'rust' / 'latest.json'
    latest.parent.mkdir()
    latest.write_bytes(workflow.json_bytes({'status': 'running'}))
    started, release = Event(), Event()

    def trial(*args, **kwargs):
        started.set()
        assert release.wait(10)
        latest.unlink()
        return {'status': 'missing'}

    monkeypatch.setattr(rust_trial, 'run', trial)
    with reconciliation_server(tmp_path) as server:
        fetch, data = reconciliation_client(server)

        def request(action):
            code, _, body = fetch('/api/rust-trial', request_body(data, action=action))
            assert code == 200, body
            return json.loads(body)

        interrupted = request('open')
        assert interrupted['status'] == 'interrupted'
        assert 'Retry' in interrupted['message']
        job_id = request('run')['id']
        try:
            assert started.wait(5)
            assert request('open')['status'] == 'running'
            code, _, body = fetch(f'/api/job?id={job_id}')
            assert code == 200 and json.loads(body)['status'] == 'running'
        finally:
            release.set()


@pytest.mark.parametrize(("extent", "selector", "formula"), [
    ("E9:E10", "E10", "=B2:B3*1"),
    ("E9:F9", "F9", "=B2:C2*1"),
    ("E9:F10", "F10", "=B2:C3*1"),
])
def test_studio_reports_unbound_array_follower_before_input_approval(tmp_path, extent, selector, formula):
    book = Workbook()
    sheet = book.active
    sheet.title = "Model"
    sheet["A1"], sheet["B2"], sheet["B3"] = 10, "=A1*2", "=B2+1"
    sheet["C2"], sheet["C3"] = "=B2+1", "=B3+1"
    sheet["E9"] = ArrayFormula(extent, formula)
    source = tmp_path / "matrix.xlsx"
    book.save(source)
    book.close()
    root = Path(studio_actions.create_project(source, tmp_path / "project", print)["workflow"])
    _, manifest = workflow.load_workflow(root)
    manifest["mode"] = "synthetic_fixture"
    workflow._write_manifest(root, manifest)
    _approve(root, 1)
    _assert_pass(studio_actions.run_action(root, {"origin": "native"}, "step2-index", {}, None, print))
    _approve(root, 2)
    with pytest.raises(ValueError, match=rf"(?i)Model!{selector}.*multi-cell array.*Model!{extent}.*no retained binding"):
        _submit(root, _matrix(), f"Model!{selector}")
    _assert_pass(_submit(root, _matrix(), "Model!B2"))
    if selector == "F10":
        _assert_pass(_submit(root, _matrix(), "Model!E9"))
        _approve(root, 3)
        with pytest.raises(ValueError, match=r"multi-cell array Model!E9:F10.*no active follower bindings"):
            studio_actions.run_action(root, {"origin": "native"}, "step3-semantics", {}, None, print)


@pytest.mark.skipif(os.environ.get('EXCEL_TO_ACT_TEST_NATIVE') != '1',
                    reason='Set EXCEL_TO_ACT_TEST_NATIVE=1 on Windows with Microsoft Excel')
def test_rust_trial_with_real_excel_rust_and_chromium(tmp_path, monkeypatch):
    if not shutil.which('cargo') or not shutil.which('rustc'):
        pytest.skip('Cargo and rustc are required for the real Rust trial')
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = 'Model'
    for address, value in {'A1': 10, 'A2': 2, 'B2': '=IFERROR(IF(A1>10,A1*A2,#N/A),A1+2)',
                           'B3': '=B2+$A$1', 'B4': '=B3+$A$1', 'B5': '=B4+$A$1',
                           'B6': '=B5+$A$1', 'C1': '=SUM(B2:B6)'}.items():
        sheet[address] = value
    workbook.defined_names.add(DefinedName('Result', attr_text="'Model'!$C$1"))
    source = tmp_path / 'matrix.xlsx'
    workbook.save(source)
    workbook.close()
    root = Path(studio_actions.create_project(source, tmp_path / 'project', print)['workflow'])
    _, manifest = workflow.load_workflow(root)
    manifest['mode'] = 'synthetic_fixture'
    workflow._write_manifest(root, manifest)
    _approve(root, 1)
    data = {'origin': 'native'}

    def action(key, draft=None):
        return _assert_pass(studio_actions.run_action(root, data, key, {}, draft, print))

    action('step2-index')
    _approve(root, 2)
    _assert_pass(_submit(root, _matrix(), 'Result\nModel!B4'))
    _approve(root, 3)
    prepared = action('step3-semantics')
    data['analysisPath'] = prepared['analysis']
    design = workflow.read_json(Path(prepared['design']))
    semantic = workflow.read_json(Path(design['analysis']['artifacts']['semantic_plan']['path']))
    recurrence, = {row['variable_id'] for row in semantic['source_mappings'] if 'Model!B4' in row['source_members']}
    design['object_model'] = {'objects': {recurrence: {'time_origin': 3}}}
    action('step3-submit', design)
    manifest_sha = workflow.hash_file(root / 'workflow.json')
    key = b'isolated Rust trial'
    opened = studio_design.execution_plan(root, {'action': 'open'}, manifest_sha, key)
    draft = {'fingerprint': 'isolated-fixture', 'version': 0, 'settings': opened['settings']}
    preview = studio_design.execution_plan(root, {**draft, 'action': 'preview'}, manifest_sha, key)
    assert preview['plan']['recurrences']
    studio_design.execution_plan(root, {**draft, 'action': 'confirm', 'preview': preview['preview']}, manifest_sha, key)
    _approve(root, 3)
    action('calculation-plan')

    # The existing generation CLI requires human acceptance; test only in an isolated synthetic fixture.
    boundary_status = workflow.input_boundary_status

    def fixture_boundary(path, manifest):
        status = boundary_status(path, manifest)
        if status['status'] == 'simulated_input_boundary_confirmed':
            status['status'] = 'input_boundary_confirmed'
        return status

    monkeypatch.setattr(workflow, 'input_boundary_status', fixture_boundary)
    action('step4-generate')
    _approve(root, 4)
    formal = action('step5-variations')
    formal_sha = workflow.hash_file(root / formal['artifact']['json'])
    before = (root / 'workflow.json').read_bytes()
    assert rust_trial.status(root)['status'] == 'missing'
    def forbid_python_formula(*args, **kwargs):
        pytest.fail("Formal Rust tried to render Python source instead of reading the sealed groups")

    with monkeypatch.context() as patch:
        patch.setattr("excel_to_act.steps.step4.modular_compiler.compile_formula_function", forbid_python_formula)
        result = rust_trial.run(root, print)
    assert result['status'] == 'pass', result
    assert result['reconciliation']['mismatch_count'] == 0
    assert {row['case_id']: {out['selector']: out['rust'] for out in row['outputs']}
            for row in result['reconciliation']['cases']} == {
                'saved': {'Result': 160, 'Model!B4': 32}, 'increased': {'Result': 300, 'Model!B4': 60}}
    assert all(out['excel_difference'] == out['python_difference'] == 0
               for row in result['reconciliation']['cases'] for out in row['outputs'])
    project = Path(result['trial']) / 'project'
    assert (project / 'Cargo.lock').is_file()
    revision = workflow.read_json(project / 'revision.json')
    assert revision['artifact_sha256'] == rust_trial._canonical_hash(
        {k: v for k, v in revision.items() if k != 'artifact_sha256'})
    assert all(workflow.hash_file(project / name) == digest for name, digest in revision['project_files'].items())
    schedules = workflow.read_json(project / 'schedule.json')
    assert len(schedules) == 2 and all(row['loops'] == 1 and row['bodies'] < row['members'] for row in schedules)
    assert {row['target_id'] for row in revision['outputs'].values()} == {
        out['output_id'] for out in result['reconciliation']['cases'][0]['outputs']}
    assert (root / 'workflow.json').read_bytes() == before
    assert workflow.hash_file(root / formal['artifact']['json']) == formal_sha

    standalone = project / 'requests' / '0.json'
    frozen = standalone.read_bytes()
    request = json.loads(frozen)
    equivalent = json.dumps(dict(reversed(request.items())), indent=4).replace('"inputs"', r'"\u0069nputs"') + '\n '
    assert json.loads(equivalent) == request
    reformatted = tmp_path / 'equivalent-request.json'
    reformatted.write_text(equivalent, encoding='utf-8')
    executable = next((Path(result['trial']) / 'build').glob('*/debug/excel-to-act-model' +
                                                            ('.exe' if os.name == 'nt' else '')))
    rust = subprocess.run([str(executable), str(reformatted)], capture_output=True, text=True, timeout=10, check=True)
    generation = workflow.current_revision(workflow.load_workflow(root)[1], 4)
    bundle = Path(workflow.read_json(root / generation['artifact']['json'])['bundle']['path'])
    python_output = tmp_path / 'python-equivalent-result.json'
    python = subprocess.run([sys.executable, '-E', '-B', str(bundle / 'model.py'), '--inputs', str(reformatted),
                             '--out', str(python_output)], capture_output=True, text=True, timeout=10)
    assert python.returncode == 0, python.stderr
    assert json.loads(rust.stdout)['case_id'] == 'saved'
    assert json.loads(rust.stdout)['targets'] == workflow.read_json(python_output)['targets'] == {
        'Result': 160, 'Model!B4': 32}
    assert result['run']['cases'][0]['request_sha256'] == workflow.hash_bytes(frozen)
    books = {source, Path(manifest['source']['workbook_path'])}
    for path in books:
        path.rename(path.with_suffix('.removed'))
    try:
        for i, row in enumerate(result['run']['cases']):
            request_path = project / f'requests/{i}.json'
            assert workflow.hash_file(request_path) == revision['cases'][i]['request_sha256'] == row['request_sha256']
            output = json.loads(subprocess.check_output([str(executable), str(request_path)], cwd=project))
            assert (output['case_id'], output['targets']) == (row['case_id'], row['targets'])
    finally:
        for path in books:
            path.with_suffix('.removed').rename(path)
    assert 'calculation_steps' not in workflow.read_json(bundle / 'variant_v0001.json')
    evidence = bundle / 'schedule_v0001.json.gz'
    proof = workflow.read_json(bundle / 'input_layout.json')['variable_contract']['verified_cases'][0]
    assert proof['schedule_sha256'] == workflow.hash_file(evidence)
    assert workflow.read_json(bundle / 'model_manifest.json')['files'][evidence.name] == proof['schedule_sha256']
    assert proof['schedule_version'] == 'step4.calculation_steps.v2'
    original = evidence.read_bytes()
    steps = json.loads(gzip.decompress(original))
    calls = [call for step in steps for node in step['nodes'] for _, group in node['families'] for call in group]
    assert all('group' in call and 'function_name' not in call for call in calls)
    groups = {call['address']: call['group'] for call in calls}
    assert groups['model!B4'] == groups['model!B5'] == groups['model!B6']
    assert groups['model!B3'] != groups['model!B4']  # The first iteration reads the separate scalar seed.
    try:
        for payload in (None, b'altered schedule'):
            if payload is None:
                evidence.unlink()
            else:
                evidence.write_bytes(payload)
            assert rust_trial.status(root)['status'] == 'stale'
            with pytest.raises(ValueError, match='changed|stale|hash|differ|missing'):
                rust_trial.bound_cases(root, workflow.load_workflow(root)[1], {}, 'Rust', rust_trial.bind_ontology)
    finally:
        evidence.write_bytes(original)
    changed = tmp_path / 'changed-request.json'
    next(iter(request['inputs'].values()))['values'] += 3
    changed.write_bytes(workflow.json_bytes(request))
    rejected = subprocess.run([str(executable), str(changed)], capture_output=True, text=True, timeout=10)
    assert rejected.returncode and 'an approved frozen case' in rejected.stderr
    standalone.write_bytes(reformatted.read_bytes())
    assert rust_trial.status(root)['status'] == 'stale'
    standalone.write_bytes(frozen)
    assert rust_trial.status(root)['status'] == 'pass'

    with monkeypatch.context() as patch:
        patch.setattr(rust_trial.shutil, 'which', lambda _: None)
        blocked = rust_trial.run(root, print)
        assert blocked['status'] == 'blocked' and 'cargo and rustc' in blocked['build']['message']
        assert blocked['reconciliation']['status'] == 'blocked'

    bind = rust_trial.bind_ontology
    with monkeypatch.context() as patch:
        def unsupported(*args, **kwargs):
            return {**bind(*args, **kwargs), 'model!B2': ('binary', '^', ('literal', 2), ('literal', 3))}

        patch.setattr(rust_trial, 'bind_ontology', unsupported)
        blocked = rust_trial.run(root, print)
        assert blocked['status'] == 'blocked' and 'model!B2: unsupported Rust operation ^' in blocked['build']['message']

    with monkeypatch.context() as patch:
        patch.setenv('RUSTFLAGS', '--excel-to-act-test-compile-failure')
        failed = rust_trial.run(root, print)
        assert failed['build']['status'] == 'fail' and 'exited with code' in failed['build']['message']
        assert failed['status'] == 'fail' and failed['reconciliation']['status'] == 'blocked'

    process = rust_trial._process
    with monkeypatch.context() as patch:
        def broken_request(command, *args, **kwargs):
            if Path(command[0]).stem == 'excel-to-act-model':
                command = [*command, 'unexpected second argument']
            return process(command, *args, **kwargs)

        patch.setattr(rust_trial, '_process', broken_request)
        failed = rust_trial.run(root, print)
        assert failed['build']['status'] == 'pass' and failed['run']['status'] == 'fail'
        assert failed['status'] == 'fail' and failed['reconciliation']['status'] == 'blocked'
        assert failed['run']['cases'][0]['case_id'] == 'saved'
        assert 'Usage: excel-to-act-model' in failed['run']['message']

    with monkeypatch.context() as patch:
        def mismatch(command, *args, **kwargs):
            result = process(command, *args, **kwargs)
            if Path(command[0]).stem == 'excel-to-act-model':
                result = json.loads(result)
                result['targets']['Result'] += 1
                return json.dumps(result)
            return result

        patch.setattr(rust_trial, '_process', mismatch)
        failed = rust_trial.run(root, print)
        assert failed['status'] == 'fail' and failed['reconciliation']['mismatch_count'] == 2
        repeat = workflow.read_json(Path(failed['trial']) / 'project' / 'revision.json')
        assert repeat['project_files'] == revision['project_files']
        assert repeat['artifact_sha256'] == revision['artifact_sha256']
        for case in failed['reconciliation']['cases']:
            row = next(out for out in case['outputs'] if out['selector'] == 'Result')
            assert row['excel_difference'] == row['python_difference'] == 1
            assert row['excel_status'] == row['python_status'] == 'fail'

    playwright = pytest.importorskip('playwright.sync_api')
    with reconciliation_server(tmp_path) as server, playwright.sync_playwright() as pw:
        chrome = Path('C:/Program Files/Google/Chrome/Application/chrome.exe')
        executable = chrome if sys.platform == 'win32' and chrome.exists() else Path(pw.chromium.executable_path)
        if not executable.is_file():
            pytest.skip('Chrome or Chromium required')
        browser = pw.chromium.launch(executable_path=executable)
        context = browser.new_context(viewport={'width': 1920, 'height': 1080},
                                      http_credentials={'username': 'studio', 'password': server.password})
        context.add_init_script("localStorage.setItem('excel-to-act.studio.preferences', JSON.stringify({locale: 'en'}));")
        page = context.new_page()
        url = f'http://127.0.0.1:{server.server_port}/?project=project&stage=4&view=rust'
        page.goto(url)
        panel = page.locator('[data-pane="rust"]')
        playwright.expect(panel.get_by_role('status')).to_have_text('Fail')
        playwright.expect(panel.get_by_text('1 · Fail', exact=True)).to_have_count(4)
        panel.get_by_role('button', name='Build, run and compare').click()
        playwright.expect(panel.get_by_role('status')).to_have_text('Pass', timeout=60_000)
        playwright.expect(panel.get_by_text('0 · Pass', exact=True)).to_have_count(8)
        latest = root / 'rust' / 'latest.json'
        previous = workflow.read_json(latest)['trial']
        started, release = Event(), Event()

        def hold_cargo(command, *args, **kwargs):
            if Path(command[0]).stem == 'cargo' and command[1] == 'build':
                started.set()
                assert release.wait(15)
            return process(command, *args, **kwargs)

        options = page.locator('#chat-options > summary')
        display = page.locator('#artifact-select')
        live_job = page.locator('#live-job')
        run_button = panel.get_by_role('button', name='Build, run and compare')
        with monkeypatch.context() as patch:
            patch.setattr(rust_trial, '_process', hold_cargo)
            patch.setenv('RUSTFLAGS', '--excel-to-act-test-compile-failure')
            run_button.click()
            try:
                playwright.expect(live_job).to_be_visible()
                assert started.wait(10)
                options.click()
                display.select_option('report', timeout=5000)
                playwright.expect(panel).to_be_hidden()
            finally:
                release.set()
            playwright.expect(live_job).to_be_hidden(timeout=60_000)
        current = workflow.read_json(latest)['trial']
        assert current != previous
        options.click()
        display.select_option('rust')
        playwright.expect(panel.get_by_role('status')).to_have_text('Fail')
        playwright.expect(panel.locator('code')).to_contain_text(current)
        playwright.expect(run_button).to_be_enabled()
        started.clear()
        release.clear()
        with monkeypatch.context() as patch:
            patch.setattr(rust_trial, '_process', hold_cargo)
            run_button.click()
            try:
                assert started.wait(10)
                page.reload()
                playwright.expect(panel.get_by_role('status')).to_have_text('Running')
            finally:
                release.set()
            playwright.expect(panel.get_by_role('status')).to_have_text('Pass', timeout=60_000)
        playwright.expect(page).to_have_url(url)
        refreshed = workflow.read_json(latest)['trial']
        assert refreshed != current
        playwright.expect(panel.locator('code')).to_contain_text(refreshed)
        playwright.expect(run_button).to_be_enabled()
        playwright.expect(panel.get_by_text('0 · Pass', exact=True)).to_have_count(8)
        examined = workflow.read_json(root / formal['artifact']['json'])['cases'][0]['native_oracle']
        native = Path(examined['path'])
        original_native = native.read_bytes()
        options.click()
        display.select_option('report')
        playwright.expect(panel).to_be_hidden()
        try:
            native.write_bytes(original_native + b' ')
            options.click()
            with page.expect_request(lambda request: request.url.endswith('/api/rust-trial'), timeout=5000):
                display.select_option('rust')
            playwright.expect(panel.get_by_role('status')).to_contain_text('Stale')
            playwright.expect(panel.get_by_text('0 · Pass', exact=True)).to_have_count(0)
        finally:
            native.write_bytes(original_native)
        completed = latest.read_bytes()
        latest.write_bytes(workflow.json_bytes({'status': 'running'}))
        page.reload()
        playwright.expect(panel.get_by_role('status')).to_contain_text('Interrupted')
        playwright.expect(panel.get_by_role('button', name='Build, run and compare')).to_be_enabled()
        latest.write_bytes(completed)
        browser.close()
    assert rust_trial.status(root)['status'] == 'pass'
    assert (root / 'workflow.json').read_bytes() == before
