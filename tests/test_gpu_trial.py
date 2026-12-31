"""Exercise the CUDA trial with a frozen, isolated, independently reconciled model."""

import json
import os
from pathlib import Path
import subprocess
import sys
from threading import Event
from types import SimpleNamespace

import pytest
from openpyxl import Workbook
from openpyxl.workbook.defined_name import DefinedName

from excel_to_act.steps import conversion_workflow as workflow
from excel_to_act.steps.step3.calculation import CellRange
from excel_to_act.steps.step4 import gpu_program
from excel_to_act.steps.step5 import gpu_trial, rust_trial
from excel_to_act.views import studio_actions, studio_design
from studio_reconciliation_fixture import create_fixture
from test_studio_live import reconciliation_client, reconciliation_server, request_body
from test_studio_matrix_native import _approve, _assert_pass, _matrix, _submit


def test_gpu_lowering_limits_operations_and_lanes():
    ref = ('reference', CellRange('Model', 1, 1, 1, 1))
    tree = ('binary', '+', ('binary', '*', ref, ref), ('literal', 1))
    kernel, reads = gpu_program._cuda_source(tree)
    assert '__dadd_rn(__dmul_rn(x0, x0), 1.0)' in kernel
    assert reads == ('model!A1',)
    with pytest.raises(ValueError, match='unsupported CUDA operation /'):
        gpu_program._cuda_source(('binary', '/', ref, ('literal', 0)))
    with pytest.raises(ValueError, match='finite binary64'):
        gpu_program._cuda_source(('binary', '+', ref, ('literal', True)))
    plan = {'partitions': [{'id': 'scenario', 'device': 'gpu', 'objects': ['state']}],
            'recurrences': [{'partition': 'scenario', 'objects': ['state']}]}
    with pytest.raises(ValueError, match='ordered recurrence must use a CPU partition'):
        gpu_program.lower(plan, {}, [{}, {}], {})


@pytest.mark.parametrize("fault", [None, "physical_read", "observable_order"])
def test_gpu_v6a_order_consumes_shared_formula_constraints(fault):
    from excel_to_act.steps.step3.execution_design import validate_execution_plan
    from excel_to_act.steps.step4.execution_plan import formal_execution_constraints

    a, b = [("reference", CellRange("M", 1, col, 1, col)) for col in (1, 2)]
    left, right = "m!B1", "m!C1"
    programs = {left: ("binary", "+", a, ("literal", 1)),
                right: ("binary", "*", a, ("literal", 2))}
    if fault == "physical_read":
        programs[right] = ("binary", "*", b, ("literal", 2))
    elif fault == "observable_order":
        programs[left] = ("call", "IF", [a, ("literal", 1), ("literal", 0)])
        programs[right] = ("binary", "/", a, ("literal", 1))
    cells = [{"address": address, "variable_id": owner, "indices": [], "role": "ordinary_formula"}
             for address, owner in ((left, "left"), (right, "right"))]
    targets = {"Left": ("left", []), "Right": ("right", [])}
    compiled = {"formula_members": {
        cell["address"]: {"formula": programs[cell["address"]], "source_family_id": cell["variable_id"],
                          "reference_bindings": {}, "named_bindings": {}} for cell in cells},
        "calculation_steps": [{"loop_axis": None, "nodes": [{"families": [
            (cell["variable_id"], [cell]) for cell in cells]}]}]}
    proof = formal_execution_constraints({"kind": "exact_case"}, {}, {}, compiled, cells, targets)
    context = {"objects": {key: {"prerequisites": [], "review": []} for key in ("left", "right")},
               "inputs": ["input"], "outputs": {"Left": ["left"], "Right": ["right"]},
               "declared_recurrences": [], "schedule_issues": [], "review": [], "dependency_basis": "static"}
    plan = validate_execution_plan(context, {"order": ["right", "left"], "partitions": [
        {"id": "device", "device": "gpu", "objects": ["right", "left"]}]})
    layout = {"raw_bindings": [], "target_bindings": {"Left": "left", "Right": "right"},
              "variable_shapes": {"left": [], "right": []}}
    cases = [{"id": str(value), "metadata": {"formula_cells": cells, "fixed_raw_bindings": []},
              "trace": {"cells": [{"role": "source_value", "address": "M!A1", "value": value}],
                        "edges": []},
              "raw_request": {"input_overrides": []}, "execution_constraints": proof} for value in (1, 2)]

    if fault:
        expected = "shared physical dependency" if fault == "physical_read" else "observable barrier"
        with pytest.raises(ValueError, match=expected):
            gpu_program.lower(plan, layout, cases, programs)
        return
    steps, _, _ = gpu_program.lower(plan, layout, cases, programs)
    lowered = [{"partition": part, "address": address} for part, address, _ in steps]
    assert proof["schedule"]["ordered_members"] == [left, right]
    assert [item["address"] for item in lowered] == [right, left]
    assert gpu_trial._constraint_order(cases, lowered)["relationship"] == {
        "1": "compatible_v6a", "2": "compatible_v6a"}


def test_gpu_device_requires_available_nvidia_cuda(monkeypatch):
    cuda = SimpleNamespace(jiterator=None, is_available=lambda: False)
    monkeypatch.setitem(sys.modules, 'torch', SimpleNamespace(version=SimpleNamespace(cuda='13.0'), cuda=cuda))
    monkeypatch.setitem(sys.modules, 'torch.cuda', cuda)
    with pytest.raises(ValueError, match='No supported NVIDIA CUDA device'):
        gpu_program.cuda_device()


def test_gpu_sumproduct_lowers_ordered_fp64_and_counts_distinct_coordinates():
    def ref(row, column, last_row, last_column):
        return ('reference', CellRange('Model', row, column, last_row, last_column))

    first, second = ref(1, 1, 2, 2), ref(1, 5, 2, 6)
    code, reads = gpu_program._cuda_source(('call', 'SUMPRODUCT', (first, second)))
    assert reads == ('model!A1', 'model!B1', 'model!A2', 'model!B2',
                     'model!E1', 'model!F1', 'model!E2', 'model!F2')
    assert ('__dadd_rn(__dadd_rn(__dadd_rn(__dadd_rn(0.0, __dmul_rn(x0, x4)), '
            '__dmul_rn(x1, x5)), __dmul_rn(x2, x6)), __dmul_rn(x3, x7))') in code
    _, reads = gpu_program._cuda_source(('call', 'SUMPRODUCT', (ref(1, 1, 8, 1), ref(1, 1, 8, 1))))
    assert len(reads) == 8
    for args in ((first, ref(1, 5, 4, 5)), (first, ('literal', 2))):
        with pytest.raises(ValueError, match='equally shaped direct rectangles'):
            gpu_program._cuda_source(('call', 'SUMPRODUCT', args))
    for args in ((ref(1, 1, 9, 1), ref(1, 1, 9, 1)), (ref(1, 1, 5, 1), ref(1, 2, 5, 2))):
        with pytest.raises(ValueError, match='one to eight scalar read coordinates'):
            gpu_program._cuda_source(('call', 'SUMPRODUCT', args))


def test_gpu_multi_array_sumproduct_lowers_six_and_eight_distinct_reads():
    arrays = tuple(('reference', CellRange('Model', 1, col, 1, col + 1)) for col in (1, 3, 5, 7, 9))
    for count in (3, 4):
        kernel, reads = gpu_program._cuda_source(('call', 'SUMPRODUCT', arrays[:count]))
        assert len(reads) == count * 2
        assert '__dmul_rn(__dmul_rn(x0, x2), x4)' in kernel
        assert '__dmul_rn(__dmul_rn(x1, x3), x5)' in kernel
    with pytest.raises(ValueError, match='equally shaped direct rectangles'):
        gpu_program._cuda_source(('call', 'SUMPRODUCT', (*arrays[:2], ('reference', CellRange('Model', 1, 5, 2, 5)))))
    with pytest.raises(ValueError, match='one to eight scalar read coordinates'):
        gpu_program._cuda_source(('call', 'SUMPRODUCT', arrays))


def test_studio_gpu_route_is_project_bound_and_tracks_active_job(tmp_path, monkeypatch):
    root, *_ = create_fixture(tmp_path / 'project', with_ontology=True)
    started, release = Event(), Event()

    def trial(path, log, *, expected_manifest, fallback):
        assert path == root
        assert expected_manifest == workflow.hash_file(root / 'workflow.json')
        assert fallback is True
        started.set()
        assert release.wait(10)
        return {'status': 'fallback'}

    monkeypatch.setattr(gpu_trial, 'run', trial)
    with reconciliation_server(tmp_path) as server:
        fetch, data = reconciliation_client(server)

        def request(action, **payload):
            body = request_body(data, action=action)
            body.update(payload)
            return fetch('/api/gpu-trial', body)

        assert request('open', manifest='stale')[0] == 400
        assert request('run', fallback='true')[0] == 400
        code, _, body = request('run', fallback=True)
        assert code == 200, body
        job_id = json.loads(body)['id']
        try:
            assert started.wait(5)
            assert json.loads(request('open')[2])['status'] == 'running'
            assert json.loads(fetch(f'/api/job?id={job_id}')[2])['status'] == 'running'
        finally:
            release.set()


@pytest.mark.parametrize(('initial', 'switched'), [('gpu', 'rust'), ('rust', 'gpu')])
def test_studio_backend_trial_reenables_visible_pane_in_chromium(tmp_path, monkeypatch, initial, switched):
    playwright = pytest.importorskip('playwright.sync_api')
    root, *_ = create_fixture(tmp_path / 'project', with_ontology=True)
    started, release = Event(), Event()

    def trial(path, log, *, expected_manifest, fallback=False):
        assert path == root
        assert expected_manifest == workflow.hash_file(root / 'workflow.json')
        assert fallback == (initial == 'gpu')
        started.set()
        assert release.wait(15)
        return {'status': 'fallback' if fallback else 'pass'}

    monkeypatch.setattr(gpu_trial if initial == 'gpu' else rust_trial, 'run', trial)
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
        opened = []

        def record_open(request):
            if request.url.endswith(('/api/gpu-trial', '/api/rust-trial')) and request.post_data_json['action'] == 'open':
                opened.append(request.url.rsplit('/', 1)[1])

        page.on('request', record_open)
        page.goto(f'http://127.0.0.1:{server.server_port}/?project=project&stage=4&view={initial}')
        initial_panel = page.locator(f'[data-pane="{initial}"]')
        initial_button = 'Run approved Python CPU fallback' if initial == 'gpu' else 'Build, run and compare'
        initial_panel.get_by_role('button', name=initial_button).click()
        live_job = page.locator('#live-job')
        target = page.locator(f'[data-pane="{switched}"]')
        buttons = target.locator('[data-backend-run]')
        button_count = 2 if switched == 'gpu' else 1
        try:
            assert started.wait(5)
            playwright.expect(live_job).to_be_visible()
            page.locator('#chat-options > summary').click()
            page.locator('#artifact-select').select_option(switched)
            playwright.expect(target.get_by_role('status')).to_have_text('Pending')
            for index in range(button_count):
                playwright.expect(buttons.nth(index)).to_be_disabled()
            assert opened == [f'{initial}-trial', f'{switched}-trial']
        finally:
            release.set()
        playwright.expect(live_job).to_be_hidden()
        playwright.expect(page.locator('#project-select')).to_be_enabled()
        playwright.expect(target).to_be_visible()
        for index in range(button_count):
            playwright.expect(buttons.nth(index)).to_be_enabled()
        assert opened == [f'{initial}-trial', f'{switched}-trial', f'{switched}-trial']
        browser.close()


@pytest.fixture
def approved_gpu_fixture(tmp_path, monkeypatch, request):
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = 'Model'
    for address, value in {'A1': 10, 'A2': 2, 'B1': '=A1*1.25', 'C1': '=B1*A2+1.125',
                           'B3': '=C1+A1', 'B4': '=B3+$A$1', 'B5': '=B4+$A$1', 'D1': '=SUM(B3:B5)'}.items():
        sheet[address] = value
    product = {'sumproduct': '=SUMPRODUCT(A1:B2,E1:F2)',
               'sumproduct-three': '=SUMPRODUCT(A1:B1,E1:F1,E2:F2)',
               'sumproduct-single': '=SUMPRODUCT(B1:B1,E1:E1,F1:F1)',
               'sumproduct-matrix': '=SUMPRODUCT(A1:B2,A1:B2,E1:F2)'}.get(getattr(request, 'param', None))
    if product:
        for address, value in {'B2': 5, 'E1': 2, 'F1': 4, 'E2': -3, 'F2': 0.25,
                               'C1': product}.items():
            sheet[address] = value
    workbook.defined_names.add(DefinedName('Result', attr_text="'Model'!$D$1"))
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
    _assert_pass(_submit(root, _matrix(), 'Result\nModel!B5'))
    _approve(root, 3)
    prepared = action('step3-semantics')
    data['analysisPath'] = prepared['analysis']
    design = workflow.read_json(Path(prepared['design']))
    semantic = workflow.read_json(Path(design['analysis']['artifacts']['semantic_plan']['path']))
    objects = {address: row['variable_id'] for row in semantic['source_mappings'] for address in row['source_members']}
    design['object_model'] = {'objects': {objects['Model!B5']: {'time_origin': 4}}}
    action('step3-submit', design)
    manifest_sha = workflow.hash_file(root / 'workflow.json')
    key = b'isolated GPU trial'
    opened = studio_design.execution_plan(root, {'action': 'open'}, manifest_sha, key)
    order = opened['settings']['order']
    lead, cuda = objects['Model!B1'], objects['Model!C1']
    assert lead != cuda and order[:2] == [lead, cuda]
    settings = {'order': order, 'partitions': [
        {'id': 'seed', 'device': 'cpu', 'objects': [lead]},
        {'id': 'scenario', 'device': 'gpu', 'objects': [cuda]},
        {'id': 'recurrence', 'device': 'cpu', 'objects': order[2:]},
    ]}
    draft = {'fingerprint': 'isolated-fixture', 'version': 0, 'settings': settings}
    preview = studio_design.execution_plan(root, {**draft, 'action': 'preview'}, manifest_sha, key)
    assert preview['plan']['recurrences'] and len(preview['plan']['cross_partition_dependencies']) == 2
    studio_design.execution_plan(root, {**draft, 'action': 'confirm', 'preview': preview['preview']}, manifest_sha, key)
    _approve(root, 3)
    action('calculation-plan')
    boundary_status = workflow.input_boundary_status

    def fixture_boundary(path, current):
        status = boundary_status(path, current)
        if status['status'] == 'simulated_input_boundary_confirmed':
            status['status'] = 'input_boundary_confirmed'
        return status

    # Exercise the hardware only with isolated synthetic approvals.
    monkeypatch.setattr(workflow, 'input_boundary_status', fixture_boundary)
    action('step4-generate')
    _approve(root, 4)
    formal = action('step5-variations')
    return root, formal


@pytest.mark.skipif(os.environ.get("EXCEL_TO_ACT_TEST_NATIVE") != "1",
                    reason="Set EXCEL_TO_ACT_TEST_NATIVE=1 on Windows with Microsoft Excel")
def test_formal_exact_case_constraints_gate_existing_trial(tmp_path, approved_gpu_fixture):
    from excel_to_act.steps.step5 import exact_case_trial

    root, _ = approved_gpu_fixture
    manifest = workflow.load_workflow(root)[1]
    plan, layout, cases, programs, model, bundle, _ = exact_case_trial.bound_cases(
        root, manifest, {}, "CUDA", gpu_trial.bind_ontology)
    assert len(cases) == 2
    assert model["execution_constraints"]["candidate_ids"] == ["reorder", "reuse", "terminate"]
    assert len({case["execution_constraints_sha256"] for case in cases}) == 2
    steps, inputs, outputs = gpu_program.lower(plan, layout, cases, programs)
    assert steps and len(inputs) == len(outputs) == 2
    changed = dict(programs)
    changed[next(iter(changed))] = ("literal", 999)
    with pytest.raises(ValueError, match="execution constraints differ"):
        exact_case_trial._execution_constraints(model, bundle, {}, cases, changed, layout)

    request = json.loads(cases[0]["request"])
    first = next(iter(request["inputs"].values()))
    first["values"] += 1
    third = tmp_path / "unapproved.json"
    third.write_bytes(workflow.json_bytes(request))
    result = subprocess.run([sys.executable, "-E", "-B", "-S", str(bundle / "model.py"), "--inputs",
                             str(third), "--out", str(tmp_path / "unapproved-result.json")],
                            capture_output=True, text=True)
    assert result.returncode and "approved" in result.stderr


@pytest.mark.parametrize(('approved_gpu_fixture', 'reads', 'expected'), [
    ('sumproduct', 8, {'saved': (255.75, 95.25), 'increased': (390.75, 145.25)}),
    ('sumproduct-three', 6, {'saved': (-82.5, -17.5), 'increased': (-123.75, -26.25)}),
    ('sumproduct-single', 3, {'saved': (360, 130), 'increased': (540, 195)}),
    ('sumproduct-matrix', 8, {'saved': (2517.75, 849.25), 'increased': (5641.5, 1895.5)}),
], indirect=['approved_gpu_fixture'])
@pytest.mark.skipif(os.environ.get('EXCEL_TO_ACT_TEST_GPU') != '1',
                    reason='Set EXCEL_TO_ACT_TEST_GPU=1 on Windows with Microsoft Excel and CUDA PyTorch')
def test_gpu_sumproduct_against_approved_python_and_excel(approved_gpu_fixture, reads, expected, tmp_path, monkeypatch):
    root, formal = approved_gpu_fixture
    before = (root / 'workflow.json').read_bytes()
    summary = root / formal['artifact']['json']
    summary_hash = workflow.hash_file(summary)
    result = gpu_trial.run(root, print)
    assert result['status'] == 'pass', result
    assert result['run']['backend'] == 'cuda' and result['reconciliation']['mismatch_count'] == 0
    assert {part['id']: part['actual'] for part in result['run']['partitions']} == {
        'seed': 'cpu', 'scenario': 'cuda', 'recurrence': 'cpu'}
    assert result['run']['timing']['kernel_count'] == 1
    assert result['run']['timing']['host_to_device_bytes'] == 2 * reads * 8
    assert result['run']['timing']['device_to_host_bytes'] == 16
    assert {case['case_id']: {row['selector']: row['actual'] for row in case['outputs']}
            for case in result['reconciliation']['cases']} == {
                case: dict(zip(('Result', 'Model!B5'), values, strict=True)) for case, values in expected.items()}
    saved = workflow.read_json(summary)['cases'][0]
    comparison_file = Path(saved['validation']['path'])
    request = workflow.read_json(comparison_file.parent / 'input_request.json')
    next(iter(request['inputs'].values()))['values'] = 22
    third = tmp_path / 'unsigned-request.json'
    third.write_bytes(workflow.json_bytes(request))
    revision = workflow.current_revision(workflow.load_workflow(root)[1], 4)
    bundle = Path(workflow.read_json(root / revision['artifact']['json'])['bundle']['path'])
    rejected = subprocess.run([sys.executable, '-E', '-B', str(bundle / 'model.py'), '--inputs', str(third),
                               '--out', str(tmp_path / 'unexpected-result.json')], capture_output=True, text=True)
    assert rejected.returncode and 'approved' in rejected.stderr and not (tmp_path / 'unexpected-result.json').exists()

    def unavailable():
        raise ValueError('No supported NVIDIA CUDA device is available.')

    with monkeypatch.context() as patch:
        patch.setattr(gpu_program, 'cuda_device', unavailable)
        fallback = gpu_trial.run(root, print, fallback=True)
    assert fallback['status'] == 'fallback' and fallback['run']['backend'] == 'cpu'
    assert fallback['reconciliation']['mismatch_count'] == 0
    assert (root / 'workflow.json').read_bytes() == before
    assert workflow.hash_file(summary) == summary_hash


@pytest.mark.skipif(os.environ.get('EXCEL_TO_ACT_TEST_GPU') != '1',
                    reason='Set EXCEL_TO_ACT_TEST_GPU=1 on Windows with Microsoft Excel and CUDA PyTorch')
def test_gpu_trial_with_real_excel_cuda_and_studio(approved_gpu_fixture, tmp_path, monkeypatch):
    root, formal = approved_gpu_fixture
    before = (root / 'workflow.json').read_bytes()
    assert gpu_trial.status(root)['status'] == 'missing'
    result = gpu_trial.run(root, print)
    assert result['status'] == 'pass', result
    assert result['run']['backend'] == 'cuda'
    assert {part['id']: part['actual'] for part in result['run']['partitions']} == {
        'seed': 'cpu', 'scenario': 'cuda', 'recurrence': 'cpu'}
    assert result['run']['timing']['kernel_count'] == 1
    assert result['run']['timing']['host_to_device_bytes'] == 32
    assert result['run']['timing']['device_to_host_bytes'] == 16
    assert [step['address'] for step in result['run']['order']] == [f'model!{address}' for address in (
        'B1', 'C1', 'B3', 'B4', 'B5', 'D1')]
    trial_choice = workflow.read_json(Path(result["trial"]) / "revision.json")["execution_constraints"]
    assert trial_choice["order"]["lowered_order"] == result["run"]["order"]
    assert set(trial_choice["order"]["relationship"]) == {"saved", "increased"}
    assert result['reconciliation']['mismatch_count'] == 0
    assert {case['case_id']: {row['selector']: row['actual'] for row in case['outputs']}
            for case in result['reconciliation']['cases']} == {
                'saved': {'Result': 138.375, 'Model!B5': 56.125},
                'increased': {'Result': 205.875, 'Model!B5': 83.625}}
    assert all(len(case['cells']) == 6 for case in result['reconciliation']['cases'])
    receipt = Path(workflow.read_json(root / formal['artifact']['json'])['cases'][0]['native_oracle']['path'])
    original = receipt.read_bytes()
    try:
        receipt.write_bytes(original + b' ')
        assert gpu_trial.status(root)['status'] == 'stale'
    finally:
        receipt.write_bytes(original)
    assert gpu_trial.status(root)['status'] == 'pass'
    kernel_file = Path(result['trial']) / 'kernels.json'
    original = kernel_file.read_bytes()
    try:
        kernel_file.write_bytes(original + b' ')
        assert gpu_trial.status(root)['status'] == 'stale'
    finally:
        kernel_file.write_bytes(original)

    bind = gpu_trial.bind_ontology

    def changed_program(*args, **kwargs):
        programs = bind(*args, **kwargs)
        original = programs['model!C1']
        return {**programs, 'model!C1': ('binary', '/', original, ('literal', 2))}

    def forbidden_dispatch(*args, **kwargs):
        pytest.fail("A changed program must be rejected before CUDA lowering or device dispatch")

    with monkeypatch.context() as patch:
        patch.setattr(gpu_trial, 'bind_ontology', changed_program)
        patch.setattr(gpu_program, 'lower', forbidden_dispatch)
        patch.setattr(gpu_program, 'cuda_device', forbidden_dispatch)
        blocked = gpu_trial.run(root, print)
        assert blocked['status'] == 'blocked'
        assert 'execution constraints differ from the bound formula, order or targets' in blocked['build']['message']
        assert blocked['run']['status'] == 'blocked'
        assert not (Path(blocked['trial']) / 'kernels.json').exists()

    execute = gpu_program.execute

    def mismatching(*args, **kwargs):
        outputs, timing = execute(*args, **kwargs)
        outputs[0]['cells']['model!C1'] += 1.0
        return outputs, timing

    with monkeypatch.context() as patch:
        patch.setattr(gpu_program, 'execute', mismatching)
        failed = gpu_trial.run(root, print)
        assert failed['status'] == 'fail' and failed['run']['backend'] == 'cuda'
        assert failed['reconciliation']['mismatch_count'] == 1
        mismatch = next(row for row in failed['reconciliation']['cases'][0]['cells'] if row['address'] == 'model!C1')
        assert mismatch['excel_difference'] == mismatch['python_difference'] == 1.0

    def unavailable():
        raise ValueError('No supported CUDA device is available.')

    with monkeypatch.context() as patch:
        patch.setattr(gpu_program, 'cuda_device', unavailable)
        blocked = gpu_trial.run(root, print)
        assert blocked['status'] == 'blocked' and 'CUDA device' in blocked['build']['message']
        assert blocked['reconciliation']['status'] == 'blocked'
        fallback = gpu_trial.run(root, print, fallback=True)
        assert fallback['status'] == 'fallback', fallback
        assert fallback['run']['backend'] == 'cpu'
        assert fallback['reconciliation']['mismatch_count'] == 0

    playwright = pytest.importorskip('playwright.sync_api')
    with reconciliation_server(tmp_path) as server, playwright.sync_playwright() as pw:
        chrome = Path('C:/Program Files/Google/Chrome/Application/chrome.exe')
        executable = chrome if sys.platform == 'win32' and chrome.exists() else Path(pw.chromium.executable_path)
        if not executable.is_file():
            pytest.skip('Chrome or Chromium required')
        browser = pw.chromium.launch(executable_path=executable)
        context = browser.new_context(http_credentials={'username': 'studio', 'password': server.password})
        context.add_init_script("localStorage.setItem('excel-to-act.studio.preferences', JSON.stringify({locale: 'en'}));")
        page = context.new_page()
        page.goto(f'http://127.0.0.1:{server.server_port}/?project=project&stage=4&view=gpu')
        panel = page.locator('[data-pane="gpu"]')
        playwright.expect(panel.get_by_role('status')).to_have_text('CPU fallback')
        panel.get_by_role('button', name='Run CUDA trial').click()
        playwright.expect(panel.get_by_role('status')).to_have_text('Pass', timeout=60_000)
        playwright.expect(panel.get_by_text('scenario · GPU → CUDA', exact=False)).to_have_count(1)
        playwright.expect(panel.get_by_text('0 · Pass', exact=True)).to_have_count(8)
        browser.close()
    assert (root / 'workflow.json').read_bytes() == before
