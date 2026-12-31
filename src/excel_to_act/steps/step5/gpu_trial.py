"""Run and compare the V6c trial without changing workflow approvals or delivery."""

import platform
from pathlib import Path
import subprocess
import sys
from tempfile import TemporaryDirectory
from time import perf_counter

from excel_to_act.steps import conversion_workflow as workflow
from excel_to_act.steps.step4 import gpu_program
from excel_to_act.steps.step4.modular_bundle import _canonical_hash
from excel_to_act.steps.step4.modular_compiler import bind_ontology
from excel_to_act.steps.step5 import workflow as comparison
from excel_to_act.steps.step5.exact_case_trial import (
    _EVIDENCE_ERRORS, _difference, _version, _write,
    bound_cases, trial_status, verified_receipts, write_evidence,
)

_SCHEMA = 'excel_to_act.gpu_trial.v1'


def _compare(cases, outputs, verified, targets, tolerances):
    absolute, relative = tolerances['absolute'], tolerances['relative']
    rows = []

    def row(value, excel, python):
        return {'actual': value, 'excel': excel, 'python': python,
                'excel_difference': _difference(value, excel), 'python_difference': _difference(value, python),
                'excel_status': 'pass' if comparison._matches(value, excel, absolute, relative) else 'fail',
                'python_status': 'pass' if comparison._matches(value, python, absolute, relative) else 'fail'}

    for case, actual in zip(cases, outputs, strict=True):
        record = verified[case['id']]
        python = workflow.read_json(Path(record['model_result']['path']))
        oracle = workflow.read_json(Path(record['native_oracle']['path']))
        native_cells, _ = comparison._oracle_range_cells(oracle)
        expected_cells = {comparison._address_key(address): value for address, value in python['cells'].items()}
        cells = {comparison._address_key(address): value for address, value in actual['cells'].items()}
        if (actual['case_id'] != case['id'] or cells.keys() != expected_cells.keys()
                or len(cells) != len(actual['cells']) or actual['targets'].keys() != targets.keys()):
            raise ValueError(f'{case["id"]}: trial did not return the exact approved case and output coverage.')
        excel, _, _ = comparison._compare_named_targets(
            set(targets), actual['targets'], oracle['named_targets'], targets, absolute, relative)
        cell_rows = [{'address': address, **row(cells[address], native_cells[address]['value'], value)}
                     for address, value in expected_cells.items()]
        target_rows = []
        for selector, spec in targets.items():
            target = row(actual['targets'][selector], excel[selector]['excel'], python['targets'][selector])
            target['excel_status'] = 'pass' if excel[selector]['matched'] else 'fail'
            target_rows.append({'selector': selector, 'output_id': spec['target_id'], **target})
        rows.append({'case_id': case['id'], 'request_sha256': case['request_sha256'],
                     'python_result': record['model_result'], 'native_oracle': record['native_oracle'],
                     'cells': cell_rows, 'outputs': target_rows})
    mismatches = sum(value['excel_status'] == 'fail' or value['python_status'] == 'fail'
                     for case in rows for value in case['cells'] + case['outputs'])
    return {'status': 'fail' if mismatches else 'pass', 'tolerances': tolerances,
            'mismatch_count': mismatches, 'cases': rows}


def _run_cpu(bundle, model, cases):
    start = perf_counter()
    outputs = []
    with TemporaryDirectory(prefix='gpu-trial-cpu-') as temp:
        path = Path(temp)
        copied = path / 'bundle'
        comparison._copy_bundle_files(bundle, model['bundle']['files'], copied)
        for case in cases:
            request, result = path / 'request.json', path / 'result.json'
            request.write_bytes(case['request'])
            result.unlink(missing_ok=True)
            try:
                invocation = subprocess.run([sys.executable, '-E', '-B', '-S', str(copied / 'model.py'),
                                             '--inputs', str(request), '--out', str(result)],
                                            cwd=copied, capture_output=True, text=True,
                                            encoding='utf-8', errors='replace', timeout=180)
            except subprocess.TimeoutExpired as exc:
                raise ValueError(f'{case["id"]}: the approved Python fallback timed out.') from exc
            if invocation.returncode:
                raise ValueError(f'{case["id"]}: the approved Python fallback failed. {invocation.stderr[-1500:]}')
            output = workflow.read_json(result)
            if output['status'] != 'pass':
                raise ValueError(f'{case["id"]}: the approved Python fallback did not produce a result.')
            outputs.append({'case_id': case['id'], 'targets': output['targets'], 'cells': output['cells']})
    return outputs, {'end_to_end_seconds': perf_counter() - start, 'kernel_count': 0}


def _constraint_order(cases, lowered_order):
    addresses = [step["address"] for step in lowered_order]
    return {"lowered_order": lowered_order, "relationship": {
        case["id"]: ("grouped_order" if addresses == case["execution_constraints"]["schedule"]["ordered_members"]
                     else "compatible_v6a") for case in cases}}


def run(root, log, *, expected_manifest=None, fallback=False):
    root, manifest = workflow.load_workflow(root)
    if expected_manifest and workflow.hash_file(root / workflow.MANIFEST_NAME) != expected_manifest:
        raise ValueError('The workflow changed before the GPU trial started. Refresh Studio.')
    path = root / 'gpu'
    trial = comparison._reserve_evidence_dir(path, 'trial-')
    latest = path / 'latest.json'
    _write(latest, {'status': 'running'})
    files = {}
    version = _version(manifest, reconcile=True)
    build = {'status': 'blocked'}
    execution = {'status': 'blocked', 'backend': None, 'partitions': [], 'cases': []}
    reconcile = {'status': 'blocked', 'cases': []}
    observed = {}
    try:
        log('Checking the approved plan, frozen scenarios and Python and native Excel receipts.')
        plan, layout, cases, programs, model, bundle, targets = bound_cases(root, manifest, files, 'CUDA', bind_ontology)
        execution['partitions'] = [{**part, 'actual': None} for part in plan['partitions']]
        verified, tolerances = verified_receipts(root, manifest, files, model, bundle, layout, cases)
        build['toolchain'] = {'python': platform.python_version(), 'platform': platform.platform(),
                              'precision': 'binary64', 'backend': 'cpu' if fallback else 'cuda'}
        if not fallback:
            tick = perf_counter()
            steps, inputs, selectors = gpu_program.lower(plan, layout, cases, programs)
            lowered_order = [{'partition': part, 'address': address} for part, address, _ in steps]
            build['lowering_seconds'] = perf_counter() - tick
            tick = perf_counter()
            cuda = gpu_program.cuda_device()
            build['device_setup_seconds'] = perf_counter() - tick
            build['toolchain'].update(cuda[3])
            sources = {address: {'partition': part, 'source': work[0], 'operands': work[1]}
                       for part, address, work in steps if not callable(work)}
            source = trial / 'kernels.json'
            _write(source, sources)
            files[str(source)] = workflow.hash_file(source)
        else:
            sources = {}
        revision = {'schema_version': _SCHEMA, 'version': version, 'plan_sha256': _canonical_hash(plan),
                    'source_sha256': model['source_sha256'], 'toolchain': build['toolchain'],
                    'kernel_sha256': _canonical_hash(sources), 'input_evidence': files.copy(),
                    'cases': [{'case_id': case['id'], 'request_sha256': case['request_sha256']} for case in cases]}
        if "execution_constraints" in model:
            revision["execution_constraints"] = {
                "sha256": model["execution_constraints"]["sha256"],
                "cases": {case["id"]: case["execution_constraints_sha256"] for case in cases},
                "order": {"strategy": "approved_python_fallback"} if fallback else _constraint_order(cases, lowered_order),
            }
        revision_path = trial / 'revision.json'
        _write(revision_path, revision)
        files[str(revision_path)] = workflow.hash_file(revision_path)
        build.update(status='pass', artifact_sha256=_canonical_hash(revision))
    except (*_EVIDENCE_ERRORS, OverflowError) as exc:
        build['message'] = str(exc)
    if build['status'] == 'pass':
        execution['status'] = 'fail'
        try:
            if fallback:
                log('Running the explicitly selected approved Python CPU fallback.')
                outputs, timing = _run_cpu(bundle, model, cases)
                active = {cell['variable_id'] for case in cases for cell in case['metadata']['formula_cells']}
                observed.update({part['id']: 'cpu' for part in plan['partitions'] if active.intersection(part['objects'])})
            else:
                log('Running FP64 CUDA scenario kernels and ordered CPU work.')
                outputs, timing = gpu_program.execute(steps, inputs, selectors, cuda, {}, observed)
                if timing['kernel_count'] == 0:
                    raise ValueError('No CUDA kernel ran. The GPU trial cannot pass.')
                execution['order'] = lowered_order
            execution.update(status='pass', timing=timing, backend='cpu' if fallback else 'cuda',
                             cases=[{'case_id': case['id'], 'request_sha256': case['request_sha256'],
                                     'status': 'pass', 'targets': output['targets']}
                                    for case, output in zip(cases, outputs, strict=True)])
        except _EVIDENCE_ERRORS as exc:
            execution['message'] = str(exc)
        for part in execution['partitions']:
            part['actual'] = observed.get(part['id'])
    if execution['status'] == 'pass':
        try:
            log('Comparing each formula cell and output with the approved Python and native Excel results.')
            reconcile = _compare(cases, outputs, verified, targets, tolerances)
        except _EVIDENCE_ERRORS as exc:
            reconcile.update(status='fail', message=str(exc))
    write_evidence(trial, latest, _SCHEMA, version, files, build, execution, reconcile)
    return status(root)


def status(root, *, running=False):
    result = trial_status(root, 'gpu', _SCHEMA, 'GPU', running=running)
    if result['status'] == 'pass' and result['run']['backend'] == 'cpu':
        result['status'] = 'fallback'
    return result
