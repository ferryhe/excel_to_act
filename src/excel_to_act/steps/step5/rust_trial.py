"""Build and compare the V6b CPU trial without publishing workflow decisions."""

import json
import math
import os
from pathlib import Path
import re
import shutil
import subprocess

from excel_to_act.steps import conversion_workflow as workflow
from excel_to_act.steps.step4 import rust_project
from excel_to_act.steps.step4.modular_bundle import _canonical_hash
from excel_to_act.steps.step4.modular_compiler import bind_ontology
from excel_to_act.steps.step5 import workflow as comparison
from excel_to_act.steps.step5.exact_case_trial import (
    _EVIDENCE_ERRORS, _difference, _track, _version, _write,
    bound_cases, trial_status, verified_receipts, write_evidence,
)

_SCHEMA = 'excel_to_act.rust_trial.v1'


def _process(command, path, log, *, env=None):
    try:
        result = subprocess.run(command, cwd=path, env=env, capture_output=True, text=True,
                                encoding='utf-8', errors='replace', timeout=180)
    except (OSError, subprocess.TimeoutExpired) as exc:
        raise ValueError(f'{Path(command[0]).name} could not complete: {exc}') from exc
    log.write_text(result.stdout + result.stderr, encoding='utf-8')
    if result.returncode:
        detail = (result.stderr or result.stdout).strip()[-2500:]
        raise ValueError(f'{Path(command[0]).name} exited with code {result.returncode}. {detail}')
    return result.stdout


def _toolchain(project, trial):
    cargo, rustc = shutil.which('cargo'), shutil.which('rustc')
    if not cargo or not rustc:
        raise ValueError('Install a local Rust toolchain with cargo and rustc on the Studio server PATH, then retry.')
    cargo_version = _process([cargo, '-V'], project, trial / 'cargo-version.txt').strip()
    rustc_version = _process([rustc, '-vV'], project, trial / 'rustc-version.txt').strip()
    host = re.search(r'^host: ([\w-]+)$', rustc_version, re.MULTILINE)
    if not host:
        raise ValueError('rustc did not report its local host target. Check the toolchain and retry.')
    return cargo, rustc, {'cargo': cargo_version, 'rustc': rustc_version, 'target': host[1]}


def _compare(root, manifest, files, model, bundle, layout, cases, outputs, targets):
    verified, tolerances = verified_receipts(root, manifest, files, model, bundle, layout, cases)
    absolute, relative = tolerances['absolute'], tolerances['relative']
    rows = []
    for case, result in zip(cases, outputs, strict=True):
        record = verified[case['id']]
        _track(files, Path(record['validation']['path']).parent / 'input_request.json', case['request_sha256'])
        python = workflow.read_json(_track(files, **record['model_result']))['targets']
        native = workflow.read_json(_track(files, **record['native_oracle']))['named_targets']
        excel, _errors, _count = comparison._compare_named_targets(
            set(targets), result['targets'], native, targets, absolute, relative)
        comparisons = []
        for selector, spec in targets.items():
            actual, py_value = result['targets'][selector], python[selector]
            native_row = excel[selector]
            excel_value = native_row['excel']
            python_matched = (comparison._value_has_shape(actual, spec['shape'])
                              and comparison._matches(actual, py_value, absolute, relative))
            comparisons.append({'output_id': spec['target_id'], 'selector': selector, 'shape': spec['shape'],
                                'rust': actual, 'excel': excel_value, 'python': py_value,
                                'excel_difference': _difference(actual, excel_value),
                                'python_difference': _difference(actual, py_value),
                                'excel_status': 'pass' if native_row['matched'] else 'fail',
                                'python_status': 'pass' if python_matched else 'fail'})
        rows.append({'case_id': case['id'], 'request_sha256': case['request_sha256'],
                     'python_result': record['model_result'], 'native_oracle': record['native_oracle'],
                     'outputs': comparisons})
    mismatches = sum(row['excel_status'] == 'fail' or row['python_status'] == 'fail'
                     for case in rows for row in case['outputs'])
    return {'status': 'fail' if mismatches else 'pass', 'tolerances': tolerances,
            'mismatch_count': mismatches, 'cases': rows}


def _read_result(text, case_id, targets):
    result = json.loads(text)
    values = result['targets']

    def valid(value):
        return (value is None or isinstance(value, (bool, str))
                or type(value) in (int, float) and math.isfinite(value)
                or isinstance(value, dict) and value.keys() == {'excel_error'}
                and isinstance(value['excel_error'], str))

    if (result.get('schema_version') != 'excel_to_act.rust_result.v1' or result.get('case_id') != case_id
            or values.keys() != targets.keys() or not all(map(valid, values.values()))):
        raise ValueError(f'{case_id}: Rust did not emit the expected typed scalar outputs.')
    return result


def run(root, log, *, expected_manifest=None):
    root, manifest = workflow.load_workflow(root)
    if expected_manifest and workflow.hash_file(root / workflow.MANIFEST_NAME) != expected_manifest:
        raise ValueError('The workflow changed before the Rust trial started. Refresh Studio.')
    path = root / 'rust'
    trial = comparison._reserve_evidence_dir(path, 'trial-')
    latest = path / 'latest.json'
    _write(latest, {'status': 'running'})
    files = {}
    version = _version(manifest, reconcile=True)
    build = {'status': 'blocked'}
    execution = {'status': 'blocked', 'cases': []}
    reconcile = {'status': 'blocked', 'cases': []}
    project = trial / 'project'
    try:
        log('Checking the approved plan and exact-case inputs.')
        plan, layout, cases, programs, model, bundle, targets = bound_cases(root, manifest, files, 'Rust', bind_ontology)
        sources = rust_project.write_project(project, plan, layout, cases, programs)
        cargo, rustc, toolchain = _toolchain(project, trial)
        revision = {'schema_version': _SCHEMA, 'source_sha256': model['source_sha256'],
                    'version': _version(manifest), 'toolchain': toolchain, 'project_files': sources,
                    'input_evidence': files.copy(), 'plan_sha256': _canonical_hash(plan),
                    'cases': [{'case_id': case['id'], 'request_sha256': case['request_sha256']} for case in cases],
                    'outputs': {selector: {key: spec[key] for key in ('target_id', 'shape')}
                                for selector, spec in targets.items()}}
        if "execution_constraints" in model:
            revision["execution_constraints"] = {
                "sha256": model["execution_constraints"]["sha256"],
                "cases": {case["id"]: case["execution_constraints_sha256"] for case in cases},
            }
        revision['artifact_sha256'] = _canonical_hash(revision)
        revision_path = project / 'revision.json'
        _write(revision_path, revision)
        files[str(revision_path)] = workflow.hash_file(revision_path)
        for name, digest in sources.items():
            _track(files, project / name, digest)
        build = {'status': 'fail', 'toolchain': toolchain, 'artifact_sha256': revision['artifact_sha256']}
        log('Building the standalone Rust project with locked Cargo dependencies.')
        target = toolchain['target']
        _process([cargo, 'build', '--locked', '--target', target, '--target-dir', str(trial / 'build')],
                 project, trial / 'build.log', env={**os.environ, 'RUSTC': rustc})
        executable = trial / 'build' / target / 'debug' / ('excel-to-act-model' + ('.exe' if os.name == 'nt' else ''))
        files[str(executable)] = workflow.hash_file(executable)
        build['status'] = 'pass'
    except _EVIDENCE_ERRORS as exc:
        build['message'] = str(exc)
    if build['status'] == 'pass':
        execution['status'] = 'fail'
        try:
            outputs = []
            for index, case in enumerate(cases):
                log(f'Running the frozen Rust case {case["id"]}.')
                try:
                    result = _read_result(_process([str(executable), str(project / f'requests/{index}.json')],
                                                   project, trial / f'case-{index}.log'), case['id'], targets)
                except _EVIDENCE_ERRORS as exc:
                    execution['cases'].append({'case_id': case['id'], 'status': 'fail', 'message': str(exc)})
                    raise
                outputs.append(result)
                execution['cases'].append({**result, 'status': 'pass', 'request_sha256': case['request_sha256']})
            execution['status'] = 'pass'
        except _EVIDENCE_ERRORS as exc:
            execution['message'] = str(exc)
    if execution['status'] == 'pass':
        try:
            log('Rechecking the Python and native Excel receipts and comparing each Rust output.')
            reconcile = _compare(root, manifest, files, model, bundle, layout, cases, outputs, targets)
        except _EVIDENCE_ERRORS as exc:
            reconcile['message'] = str(exc)
    write_evidence(trial, latest, _SCHEMA, version, files, build, execution, reconcile)
    return status(root)


def status(root, *, running=False):
    return trial_status(root, 'rust', _SCHEMA, 'Rust', running=running)
