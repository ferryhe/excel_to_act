"""Build and compare the V6b CPU trial without publishing workflow decisions."""

import json
import math
import os
from pathlib import Path
import re
import shutil
import subprocess

from excel_to_act.schemas.step3_ontology import ModelOntology
from excel_to_act.steps import calculation_plan, conversion_workflow as workflow
from excel_to_act.steps.step3.exact_cases import verify_case_semantic_pair
from excel_to_act.steps.step3.execution_design import execution_context, validate_execution_plan
from excel_to_act.steps.step4 import rust_project
from excel_to_act.steps.step4.modular_bundle import _canonical_hash
from excel_to_act.steps.step4.modular_compiler import bind_ontology
from excel_to_act.steps.step5 import workflow as comparison

_SCHEMA = 'excel_to_act.rust_trial.v1'
_EVIDENCE_ERRORS = (OSError, ValueError, TypeError, KeyError, RuntimeError)


def _write(path, payload):
    workflow._atomic_write(path, workflow.json_bytes(payload))


def _track(files, path, sha256):
    path = Path(path).resolve()
    if (files.get(str(path), sha256) != sha256 or not path.is_file()
            or workflow.hash_file(path) != sha256):
        raise ValueError(f'Evidence changed or is missing: {path.name}')
    files[str(path)] = sha256
    return path


def _artifact(root, files, revision):
    artifact = revision['artifact']
    result = _track(files, root / artifact['json'], artifact['json_sha256'])
    _track(files, root / artifact['md'], artifact['md_sha256'])
    return workflow.read_json(result)


def _version(manifest, *, reconcile=False):
    stages = (3, 4, 5) if reconcile else (3, 4)
    revisions = {}
    for stage in stages:
        revision = workflow.current_revision(manifest, stage)
        revisions[str(stage)] = ([revision['revision'], revision['artifact']['json_sha256'],
                                  revision['artifact']['md_sha256']] if revision else None)
    return {'stages': revisions,
            'classification': (manifest.get('calculation_plan') or {}).get('artifact')}


def _bound_cases(root, manifest, files):
    if workflow.workflow_origin(manifest) != 'native':
        raise ValueError('Open a native workflow with an approved V6a execution plan.')
    _, approved = workflow.require_stage_approved(root, 3)
    report = _artifact(root, files, approved)
    plan = report.get('execution_plan') or {}
    if plan.get('schema_version') != 'step3.execution_plan.v1':
        raise ValueError('Save and approve a V6a execution plan in the current Step 3 design.')
    checked = validate_execution_plan(execution_context(report), report['design']['execution_plan'])
    if checked != plan:
        raise ValueError('The saved V6a execution plan differs from the current formula evidence.')
    for partition in plan['partitions']:
        if partition['device'] != 'cpu':
            raise ValueError(f'Partition {partition["id"]} has GPU intent for: '
                             f'{", ".join(partition["objects"])}. Approve a CPU plan for this trial.')
    state = calculation_plan.plan_status(root, manifest, 'approved')
    if state['status'] != 'pass':
        raise ValueError('Refresh automatic calculation classification for the approved design. '
                         + ' '.join(state['reasons']))
    pointer = manifest['calculation_plan']
    if 'ontology' not in calculation_plan.artifact_kinds(pointer):
        raise ValueError('Refresh the classified v2 ontology before using Rust.')
    for kind in calculation_plan.artifact_kinds(pointer):
        item = pointer['artifact']
        _track(files, root / item[kind], item[f'{kind}_sha256'])

    _, generation, model, bundle = comparison._stage4(root)
    for revision in (approved, generation):
        for item in revision.get('input_files', {}).values():
            _track(files, item['path'], item['sha256'])
    _artifact(root, files, generation)
    source_sha = manifest['source']['workbook_sha256']
    _track(files, manifest['source']['workbook_path'], source_sha)
    for name, digest in model['bundle']['files'].items():
        _track(files, bundle / name, digest)
    layout = workflow.read_json(bundle / 'input_layout.json')
    contract = comparison._exact_case_contract(bundle)
    if contract['design']['artifact'] != approved['artifact'] or model.get('calculation_plan') != pointer:
        raise ValueError('Regenerate and approve the Python model for this V6a design and classification.')
    if contract.get('external_specs'):
        raise ValueError('Rust does not yet support external producers: ' + ', '.join(contract['external_specs']))
    targets = {item['selector']: item for item in report['design']['targets']}
    if targets.keys() != layout['target_bindings'].keys() or set(targets) != set(model['target_names']):
        raise ValueError('The Step 3 targets do not match the approved Step 4 output bindings.')
    for selector, item in targets.items():
        if item['shape']:
            raise ValueError(f'{item["target_id"]} ({selector}): Rust requires an approved scalar output.')
    semantic = report['analysis']['artifacts']['semantic_plan']
    base = workflow.read_json(_track(files, semantic['path'], semantic['sha256']))
    ontology = ModelOntology.model_validate(report['ontology'])
    sources, variants = comparison._exact_case_matrix(contract)
    cases = []
    for source, variant in zip(sources, variants, strict=True):
        case_id, _, _, trace = comparison._current_exact_case(
            contract, {**variant, 'request_sha256': source['public_request']['sha256']}, source_sha)
        for item in source.values():
            _track(files, item['path'], item['sha256'])
        boundary = contract['input_boundary']['artifact']['json_sha256']
        case_plan, profile, _ = verify_case_semantic_pair(source, source_sha, boundary)
        for item in (case_plan['case_identity']['case_manifest'], case_plan['semantic_map_input'], profile['inventory']):
            _track(files, item['path'], item['sha256'])
        producer = workflow.read_json(Path(source['producer']['path']))
        for item in producer['evidence'].values():
            _track(files, item['path'], item['sha256'])
        metadata_path = bundle / f'variant_{variant["variant_id"]}.json'
        if metadata_path.name not in model['bundle']['files']:
            raise ValueError(f'{case_id}: generated formula coordinate evidence is missing.')
        metadata = workflow.read_json(metadata_path)
        if (_canonical_hash(metadata) != variant['variant_metadata_sha256']
                or any(metadata[key + '_sha256'] != source[key]['sha256']
                       for key in ('trace', 'profile', 'plan'))):
            raise ValueError(f'{case_id}: generated formula coordinate evidence changed.')
        cases.append({'id': case_id, 'request': Path(source['public_request']['path']).read_bytes(),
                      'variant': variant, 'metadata': metadata, 'trace': trace,
                      'raw_request': workflow.read_json(Path(source['raw_request']['path'])),
                      'request_sha256': source['public_request']['sha256']})
    active = set()
    for case in cases:
        for item in case['metadata']['formula_cells']:
            if item['role'] == 'array_follower':
                raise ValueError(f'{item["variable_id"]} at {item["address"]}: Rust does not support array formulas.')
            active.add(item['address'])
    programs = bind_ontology(ontology, base, semantic['sha256'], observed_formulas=active)
    return plan, layout, cases, programs, model, bundle, targets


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


def _difference(left, right):
    if type(left) in (int, float) and type(right) in (int, float):
        result = left - right
        return result if math.isfinite(result) else None
    return None


def _compare(root, manifest, files, model, bundle, layout, cases, outputs, targets):
    revision = workflow.current_revision(manifest, 5)
    if not revision:
        raise ValueError('Run the formal Python and native Excel reconciliation for the approved exact cases.')
    summary = _artifact(root, files, revision)
    if summary.get('execution_mode') != 'exact_cases':
        raise ValueError('The current Step 5 report must contain the complete approved exact-case receipts.')
    generation = workflow.current_revision(manifest, 4)['artifact']['json_sha256']
    manifest_sha = workflow.hash_file(bundle / 'model_manifest.json')
    if any(summary.get(key) != value for key, value in (
            ('stage4_artifact_sha256', generation), ('stage4_bundle_manifest_sha256', manifest_sha),
            ('case_count', len(cases)))):
        raise ValueError('Step 5 evidence belongs to a different Python model or request matrix.')
    for item in revision.get('input_files', {}).values():
        _track(files, item['path'], item['sha256'])
    for record in summary['cases']:
        _track(files, record['report']['path'], record['report']['sha256'])
    contract = layout['variable_contract']
    receipts, input_files = comparison._verify_case_receipts(
        root, [Path(record['report']['path']) for record in summary['cases']], contract, model['source_sha256'],
        generation, manifest_sha, model['target_names'], model['bundle']['files'])
    for path in input_files.values():
        _track(files, path, workflow.hash_file(path))
    tolerances = contract['support_domain']['tolerances']
    absolute, relative = tolerances['absolute'], tolerances['relative']
    verified = {record['case_id']: record for record in receipts}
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
        return (value is None or isinstance(value, bool)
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
        plan, layout, cases, programs, model, bundle, targets = _bound_cases(root, manifest, files)
        sources = rust_project.write_project(project, plan, layout, cases, programs)
        cargo, rustc, toolchain = _toolchain(project, trial)
        revision = {'schema_version': _SCHEMA, 'source_sha256': model['source_sha256'],
                    'version': _version(manifest), 'toolchain': toolchain, 'project_files': sources,
                    'input_evidence': files.copy(), 'plan_sha256': _canonical_hash(plan),
                    'cases': [{'case_id': case['id'], 'request_sha256': case['request_sha256']} for case in cases],
                    'outputs': {selector: {key: spec[key] for key in ('target_id', 'shape')}
                                for selector, spec in targets.items()}}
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
    for label, record in (('build', build), ('run', execution), ('reconciliation', reconcile)):
        evidence = trial / f'{label}.json'
        _write(evidence, {'schema_version': _SCHEMA, 'version': version,
                          'artifact_sha256': build.get('artifact_sha256'), **record})
        files[str(evidence)] = workflow.hash_file(evidence)
    ledger = trial / 'evidence.json'
    _write(ledger, {'schema_version': _SCHEMA, 'version': version, 'files': files})
    _write(latest, {'schema_version': _SCHEMA, 'trial': trial.name, 'sha256': workflow.hash_file(ledger)})
    return status(root)


def status(root, *, running=False):
    if running:
        return {'status': 'running'}
    root, manifest = workflow.load_workflow(root)
    path = root / 'rust'
    latest = path / 'latest.json'
    if not latest.is_file():
        return {'status': 'missing'}
    try:
        pointer = workflow.read_json(latest)
        if pointer.get('status') == 'running':
            return {'status': 'interrupted', 'message': 'The last Rust trial ended before saving evidence. Retry the trial.'}
        trial = path / pointer['trial']
        if (pointer.get('schema_version') != _SCHEMA or trial.parent != path or not trial.name.startswith('trial-')):
            raise ValueError('The saved Rust trial reference is invalid.')
        ledger = workflow.read_json(_track({}, trial / 'evidence.json', pointer['sha256']))
        version = ledger['version']
        if ledger.get('schema_version') != _SCHEMA or version != _version(manifest, reconcile=True):
            raise ValueError('The design, classification, model or exact-case report changed. Rebuild the Rust trial.')
        with workflow.verification_session(lambda _: None):
            for file, digest in ledger['files'].items():
                _track({}, file, digest)
            evidence = {}
            for label in ('build', 'run', 'reconciliation'):
                file = trial / f'{label}.json'
                if str(file) not in ledger['files']:
                    raise ValueError(f'The saved Rust {label} evidence is incomplete.')
                record = workflow.read_json(file)
                if record['schema_version'] != _SCHEMA or record['version'] != version:
                    raise ValueError(f'The saved Rust {label} evidence belongs to another revision.')
                evidence[label] = {key: value for key, value in record.items()
                                   if key not in ('version', 'schema_version')}
            if evidence['build']['status'] == 'pass':
                for stage in (3, 4):
                    workflow.require_stage_approved(root, stage)
        status = next((evidence[key]['status'] for key in ('build', 'run', 'reconciliation')
                       if evidence[key]['status'] != 'pass'), 'pass')
        return {'status': status, 'trial': str(trial), **evidence}
    except _EVIDENCE_ERRORS as exc:
        return {'status': 'stale', 'message': str(exc)}
