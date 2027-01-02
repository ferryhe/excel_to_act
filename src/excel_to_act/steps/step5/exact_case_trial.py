"""Shared evidence for optional trials of an approved exact-case model."""

import gzip
import json
import math
from pathlib import Path

from excel_to_act.schemas.step3_ontology import ModelOntology
from excel_to_act.steps import calculation_plan, conversion_workflow as workflow
from excel_to_act.steps.step3.exact_cases import verify_case_semantic_pair
from excel_to_act.steps.step3.execution_design import execution_context, validate_execution_plan
from excel_to_act.steps.step4.execution_plan import (
    CONSTRAINTS_VERSION, OPERATOR_SEMANTICS_VERSION, bound_operations, constraint_digest,
)
from excel_to_act.steps.step4.modular_bundle import _canonical_hash, _formula_cell_bindings, _source_index, _target_bindings
from excel_to_act.steps.step5 import workflow as comparison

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


def _calculation_steps(bundle, files, variant, case_id):
    name = f'schedule_{variant["variant_id"]}.json.gz'
    if 'schedule_version' not in variant and 'schedule_sha256' not in variant and name not in files:
        return None  # Legacy scalar bundle.
    digest = variant.get('schedule_sha256')
    if (variant.get('schedule_version') not in ('step4.calculation_steps.v1', 'step4.calculation_steps.v2')
            or not digest or files.get(name) != digest):
        raise ValueError(f'{case_id}: generated calculation schedule is missing or stale.')
    payload = (bundle / name).read_bytes()
    if workflow.hash_bytes(payload) != digest:
        raise ValueError(f'{case_id}: generated calculation schedule changed.')
    steps = json.loads(gzip.decompress(payload))
    if not isinstance(steps, list):
        raise ValueError(f'{case_id}: invalid calculation schedule.')
    return steps


def _execution_constraints(model, bundle, files, cases, programs, layout):
    info = model.get("execution_constraints")
    if info is None:
        return  # Approved bundles produced before the constraints report used the existing case receipts.
    payload = workflow.read_json(_track(files, bundle / info["file"], info["sha256"]))
    variants = payload["variants"]
    if (payload["schema_version"] != CONSTRAINTS_VERSION
            or payload["base"]["operator_semantics_version"] != OPERATOR_SEMANTICS_VERSION
            or info["binding"]["source_sha256"] != model["source_sha256"]
            or info["binding"]["design_sha256"] != model["design_sha256"]
            or info["binding"]["calculation_plan"] != {
                kind: model["calculation_plan"]["artifact"][f"{kind}_sha256"]
                for kind in calculation_plan.artifact_kinds(model["calculation_plan"])
            }
            or variants.keys() != {case["variant"]["variant_id"] for case in cases}):
        raise ValueError("generated execution constraints are stale for the approved exact cases")
    targets = [{"name": name, "variable_id": owner, "ordinal": ordinal,
                "indices": layout.get("target_indices", {}).get(name, [])}
               for ordinal, (name, owner) in enumerate(layout["target_bindings"].items())]
    for case in cases:
        variant = case["variant"]
        proof = variants[variant["variant_id"]]
        metadata = case["metadata"]
        cells = metadata["formula_cells"]
        binding = proof["binding"]
        if (proof["schema_version"] != CONSTRAINTS_VERSION
                or proof["operator_semantics_version"] != OPERATOR_SEMANTICS_VERSION
                or proof["scope"] != {"kind": "exact_case", "variant_id": variant["variant_id"],
                                      "request_sha256": case["request_sha256"]}
                or any(binding[key] != metadata[key]
                       for key in ("source_sha256", "trace_sha256", "driver_sha256"))
                or binding["semantic_plan_sha256"] != metadata["plan_sha256"]
                or binding["source_profile_sha256"] != metadata["profile_sha256"]
                or binding["schedule_sha256"] != variant["schedule_sha256"]
                or binding["members_sha256"] != constraint_digest(cells)
                or binding["operations_sha256"] != constraint_digest(
                    bound_operations(programs, (cell["address"] for cell in cells)))
                or proof["targets"] != targets
                or sorted(proof["candidates"]) != info["candidate_ids"]):
            raise ValueError(f'{case["id"]}: execution constraints differ from the bound formula, order or targets.')
        if steps := metadata.get("calculation_steps"):
            from excel_to_act.steps.step4.exact_case_schedule import grouped_cell_order

            ordered = grouped_cell_order(steps, cells)
            if [cell["address"] for cell in ordered] != proof["schedule"]["ordered_members"]:
                raise ValueError(f'{case["id"]}: execution constraints differ from the approved calculation order.')
        case["execution_constraints"] = proof
        case["execution_constraints_sha256"] = constraint_digest(proof)


def rust_partition_refusal(plan):
    """Return the established formal Rust refusal for a checked non-CPU partition."""
    for partition in plan["partitions"]:
        if partition["device"] != "cpu":
            return (
                f"Partition {partition['id']} has GPU intent for: "
                f"{', '.join(partition['objects'])}. Approve a CPU plan for this trial."
            )
    return None


def external_producer_refusal(backend, producers):
    if producers:
        return f"{backend} does not yet support external producers: " + ", ".join(producers)
    return None


def scalar_output_refusal(backend, targets):
    for item in targets:
        if item["shape"]:
            return f"{item['target_id']} ({item['selector']}): {backend} requires an approved scalar output."
    return None


def bound_cases(root, manifest, files, backend, bind):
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
    if backend == "Rust" and (refusal := rust_partition_refusal(plan)):
        raise ValueError(refusal)
    state = calculation_plan.plan_status(root, manifest, 'approved')
    if state['status'] != 'pass':
        raise ValueError('Refresh automatic calculation classification for the approved design. '
                         + ' '.join(state['reasons']))
    pointer = manifest['calculation_plan']
    if 'ontology' not in calculation_plan.artifact_kinds(pointer):
        raise ValueError(f'Refresh the classified v2 ontology before using {backend}.')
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
    if refusal := external_producer_refusal(backend, contract.get("external_specs")):
        raise ValueError(refusal)
    targets = {item['selector']: item for item in report['design']['targets']}
    if targets.keys() != layout['target_bindings'].keys() or set(targets) != set(model['target_names']):
        raise ValueError('The Step 3 targets do not match the approved Step 4 output bindings.')
    if refusal := scalar_output_refusal(backend, targets.values()):
        raise ValueError(refusal)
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
        needs_schedule = backend == 'Rust' or 'execution_constraints' in model
        steps = _calculation_steps(bundle, model['bundle']['files'], variant, case_id) if needs_schedule else None
        if needs_schedule and 'calculation_steps' in metadata:
            raise ValueError(f'{case_id}: unexpected inline calculation schedule.')
        if steps is not None:
            if metadata['driver_sha256'] != variant['driver_sha256']:
                raise ValueError(f'{case_id}: generated calculation schedule is missing or stale.')
            index, variables = _source_index(case_plan)
            if metadata['formula_cells'] != _formula_cell_bindings(case_plan, trace, index):
                raise ValueError(f'{case_id}: formula coordinates differ from the verified case.')
            for selector, (owner, indices) in _target_bindings(targets, index, variables,
                                                               metadata['named_bindings']).items():
                if (layout['target_bindings'][selector] != owner
                        or tuple(layout.get('target_indices', {}).get(selector, [])) != indices):
                    raise ValueError(f'{case_id}: output binding changed for {selector}.')
            metadata['calculation_steps'] = steps
        cases.append({'id': case_id, 'request': Path(source['public_request']['path']).read_bytes(),
                      'variant': variant, 'metadata': metadata, 'trace': trace,
                      'raw_request': workflow.read_json(Path(source['raw_request']['path'])),
                      'request_sha256': source['public_request']['sha256']})
    active = set()
    for case in cases:
        for item in case['metadata']['formula_cells']:
            if item['role'] == 'array_follower':
                reason = ('The formal Rust trial does not support multi-cell array bindings in approved exact cases.'
                          if backend == 'Rust' else f'{backend} does not support array formulas.')
                raise ValueError(f'{item["variable_id"]} at {item["address"]}: {reason}')
            active.add(item['address'])
    programs = bind(ontology, base, semantic['sha256'], observed_formulas=active)
    _execution_constraints(model, bundle, files, cases, programs, layout)
    return plan, layout, cases, programs, model, bundle, targets


def _difference(left, right):
    if type(left) in (int, float) and type(right) in (int, float):
        result = left - right
        return result if math.isfinite(result) else None
    return None


def verified_receipts(root, manifest, files, model, bundle, layout, cases):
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
    return {record['case_id']: record for record in receipts}, contract['support_domain']['tolerances']


def write_evidence(trial, latest, schema, version, files, build, execution, reconcile):
    for label, record in (('build', build), ('run', execution), ('reconciliation', reconcile)):
        evidence = trial / f'{label}.json'
        _write(evidence, {'schema_version': schema, 'version': version,
                          'artifact_sha256': build.get('artifact_sha256'), **record})
        files[str(evidence)] = workflow.hash_file(evidence)
    ledger = trial / 'evidence.json'
    _write(ledger, {'schema_version': schema, 'version': version, 'files': files})
    _write(latest, {'schema_version': schema, 'trial': trial.name, 'sha256': workflow.hash_file(ledger)})


def trial_status(root, directory, schema, label, *, running=False):
    if running:
        return {'status': 'running'}
    root, manifest = workflow.load_workflow(root)
    path = root / directory
    latest = path / 'latest.json'
    if not latest.is_file():
        return {'status': 'missing'}
    try:
        pointer = workflow.read_json(latest)
        if pointer.get('status') == 'running':
            return {'status': 'interrupted', 'message': f'The last {label} trial ended before saving evidence. Retry the trial.'}
        trial = path / pointer['trial']
        if (pointer.get('schema_version') != schema or trial.parent != path or not trial.name.startswith('trial-')):
            raise ValueError(f'The saved {label} trial reference is invalid.')
        ledger = workflow.read_json(_track({}, trial / 'evidence.json', pointer['sha256']))
        version = ledger['version']
        if ledger.get('schema_version') != schema or version != _version(manifest, reconcile=True):
            raise ValueError(f'The design, classification, model or exact-case report changed. Rebuild the {label} trial.')
        with workflow.verification_session(lambda _: None):
            for file, digest in ledger['files'].items():
                _track({}, file, digest)
            evidence = {}
            for name in ('build', 'run', 'reconciliation'):
                file = trial / f'{name}.json'
                if str(file) not in ledger['files']:
                    raise ValueError(f'The saved {label} {name} evidence is incomplete.')
                record = workflow.read_json(file)
                if record['schema_version'] != schema or record['version'] != version:
                    raise ValueError(f'The saved {label} {name} evidence belongs to another revision.')
                evidence[name] = {key: value for key, value in record.items()
                                   if key not in ('version', 'schema_version')}
            if evidence['build']['status'] == 'pass':
                for stage in (3, 4):
                    workflow.require_stage_approved(root, stage)
        status = next((evidence[key]['status'] for key in ('build', 'run', 'reconciliation')
                       if evidence[key]['status'] != 'pass'), 'pass')
        return {'status': status, 'trial': str(trial), **evidence}
    except _EVIDENCE_ERRORS as exc:
        return {'status': 'stale', 'message': str(exc)}
