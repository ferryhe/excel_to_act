"""Measure the CUDA trial and the approved prechecked serial Python model."""

import argparse
import json
import os
from pathlib import Path
import subprocess
import sys
from tempfile import TemporaryDirectory
from time import perf_counter


def _host_memory():
    import psutil

    info = psutil.Process().memory_info()
    if hasattr(info, 'peak_wset'):
        return {'host_bytes': info.peak_wset, 'host_scope': 'Windows peak process working set'}
    return {'host_bytes': info.rss, 'host_scope': 'process RSS sampled after execution'}


def _samples(execute, count):
    samples, result = [], None
    for _ in range(count):
        start = perf_counter()
        outputs, timing = execute()
        elapsed = perf_counter() - start
        if result is not None and result != outputs:
            raise ValueError('Repeated execution changed its formula or target results.')
        result = outputs
        samples.append({**timing, 'end_to_end_seconds': elapsed})
    return samples, result


def _cpu(folder, request_path, output, copies, repeats):
    start = perf_counter()
    sys.path.insert(0, str(folder))
    import model

    setup = perf_counter() - start
    start = perf_counter()
    requests = json.loads(request_path.read_bytes())
    layout_bytes = (folder / 'input_layout.json').read_bytes()
    layout = json.loads(layout_bytes)
    assets = model._variable_assets(folder, layout, layout_bytes)
    checked = [(request['case_id'], model._variable_inputs(layout, request['inputs'], request['external_data'], assets))
               for request in requests]
    modules = {}
    for _, job in checked:
        variant_id = job[4]['selected_variant']['variant_id']
        model._batch_module(folder, assets[0], f'formula_families_{variant_id}', modules)
        model._batch_module(folder, assets[0], f'pricing_{variant_id}', modules)
    bound_jobs = checked * copies
    public_jobs = [(request['case_id'], request) for request in requests] * copies
    binding = perf_counter() - start

    def execute(jobs, evaluate):
        rows = []
        for case_id, request in jobs:
            result = evaluate(request)
            if result['status'] != 'pass':
                raise ValueError(f'{case_id}: approved Python run failed.')
            rows.append({'case_id': case_id, 'targets': result['targets'], 'cells': result['cells']})
        return rows, {}

    def prechecked(request):
        return model._run_model(folder, layout, layout_bytes, None, None, assets=assets,
                                modules=modules, include_cells=True, checked=request)

    def public(request):
        return model.run_model(request['inputs'], request['external_data'])

    timings, results = _samples(lambda: execute(bound_jobs, prechecked), repeats)
    matched_memory = _host_memory()
    public_timings, public_results = _samples(lambda: execute(public_jobs, public), repeats)
    if public_results != results:
        raise ValueError('Prechecked execution differs from the approved public Python API.')

    # Measure the same prechecked pricing calls separately from the paired samples.
    pricing_seconds = 0.0

    def timed(pricing):
        def run(*args, **kwargs):
            nonlocal pricing_seconds
            tick = perf_counter()
            values = pricing(*args, **kwargs)
            pricing_seconds += perf_counter() - tick
            return values
        return run

    for namespace in modules.values():
        if 'run_pricing' in namespace:
            namespace['run_pricing'] = timed(namespace['run_pricing'])
    assert execute(bound_jobs, prechecked)[0] == results
    output.write_text(json.dumps({'setup_seconds': setup, 'asset_and_request_binding_seconds': binding,
                                  'samples': timings, 'results': results, 'public_api_samples': public_timings,
                                  'warm_pricing_seconds': pricing_seconds, **matched_memory}, allow_nan=False),
                      encoding='utf-8')


def _benchmark(root, output, copies, repeats):
    from excel_to_act.steps import conversion_workflow as workflow
    from excel_to_act.steps.step4 import gpu_program
    from excel_to_act.steps.step4.modular_compiler import bind_ontology
    from excel_to_act.steps.step5 import gpu_trial, workflow as comparison
    from excel_to_act.steps.step5.exact_case_trial import bound_cases, verified_receipts

    start = perf_counter()
    root, manifest = workflow.load_workflow(root)
    files = {}
    plan, layout, cases, programs, model, bundle, targets = bound_cases(root, manifest, files, 'CUDA', bind_ontology)
    verified, tolerance = verified_receipts(root, manifest, files, model, bundle, layout, cases)
    requests = [dict(case_id=case['id'], **json.loads(case['request'])) for case in cases]
    common_verification = perf_counter() - start
    with TemporaryDirectory(prefix='cuda-benchmark-cpu-') as temp:
        path = Path(temp)
        cpu_bundle, cpu_requests, cpu_output = path / 'bundle', path / 'requests.json', path / 'cpu.json'
        comparison._copy_bundle_files(bundle, model['bundle']['files'], cpu_bundle)
        cpu_requests.write_bytes(workflow.json_bytes(requests))
        start = perf_counter()
        subprocess.run([sys.executable, '-E', '-B', str(Path(__file__).resolve()), '--cpu', str(cpu_bundle),
                        str(cpu_requests), str(cpu_output), str(copies), str(repeats)], check=True, timeout=600)
        cpu_process_seconds = perf_counter() - start
        cpu = workflow.read_json(cpu_output)

    # Each command runs in a fresh process with the on-disk Jiterator cache disabled.
    os.environ['USE_PYTORCH_KERNEL_CACHE'] = '0'
    tick = perf_counter()
    steps, inputs, selectors = gpu_program.lower(plan, layout, cases, programs)
    inputs, selectors = inputs * copies, selectors * copies
    lowering_seconds = perf_counter() - tick
    tick = perf_counter()
    cuda = gpu_program.cuda_device()
    setup_seconds = perf_counter() - tick
    torch, _, device, toolchain = cuda
    torch.cuda.reset_peak_memory_stats(device)
    kernels, observed = {}, {}
    timings, results = _samples(lambda: gpu_program.execute(steps, inputs, selectors, cuda, kernels, observed), repeats)
    gpu = {'samples': timings, 'lowering_seconds': lowering_seconds, 'device_setup_seconds': setup_seconds,
           'peak_device_allocated_bytes': torch.cuda.max_memory_allocated(device), **_host_memory()}
    cpu_results = cpu.pop('results')
    if not all(sample['kernel_count'] > 0 for sample in timings):
        raise ValueError('Every timed sample must execute a CUDA kernel.')
    comparisons = [gpu_trial._compare(cases * copies, rows, verified, targets, tolerance)
                   for rows in (cpu_results, results)]

    def matches(actual, expected, key):
        if key == 'cells':
            actual = {comparison._address_key(address): value for address, value in actual.items()}
            expected = {comparison._address_key(address): value for address, value in expected.items()}
        return actual.keys() == expected.keys() and all(
            comparison._matches(value, expected[label], tolerance['absolute'], tolerance['relative'])
            for label, value in actual.items())

    if any(record['status'] != 'pass' for record in comparisons) or any(
            not matches(gpu[key], py[key], key) for gpu, py in zip(results, cpu_results, strict=True)
            for key in ('cells', 'targets')):
        raise ValueError('Timed CPU/CUDA formula cells or targets did not match the verified results.')
    output.write_bytes(workflow.json_bytes({'workbook_sha256': model['source_sha256'],
                                            'bundle_manifest_sha256': workflow.hash_file(bundle / 'model_manifest.json'),
                                            'cases': [{'case_id': case['id'], 'request_sha256': case['request_sha256']}
                                                      for case in cases],
                                            'batch_size': len(requests) * copies, 'copies': copies, 'tolerance': tolerance,
                                            'toolchain': toolchain, 'python': sys.version,
                                            'matched_timer_scope': ('prechecked ordered lanes through in-memory case IDs, '
                                                                    'all formula cells and named targets'),
                                            'common_verification_seconds': common_verification,
                                            'cpu_process_seconds_all_samples': cpu_process_seconds,
                                            'cpu': cpu, 'cuda': gpu,
                                            'reconciliation': [record['mismatch_count'] for record in comparisons],
                                            'cpu_result_sha256': workflow.hash_bytes(workflow.json_bytes(cpu_results)),
                                            'cuda_result_sha256': workflow.hash_bytes(workflow.json_bytes(results)),
                                            'sample_results': results[:len(cases)]}))


if __name__ == '__main__':
    if sys.argv[1:2] == ['--cpu']:
        _, _, folder, request_path, output, copies, repeats = sys.argv
        _cpu(Path(folder), Path(request_path), Path(output), int(copies), int(repeats))
    else:
        parser = argparse.ArgumentParser(description=__doc__)
        parser.add_argument('workflow', type=Path)
        parser.add_argument('output', type=Path)
        parser.add_argument('--copies', type=int, default=1)
        parser.add_argument('--repeats', type=int, default=6)
        args = parser.parse_args()
        if args.copies < 1 or args.repeats < 2:
            parser.error('use at least one copy of the approved cases and two measured samples')
        _benchmark(args.workflow, args.output, args.copies, args.repeats)
