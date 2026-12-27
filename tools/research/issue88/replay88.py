"""Run the generated Python model or CUDA partition under the measurement protocol."""

import argparse
import json
import os
from pathlib import Path
import sys
import time


HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))
sys.path.insert(0, str(HERE.parent / 'issue71_cpu'))

from design import PERIODS, PROJECTION, TARGETS  # noqa: E402


def timed_module(base, files, name, modules):
    namespace = original_module(base, files, name, modules)
    if name == 'pricing' and 'issue88_original_pricing' not in namespace:
        def timed_pricing(values, families):
            global pricing_seconds
            t = time.perf_counter()
            rows = run_pricing(values, families)
            pricing_seconds += time.perf_counter() - t
            return rows

        run_pricing = namespace['run_pricing']
        namespace['issue88_original_pricing'] = run_pricing
        namespace['run_pricing'] = timed_pricing
    return namespace


def timed_chunk(jobs, assets, include_cells, layout=None):
    global pricing_seconds
    pricing_seconds = 0.0
    t = time.perf_counter()
    rows, pid, counts = original_chunk(jobs, assets, include_cells, layout)
    counts.update({f'pricing:{pid}': pricing_seconds, f'chunk:{pid}': time.perf_counter() - t,
                   f'cases:{pid}': len(rows)})
    return rows, pid, counts


def use_model(bundle):
    global original_module, original_chunk
    sys.path.insert(0, str(bundle))
    import model

    if Path(model.__file__).resolve().parent != bundle.resolve():
        raise RuntimeError('Unexpected Python bundle import')
    original_module, original_chunk = model._batch_module, model._batch_chunk
    model._batch_module, model._batch_chunk = timed_module, timed_chunk
    return model


def python_batch(model, requests, workers, process, api_start):
    from psutil import Process

    stats = {}
    results = model.run_batch(requests, include_cells=False, workers=workers, stats=stats)
    if any(row['status'] != 'pass' or row['execution_mode'] != 'variable_input' for row in results):
        raise RuntimeError('Generated Python batch did not use the variable input path')
    formula_reuses = stats.pop('formula_reuses_by_axes')
    chunks = []
    for pid in stats['worker_pids']:
        chunks.append({'worker': pid, 'compute_seconds': formula_reuses.pop(f'pricing:{pid}'),
                       'chunk_seconds': formula_reuses.pop(f'chunk:{pid}'),
                       'cases': formula_reuses.pop(f'cases:{pid}')})
    cases = len(results) - stats['request_reuses']
    formula_values = sum(row['calculated_value_count'] for row in results)
    count = min(workers, cases)
    stats.update(cases=cases, periods=cases * PERIODS, formula_values=formula_values,
                 formula_reuses_by_axes=formula_reuses, formula_reuses=sum(formula_reuses.values()),
                 chunks=chunks, partitions=[(i + 1) * cases // count - i * cases // count for i in range(count)])
    probe = time.perf_counter()
    workers_rss = [(pid, Process(pid).memory_info().rss) for pid in stats['worker_pids'] if pid != process.pid]
    stats['host_memory_sample'] = {'pid': process.pid, 'bytes': process.memory_info().rss,
                                   'workers': workers_rss, 'offset_seconds': probe - api_start,
                                   'seconds': time.perf_counter() - probe}
    rows = [{'case_id': row['case_id'], 'targets': list(row['targets'].items())} for row in results]
    return rows, stats


def replay(bundle, path, backend, workers, workload_sha, device):
    t = time.perf_counter()
    requests = json.loads(path.read_bytes())['requests']
    input_load_seconds = time.perf_counter() - t
    init_detail = {}
    if backend == 'python':
        observer_start = time.perf_counter()
        from psutil import Process

        process = Process()
        init_detail = {'rss_observer_setup_seconds': time.perf_counter() - observer_start}
        os.environ['ISSUE88_MODEL_BUNDLE'] = str(bundle)
        model = use_model(bundle)

        def execute(api_start):
            return python_batch(model, requests, workers, process, api_start)
    else:
        from gpu_batch import CudaBatch

        gpu = CudaBatch(device)
        init_detail = {'torch_import_seconds': gpu.import_seconds, 'cuda_init_seconds': gpu.device_init_seconds,
                       'rss_observer_setup_seconds': gpu.observer_setup_seconds}

        def execute(api_start):
            rows, stats = gpu.run(requests, api_start)
            n = len(rows)
            return rows, {'host_memory_sample': stats.pop('host_memory_sample'), 'gpu': stats,
                          'cases': n, 'periods': n * PERIODS,
                          'formula_values': n * (len(PROJECTION) * PERIODS + len(TARGETS)),
                          'request_reuses': 0, 'formula_reuses': 0, 'worker_pids': [os.getpid()],
                          'workers_used': 1, 'partitions': [n]}

    init_seconds = time.perf_counter() - t
    index = 0
    while True:
        start = time.perf_counter()
        rows, stats = execute(start)
        end = time.perf_counter()
        memory = stats.pop('host_memory_sample')
        stats['init_seconds'] = init_seconds if index == 0 else None
        if index == 0:
            stats.update(input_load_seconds=input_load_seconds, **init_detail)
        print(json.dumps({'backend': backend, 'sample': index, 'workload_sha256': workload_sha,
                          'api_seconds': end - start, 'api_window': [start, end],
                          'host_memory_sample': memory, 'fallback': False, 'work': stats, 'rows': rows},
                         allow_nan=False, separators=(',', ':')), flush=True)
        del rows
        line = sys.stdin.readline()
        if not line:
            return
        if line.strip() != 'run':
            raise ValueError('Expected the next batch command')
        index += 1


def reference(bundle, path):
    sys.path.insert(0, str(bundle))
    import model

    if Path(model.__file__).resolve().parent != bundle.resolve():
        raise RuntimeError('Unexpected reference bundle import')
    requests = json.loads(path.read_bytes())['requests']
    for request in requests:
        row = model.run_model(request['inputs'], request['external_data'])
        if (row['status'] != 'pass' or row['execution_mode'] != 'variable_input'
                or row['formula_count'] != len(PROJECTION) * PERIODS + len(TARGETS)):
            raise RuntimeError('Reference calculation was incomplete')
        print(json.dumps({'case_id': request['case_id'], 'targets': list(row['targets'].items())},
                         allow_nan=False, separators=(',', ':')), flush=True)


if __name__ == '__mp_main__':
    use_model(Path(os.environ['ISSUE88_MODEL_BUNDLE']))
elif __name__ == '__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('bundle', type=Path)
    parser.add_argument('path', type=Path)
    parser.add_argument('backend', choices=['python', 'cuda', 'reference'])
    parser.add_argument('workers', type=int)
    parser.add_argument('workload_sha')
    parser.add_argument('device')
    args = parser.parse_args()
    if args.backend == 'reference':
        reference(args.bundle, args.path)
    else:
        replay(**vars(args))
