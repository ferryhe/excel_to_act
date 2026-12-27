"""Prepare, run and verify the five independent Issue #88 performance paths."""

import argparse
import ctypes
from datetime import datetime, timezone
import hashlib
import json
import os
from pathlib import Path
import platform
from queue import Empty, Queue
import shutil
import struct
import subprocess
import sys
from threading import Event, Thread
import time

import psutil


HERE = Path(__file__).resolve().parent
ROOT = HERE.parents[2]
ISSUE71 = HERE.parent / 'issue71_cpu'
BUNDLE = 'generated/bundle'
sys.path.insert(0, str(ISSUE71))

from design import (  # noqa: E402
    FIRST_ROW, PERIODS, PRESET_REQUESTS, PROJECTION, TARGETS, TOLERANCE, canonical, digest,
    native_request, projection_formulas,
)
from reconcile import (  # noqa: E402
    COLD_RUNS, PATHS, WARM_CALLS, compare, memory_report, ratios, require_record, summarize,
)


SIZES = {'small': (2, 2), 'large': (100, 4)}
SAMPLE_SECONDS = 0.005


def read(path):
    return json.loads(path.read_bytes())


def write(path, value):
    path.write_bytes(canonical(value) + b'\n')


def prepare(root):
    from prepare import prepare as prepare71

    sys.path.insert(0, str(ROOT / 'tests'))
    from rust_build import build

    t = time.perf_counter()
    prepare71(root, True)
    (root / 'prep-seconds.txt').write_text(str(time.perf_counter() - t), encoding='utf-8')
    write(root / 'rust-build.json', build(root))


def request_list(root, size):
    path = root / f'{size}.json'
    if digest(path) != PRESET_REQUESTS[size]:
        raise ValueError(f'{size}: request content differs from #71')
    requests = read(path)['requests']
    policies, scenarios = SIZES[size]
    expected = [f'p{p:03d}-s{s}' for p in range(1, policies + 1) for s in range(1, scenarios + 1)]
    if [row['case_id'] for row in requests] != expected:
        raise ValueError(f'{size}: frozen requests are missing or out of order')
    return requests


def freeze(root):
    from rust_build import generation_inputs

    source = read(root / 'trace.json')
    formulas = {cell['address']: cell['formula'] for cell in source['cells'] if cell['role'] == 'calculated_formula'}
    expected = {f'Main!{PROJECTION[name]}{row}': code
                for row in range(FIRST_ROW, FIRST_ROW + PERIODS) for name, code in projection_formulas(row).items()}
    last = FIRST_ROW + PERIODS - 1
    expected.update(dict(zip(TARGETS.values(), ['=B6*B8', f'=SUM(H{FIRST_ROW}:H{last})',
        f'=SUM(I{FIRST_ROW}:I{last})', f'=SUM(J{FIRST_ROW}:J{last})', f'=F{last}',
        f'=SUM(L{FIRST_ROW}:L{last})'], strict=True)))
    workbook = root / 'term-life-issue71.xlsx'
    if (formulas != expected or formulas != read(root / 'native/formulas.json')
            or source['source_sha256'] != digest(workbook)):
        raise ValueError('Workbook, trace, fresh Excel and CUDA partition disagree')
    manifest = read(root / BUNDLE / 'model_manifest.json')
    layout_path = root / BUNDLE / 'input_layout.json'
    provenance = {'source_sha256': workbook.name, 'design_sha256': 'design.json',
                  'semantic_plan_sha256': 'design.json', 'source_profile_sha256': 'profile.json',
                  'trace_sha256': 'trace.json'}
    for key, name in provenance.items():
        if manifest.get(key) != digest(root / name):
            raise ValueError(f'Python bundle {key} does not match prepared {name}')
    if (read(layout_path)['source_sha256'] != manifest['source_sha256']
            or manifest['files'].get(layout_path.name) != digest(layout_path)):
        raise ValueError('Python bundle input layout differs from the prepared manifest')
    files = [workbook, *(root / name for name in ('design.json', 'trace.json', 'profile.json',
             'research-interface.json', 'experiment-axes.json', 'small.json', 'large.json', 'rust-build.json')),
             *(root / BUNDLE).glob('*.*'), *(root / 'native').glob('*.json')]
    rust = read(root / 'rust-build.json')
    if rust.get('generation_inputs') != generation_inputs(root):
        raise ValueError('Rust build receipt does not match the prepared model and generator sources; run prepare again')
    binary = root / rust['binary']
    if binary.parent.name != 'release' or digest(binary) != rust['binary_sha256']:
        raise ValueError('Expected the recorded Cargo release artifact')
    for name, sha in rust['source_files'].items():
        path = root / 'rust' / name
        if digest(path) != sha:
            raise ValueError(f'Rust build source changed: {name}')
        files.append(path)
    files.append(binary)
    nvidia = shutil.which('nvidia-smi')
    if not nvidia:
        raise RuntimeError('nvidia-smi is required to identify the CUDA device and installed driver')
    return {'created_utc': datetime.now(timezone.utc).isoformat(timespec='seconds'),
            'source_commit': subprocess.check_output(['git', 'rev-parse', 'HEAD'], cwd=ROOT, text=True).strip(),
            'inputs': {str(path.relative_to(root).as_posix()): digest(path) for path in files},
            'source_files': {**rust['generation_inputs']['generators'],
                             **{path.relative_to(ROOT).as_posix(): digest(path) for path in
                                [*HERE.glob('*.py'), *HERE.glob('*.rs'), *ISSUE71.glob('*.py')]}},
            'fixture_sha256': digest(ROOT / 'tests/fixtures/excel_parity/term_life.xlsx'),
            'python': {'version': sys.version, 'executable': sys.executable, 'sha256': digest(Path(sys.executable))},
            'host': {'system': platform.platform(), 'architecture': platform.machine(),
                     'processor': os.environ.get('PROCESSOR_IDENTIFIER') or platform.processor(),
                     'logical_cpus': psutil.cpu_count(), 'physical_cpus': psutil.cpu_count(logical=False),
                     'ram_bytes': psutil.virtual_memory().total, 'psutil': psutil.__version__,
                     'nvidia_smi': subprocess.check_output([nvidia, '--query-gpu=index,name,driver_version,memory.total',
                                                          '--format=csv'], text=True).strip()},
            'native': read(root / 'native/provenance.json'), 'rust': rust,
            'python_generation_and_excel_seconds': float((root / 'prep-seconds.txt').read_text()),
            'periods': PERIODS, 'targets': sorted(TARGETS), 'tolerance': TOLERANCE,
            'sample_target_seconds': SAMPLE_SECONDS}


def unchanged(root, freeze):
    for key, directory in (('inputs', root), ('source_files', ROOT)):
        for filename, sha in freeze[key].items():
            if digest(directory / filename) != sha:
                raise ValueError(f'Frozen file changed during measurement: {filename}')


def choose_cores(available, workers):
    """Pick distinct physical cores of the same class; the single-core pin is the first."""
    groups = {}
    if sys.platform == 'win32':
        get_sets = ctypes.windll.kernel32.GetSystemCpuSetInformation
        size = ctypes.c_ulong()
        get_sets(None, 0, ctypes.byref(size), None, 0)
        buffer = ctypes.create_string_buffer(size.value)
        if not get_sets(buffer, size, ctypes.byref(size), None, 0):
            raise RuntimeError('Windows did not report physical CPU sets')
        offset = 0
        while offset < size.value:
            length, kind = struct.unpack_from('<II', buffer, offset)
            if length < 8 or offset + length > size.value:
                raise RuntimeError('Invalid Windows CPU-set record size')
            if kind == 0:
                group, logical, core, _, _, efficiency = struct.unpack_from('<HBBBBB', buffer, offset + 12)
                if group == 0 and logical in available:
                    groups.setdefault(efficiency, {}).setdefault(core, logical)
            offset += length
    elif sys.platform.startswith('linux'):
        for logical in sorted(available):
            cpu = Path(f'/sys/devices/system/cpu/cpu{logical}')
            core = tuple((cpu / 'topology' / name).read_text().strip() for name in ('physical_package_id', 'core_id'))
            type_file = cpu / 'topology/core_type'
            efficiency = int(type_file.read_text()) if type_file.exists() else 0
            groups.setdefault(efficiency, {}).setdefault(core, logical)
    for efficiency, cores in sorted(groups.items(), reverse=True):
        if len(cores) >= workers:
            return {'logical_ids': sorted(cores.values())[:workers], 'class': efficiency,
                    'physical_cores_by_class': {str(key): len(value) for key, value in groups.items()}}
    raise ValueError(f'Cannot select {workers} distinct physical cores of one CPU class')


def native_oracle(root, requests, provenance):
    from excel_to_act.steps.native_policy import has_native_macro_policy

    source = digest(root / 'term-life-issue71.xlsx')
    if (provenance['engine'] != 'Microsoft Excel' or provenance['calculation'] != 'CalculateFullRebuild'
            or source != provenance['source_sha256'] or source != provenance['copy_sha256']
            or provenance['opened_read_only'] is not True or provenance['ask_to_update_links'] is not False
            or provenance['open_update_links'] != 0):
        raise ValueError('Native Excel capture is absent or does not match the frozen source')
    rows = []
    for request in requests:
        expected = native_request(request)
        case_id = expected['case_id']
        record = read(root / 'native' / f'{case_id}.json')
        if (record['case_id'] != case_id or record['source_sha256'] != source or record['calculation_state'] != 0
                or not has_native_macro_policy(record) or set(record['targets']) != set(TARGETS)
                or any(record[name] != expected[name] for name in ['inputs', 'rates'])):
            raise ValueError(f'Native Excel input, settings or target coverage differs in {case_id}')
        rows.append({'case_id': case_id, 'targets': sorted(record['targets'].items())})
    return rows


def snapshot(pid):
    t = time.perf_counter()
    root = psutil.Process(pid)
    working_sets = {}
    for process in [root, *root.children(recursive=True)]:
        try:
            memory = process.memory_info()
            working_sets[process.pid] = memory.wset if sys.platform == 'win32' else memory.rss
        except psutil.NoSuchProcess:
            continue
    end = time.perf_counter()
    return {'start': t, 'end': end, 'working_sets': working_sets,
            'total_bytes': sum(working_sets.values())}


def monitor(pid, stop, samples, errors):
    while not stop.is_set():
        t = time.perf_counter()
        try:
            samples.append(snapshot(pid))
        except psutil.NoSuchProcess:
            return
        except (psutil.Error, OSError) as exc:
            errors.append(str(exc))
            return
        stop.wait(max(0.0, SAMPLE_SECONDS - (time.perf_counter() - t)))


def affinity_snapshot(pids, affinity):
    observed = {pid: psutil.Process(pid).cpu_affinity() for pid in pids}
    if any(set(cores) != set(affinity) for cores in observed.values()):
        raise RuntimeError(f'CPU affinity did not reach every evaluator: {observed}')
    return observed


def read_stdout(stream, events):
    for line in iter(stream.readline, b''):
        events.put((time.perf_counter(), line))
    events.put((time.perf_counter(), b''))


def path_command(root, size, mode, workers, device, frozen):
    request = root / f'{size}.json'
    sha = PRESET_REQUESTS[size]
    if mode.startswith('rust'):
        return [str(root / frozen['rust']['binary']), str(request), str(workers), sha]
    backend = PATHS.get(mode, mode)
    return [sys.executable, '-I', '-B', str(HERE / 'replay88.py'), str(root / BUNDLE), str(request),
            backend, str(workers), sha, device]


def run_process(root, output, command, mode, sha, count, process_index, workers, affinity, calls, cold):
    output.mkdir()
    observer = psutil.Process()
    previous = observer.cpu_affinity()
    other = sorted(set(previous) - set(affinity))
    records, boundaries, readings, errors = [], [], [], []
    event = Event()
    stdout = Queue()
    with (output / 'stderr.log').open('wb') as log, (output / 'results.jsonl').open('wb') as results:
        observer.cpu_affinity(affinity)
        try:
            t_start = time.perf_counter()
            process = subprocess.Popen(command, cwd=root / BUNDLE, stdin=subprocess.PIPE, stdout=subprocess.PIPE,
                                       stderr=log)
        finally:
            observer.cpu_affinity(other or previous)
        assert process.stdin is not None and process.stdout is not None
        reader = Thread(target=read_stdout, args=(process.stdout, stdout), daemon=True)
        sampler = Thread(target=monitor, args=(process.pid, event, readings, errors), daemon=True)
        reader.start()
        sampler.start()
        try:
            for index in range(calls):
                start = t_start if not index else time.perf_counter()
                if index:
                    process.stdin.write(b'run\n')
                    process.stdin.flush()
                try:
                    end, line = stdout.get(timeout=240)
                except Empty as exc:
                    raise TimeoutError(f'{mode} did not return batch {index}') from exc
                if not line:
                    raise RuntimeError(f'{mode} exited before batch {index}; see {output / "stderr.log"}')
                boundary = snapshot(process.pid)
                boundaries.append(boundary)
                record = json.loads(line)
                require_record(record, mode, index, count, workers, sha)
                pids = {process.pid, *record['work']['worker_pids']}
                observed = affinity_snapshot(pids, affinity)
                results.write(line)
                records.append((record, start, end, boundary, pids, observed, line))
            process.stdin.close()
            if process.wait(timeout=30):
                raise RuntimeError(f'{mode} exited with an error after its last batch')
        finally:
            if process.poll() is None:
                for child in psutil.Process(process.pid).children(recursive=True):
                    child.terminate()
                process.kill()
                process.wait()
            event.set()
            sampler.join()
            reader.join()
            process.stdout.close()
            if not process.stdin.closed:
                process.stdin.close()
            observer.cpu_affinity(previous)
            write(output / 'memory.json', {'periodic': readings, 'result_boundaries': boundaries, 'errors': errors})
    samples = []
    for record, start, end, boundary, pids, observed, line in records:
        index = record['sample']
        window = (start, end) if cold else record.get('api_window')
        rust_cold_seconds = end - start if cold and record['backend'] == 'rust' else None
        samples.append({**record, 'phase': 'cold' if cold else 'warm' if index else 'first',
                        'process_index': process_index, 'process_token': f'{process.pid}-{t_start:.9f}',
                        'end_to_end_seconds': end - start, 'affinity': observed,
                        'payload_sha256': hashlib.sha256(line).hexdigest(), 'wire_bytes': len(line),
                        'memory': memory_report(readings, window, boundary, pids, errors, record['api_seconds'],
                                                record.get('host_memory_sample'), rust_cold_seconds=rust_cold_seconds,
                                                cold_wire_sample=record.get('cold_wire_memory_sample'))})
    return samples


def run(root, workers, device):
    frozen = freeze(root)
    frozen['cores'] = choose_cores(psutil.Process().cpu_affinity(), workers)
    write(root / 'freeze.json', frozen)
    results = root / 'results'
    results.mkdir()
    report = {'schema': 'excel-to-act.issue88.v1', 'freeze': frozen, 'sizes': {}}
    try:
        for size, (policies, scenarios) in SIZES.items():
            requests = request_list(root, size)
            ids = [row['case_id'] for row in requests]
            native = native_oracle(root, requests, frozen['native']) if size == 'small' else None
            target = results / size
            target.mkdir()
            with (target / 'python-reference.jsonl').open('wb') as out:
                subprocess.run(path_command(root, size, 'reference', 1, device, frozen),
                               stdout=out, cwd=root / BUNDLE, timeout=240, check=True)
            reference = [json.loads(line) for line in (target / 'python-reference.jsonl').read_bytes().splitlines()]
            independent = compare(reference, native, ids) if native else None
            if independent and independent['differences']:
                raise ValueError(f'Independent generated Python does not match native Excel: {independent}')
            summary = {'policies': policies, 'scenarios': scenarios, 'requests': len(ids),
                       'native_python_reference': independent, 'paths': {}, 'ratios': {}}
            report['sizes'][size] = summary
            passed = {}
            for mode in PATHS:
                print(f'{size} {mode}', flush=True)
                cores = frozen['cores']['logical_ids'] if mode.endswith('-n') else frozen['cores']['logical_ids'][:1]
                command = path_command(root, size, mode, len(cores), device, frozen)
                cold_command = [*command, '--cold-wire-rss'] if PATHS[mode] == 'rust' else command
                raw = []
                path = {'command': command, 'samples': raw, 'status': 'incomplete'}
                if cold_command != command:
                    path['cold_command'] = cold_command
                summary['paths'][mode] = path
                try:
                    for index in range(COLD_RUNS + 1):
                        cold = index < COLD_RUNS
                        directory = target / f'{mode}-{"cold-" + str(index) if cold else "retained"}'
                        records = run_process(root, directory, cold_command if cold else command,
                                              mode, PRESET_REQUESTS[size], len(ids),
                                              index, len(cores), cores, 1 if cold else 1 + WARM_CALLS, cold)
                        for record in records:
                            rows = record.pop('rows')
                            record['comparison'] = {'python': compare(rows, reference, ids)}
                            if native is not None:
                                record['comparison']['excel'] = compare(rows, native, ids)
                            raw.append(record)
                    passed[mode] = path['summary'] = summarize(raw, len(ids), native_required=native is not None)
                    path['status'] = 'pass'
                except (ValueError, KeyError, TypeError, RuntimeError, OSError) as exc:
                    path['error'] = str(exc)
                    print(f'{size} {mode} incomplete: {exc}', flush=True)
            summary['ratios'] = ratios(passed)
    finally:
        try:
            unchanged(root, frozen)
        except (ValueError, OSError) as exc:
            report['freeze_error'] = str(exc)
            for summary in report['sizes'].values():
                summary['ratios'] = {}
            raise
        finally:
            write(root / 'measurements.json', report)
    if any(path['status'] != 'pass' for size in report['sizes'].values() for path in size['paths'].values()):
        raise RuntimeError(f'Benchmark has incomplete paths. See {root / "measurements.json"}')


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('phase', choices=['prepare', 'run'])
    parser.add_argument('output', type=Path)
    parser.add_argument('--workers', type=int, default=2)
    parser.add_argument('--device', default='cuda:0')
    args = parser.parse_args()
    if not 2 <= args.workers <= min(61, SIZES['small'][0] * SIZES['small'][1]):
        parser.error('Use 2–4 workers for comparable CPU budget at both sizes')
    if args.phase == 'prepare':
        prepare(args.output.resolve())
    else:
        run(args.output.resolve(), args.workers, args.device)
