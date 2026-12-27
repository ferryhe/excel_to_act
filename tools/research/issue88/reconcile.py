"""Validate timed results and produce speed ratios only for verified measurements."""

import math
from statistics import median

from design import PERIODS, PROJECTION, TARGETS, TOLERANCE


NAMES = sorted(TARGETS)
FORMULAS = len(PROJECTION) * PERIODS + len(TARGETS)
COLD_RUNS = 3
WARM_CALLS = 5
PATHS = {'python-1': 'python', 'python-n': 'python', 'rust-1': 'rust', 'rust-n': 'rust', 'cuda': 'cuda'}
PAIRINGS = {'rust-1/python-1': ('python-1', 'rust-1'), 'rust-n/python-n': ('python-n', 'rust-n'),
            'cuda/python-1': ('python-1', 'cuda'), 'cuda/python-n': ('python-n', 'cuda'),
            'python-n/python-1': ('python-1', 'python-n'), 'rust-n/rust-1': ('rust-1', 'rust-n')}


def excel_kind(value):
    if type(value) in (int, float) and math.isfinite(value):
        return 'number'
    if type(value) is bool:
        return 'boolean'
    if value is None:
        return 'blank'
    if isinstance(value, dict) and set(value) == {'excel_error'} and type(value['excel_error']) is str:
        return 'error'
    raise ValueError(f'Invalid Excel scalar {value!r}')


def value_rows(rows, case_ids):
    if not isinstance(rows, list) or len(rows) != len(case_ids):
        raise ValueError('Timed output has missing or extra requests')
    for row, case_id in zip(rows, case_ids, strict=True):
        if row['case_id'] != case_id:
            raise ValueError(f'Expected case {case_id}, received {row["case_id"]}')
        names = [name for name, _ in row['targets']]
        if names != NAMES:
            raise ValueError(f'{case_id}: expected six ordered named targets, received {names}')
        for name, value in row['targets']:
            yield case_id, name, excel_kind(value), value


def compare(rows, oracle, case_ids):
    report = {'cases': len(case_ids), 'targets': 0, 'differences': 0, 'first_difference': None,
              'max_absolute': 0.0, 'max_relative': 0.0}
    for left, right in zip(value_rows(rows, case_ids), value_rows(oracle, case_ids), strict=True):
        case, name, kind, actual = left
        _, _, expected_kind, expected = right
        report['targets'] += 1
        if kind == expected_kind == 'number':
            delta = abs(actual - expected)
            relative = delta / max(abs(actual), abs(expected)) if delta else 0.0
            report['max_absolute'] = max(report['max_absolute'], delta)
            report['max_relative'] = max(report['max_relative'], relative)
            matched = math.isclose(actual, expected, abs_tol=TOLERANCE, rel_tol=TOLERANCE)
        else:
            matched = kind == expected_kind and actual == expected
        if not matched:
            report['differences'] += 1
            if report['first_difference'] is None:
                report['first_difference'] = {'case_id': case, 'target': name, 'actual': actual,
                                              'expected': expected, 'kind': kind, 'expected_kind': expected_kind}
    return report


def positive(value):
    return type(value) in (int, float) and math.isfinite(value) and value > 0


def require_record(record, mode, index, count, workers, sha):
    backend = PATHS[mode]
    if (record.get('backend') != backend or type(record.get('sample')) is not int
            or record['sample'] != index or record.get('workload_sha256') != sha
            or record.get('fallback') is not False or not positive(record.get('api_seconds'))):
        raise ValueError('Timed sample identity, duration, backend or fallback differs')
    work = record['work']
    if (work['cases'] != count or work['periods'] != count * PERIODS
            or work['formula_values'] != count * FORMULAS or work['request_reuses'] != 0
            or work['partitions'] != [(i + 1) * count // workers - i * count // workers for i in range(workers)]):
        raise ValueError('Incomplete work or substituted requests')
    if (type(work['workers_used']) is not int or work['workers_used'] != workers
            or not work['worker_pids'] or len(set(work['worker_pids'])) != len(work['worker_pids'])):
        raise ValueError(f'Expected {workers} active evaluators, observed {work["workers_used"]}')
    if backend == 'python':
        if (len(work['worker_pids']) != work['workers_used']
                or {row['worker'] for row in work['chunks']} != set(work['worker_pids'])
                or sum(row['cases'] for row in work['chunks']) != count
                or any(not positive(row['compute_seconds']) for row in work['chunks'])):
            raise ValueError('Python pricing, process or case count evidence is missing')
    if backend == 'rust':
        if (len(work['worker_pids']) != 1 or len({row['worker'] for row in work['chunks']}) != workers
                or any(not positive(row['compute_seconds']) for row in work['chunks'])):
            raise ValueError('Rust calculation or retained thread evidence is missing')
    if backend == 'cuda':
        gpu = work.get('gpu', {})
        if (not str(gpu.get('device')).startswith('cuda:') or gpu.get('dtype') != 'float64'
                or not gpu.get('device_name') or not gpu.get('torch') or not gpu.get('cuda_runtime')
                or gpu.get('lanes') != count * PERIODS
                or gpu.get('gpu_full_formula_values') != 4 * count * PERIODS
                or gpu.get('gpu_recomputed_full_formulas') != (3 * count + 1) * PERIODS
                or gpu.get('gpu_discount_denominators') != count * PERIODS
                or gpu.get('h2d_bytes') != count * (2 * PERIODS + 2) * 8
                or gpu.get('d2h_bytes') != count * 2 * PERIODS * 8
                or not all(positive(gpu.get(field)) for field in ('h2d_event_seconds',
                    'gpu_event_seconds', 'd2h_event_seconds', 'host_sync_seconds',
                    'peak_allocated_bytes', 'peak_reserved_bytes'))):
            raise ValueError('Real CUDA execution, transfer or allocator evidence is missing')


def stats(values):
    return {'min': min(values), 'median': median(values), 'max': max(values)}


def memory_report(readings, window, boundary, required, errors, api_seconds, self_sample=None, *,
                  rust_cold_seconds=None, cold_wire_sample=None):
    regular = [] if window is None else [row for row in readings
                                         if window[0] <= row['start'] <= row['end'] <= window[1]]
    required = required | boundary['working_sets'].keys()
    complete = [row['total_bytes'] for row in regular if row['working_sets'].keys() >= required]
    sampled = {} if self_sample is None else {self_sample['pid']: self_sample['bytes'],
                                             **dict(self_sample.get('workers', []))}
    in_api = (self_sample is not None and sampled.keys() == required and all(map(positive, sampled.values()))
              and positive(self_sample['seconds'])
              and 0 <= self_sample['offset_seconds'] <= api_seconds - self_sample['seconds'])
    observed = [*complete, sum(sampled.values())] if in_api else complete
    in_cold_wire = (rust_cold_seconds is not None and isinstance(cold_wire_sample, dict)
                    and cold_wire_sample.get('stage') == 'result_wire'
                    and required == {cold_wire_sample.get('pid')}
                    and positive(cold_wire_sample.get('bytes')) and positive(cold_wire_sample.get('seconds'))
                    and positive(cold_wire_sample.get('offset_seconds'))
                    and api_seconds <= cold_wire_sample['offset_seconds'] <= rust_cold_seconds - cold_wire_sample['seconds'])
    if in_cold_wire:
        observed.append(cold_wire_sample['bytes'])
    return {'peak_bytes': max(observed, default=None) if not errors else None,
            'complete_in_window_samples': len(observed), 'periodic_samples': len(regular),
            'complete_periodic_samples': len(complete), 'in_api_self_sample': in_api,
            **({'in_cold_wire_sample': in_cold_wire} if rust_cold_seconds is not None else {}),
            'periodic_window': window, 'boundary_bytes': boundary['total_bytes'],
            'observed_cadence_seconds': stats([right['start'] - left['start']
                for left, right in zip(regular, regular[1:])]) if len(regular) > 1 else None,
            'errors': errors}


def summarize(records, count, *, native_required=False):
    phases = {'cold': COLD_RUNS, 'first': 1, 'warm': WARM_CALLS}
    for phase, expected in phases.items():
        group = [row for row in records if row['phase'] == phase]
        ids = [row['process_index'] if phase == 'cold' else row['sample'] for row in group]
        required = list(range(1, WARM_CALLS + 1)) if phase == 'warm' else list(range(expected))
        if len(group) != expected or any(type(index) is not int for index in ids) or ids != required:
            raise ValueError(f'{phase}: missing or repeated timing samples')
    if len(records) != sum(phases.values()):
        raise ValueError('Unexpected timing sample phases')
    if (len({r['process_token'] for r in records if r['phase'] in ('cold', 'first')}) != COLD_RUNS + 1
            or len({r['process_token'] for r in records if r['phase'] in ('first', 'warm')}) != 1):
        raise ValueError('Cold samples must start fresh processes and warm samples must retain one')
    if any(row['backend'] == 'rust' and row['phase'] == 'cold'
           and row['memory'].get('in_cold_wire_sample') is not True for row in records):
        raise ValueError('Rust cold sample lacks working-set evidence during result delivery')
    if any(not positive(row['end_to_end_seconds'] if row['phase'] == 'cold' else row['api_seconds'])
           or set(row.get('comparison', {})) != ({'python', 'excel'} if native_required else {'python'})
           or any(item['differences'] or item['targets'] != count * len(NAMES)
                  or item['cases'] != count for item in row['comparison'].values())
           or not positive(row['memory']['peak_bytes']) or not row['memory'].get('complete_in_window_samples')
           for row in records):
        raise ValueError('A timing sample lacks a positive duration, memory evidence or successful reconciliation')
    result = {}
    for phase in phases:
        group = [row for row in records if row['phase'] == phase]
        durations = [row['end_to_end_seconds'] if phase == 'cold' else row['api_seconds'] for row in group]
        result[phase] = {'seconds': stats(durations), 'requests_per_second': stats([count / dt for dt in durations]),
                         'host_peak_bytes': stats([row['memory']['peak_bytes'] for row in group])}
        if group[0]['backend'] == 'cuda':
            for name in ('peak_allocated_bytes', 'peak_reserved_bytes'):
                result[phase][name] = stats([row['work']['gpu'][name] for row in group])
    return result


def ratios(summaries):
    return {key: {phase: summaries[base][phase]['seconds']['median'] / summaries[path][phase]['seconds']['median']
                  for phase in ('cold', 'warm')}
            for key, (base, path) in PAIRINGS.items() if base in summaries and path in summaries}
