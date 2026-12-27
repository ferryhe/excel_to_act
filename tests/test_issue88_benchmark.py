"""Check the frozen measurement gates without requiring benchmark hardware in CI."""

from copy import deepcopy
from importlib import import_module
from pathlib import Path
import sys

import pytest


@pytest.fixture(scope='module')
def reconcile():
    research = Path(__file__).resolve().parents[1] / 'tools/research'
    with pytest.MonkeyPatch.context() as env:
        env.syspath_prepend(str(research / 'issue71_cpu'))
        env.syspath_prepend(str(research / 'issue88'))
        original = {name: sys.modules.pop(name) for name in ('design', 'reconcile') if name in sys.modules}
        try:
            yield import_module('reconcile')
        finally:
            for name in ('design', 'reconcile'):
                sys.modules.pop(name, None)
            sys.modules.update(original)


def test_results_enforce_case_order_target_order_and_excel_types(reconcile):
    ids = ['p001-s1', 'p001-s2']
    oracle = [{'case_id': case_id, 'targets': [[name, 1.0] for name in reconcile.NAMES]} for case_id in ids]
    rows = deepcopy(oracle)
    rows[0]['targets'][0][1] = True
    rows[1]['targets'][0][1] = {'excel_error': '#N/A'}
    comparison = reconcile.compare(rows, oracle, ids)
    assert comparison['targets'] == 12
    assert comparison['differences'] == 2
    assert comparison['first_difference']['kind'] == 'boolean'
    rows[0]['targets'].reverse()
    with pytest.raises(ValueError, match='ordered named targets'):
        reconcile.compare(rows, oracle, ids)
    with pytest.raises(ValueError, match='Expected case'):
        reconcile.compare(oracle[::-1], oracle, ids)
    with pytest.raises(ValueError, match='missing or extra requests'):
        reconcile.compare(oracle[:1], oracle, ids)


def test_numerical_tolerance_and_exact_error_codes(reconcile):
    row = {'case_id': 'a', 'targets': [[name, 1.0] for name in reconcile.NAMES]}
    rows = [deepcopy(row)]
    row['targets'][0][1] = rows[0]['targets'][0][1] = {'excel_error': '#VALUE!'}
    rows[0]['targets'][1][1] += 5e-13
    assert reconcile.compare(rows, [row], ['a'])['differences'] == 0
    rows[0]['targets'][0][1] = {'excel_error': '#REF!'}
    rows[0]['targets'][1][1] += 5e-11
    assert reconcile.compare(rows, [row], ['a'])['differences'] == 2


def test_fake_cuda_fallback_and_repeated_request_are_rejected(reconcile):
    count, periods = 4, reconcile.PERIODS
    record = {'backend': 'cuda', 'sample': 0, 'workload_sha256': 'hash', 'api_seconds': 1.0,
              'fallback': False, 'work': {'cases': count, 'periods': count * periods, 'request_reuses': 0,
                  'formula_values': count * reconcile.FORMULAS, 'worker_pids': [12],
                  'workers_used': 1, 'partitions': [count], 'gpu': {'device': 'cpu'}}}
    with pytest.raises(ValueError, match='Real CUDA'):
        reconcile.require_record(record, 'cuda', 0, count, 1, 'hash')
    record['fallback'] = True
    with pytest.raises(ValueError, match='fallback'):
        reconcile.require_record(record, 'cuda', 0, count, 1, 'hash')
    record['fallback'] = False
    record['work']['request_reuses'] = 1
    with pytest.raises(ValueError, match='substituted requests'):
        reconcile.require_record(record, 'cuda', 0, count, 1, 'hash')


def test_python_multicore_requires_every_requested_worker_to_do_work(reconcile):
    count = 4
    record = {'backend': 'python', 'sample': 0, 'workload_sha256': 'hash', 'api_seconds': 1.0,
              'fallback': False, 'work': {'cases': count, 'periods': count * reconcile.PERIODS,
                  'request_reuses': 0, 'formula_values': count * reconcile.FORMULAS,
                  'worker_pids': [12], 'workers_used': 1, 'partitions': [2, 2]}}
    with pytest.raises(ValueError, match='Expected 2 active evaluators, observed 1'):
        reconcile.require_record(record, 'python-n', 0, count, 2, 'hash')


def test_summary_rejects_missing_bool_and_failed_samples(reconcile):
    def sample(phase, index, process):
        return {'phase': phase, 'sample': index if phase == 'warm' else 0, 'process_index': index,
                'process_token': process, 'api_seconds': .5, 'end_to_end_seconds': 1.0,
                'backend': 'python', 'memory': {'peak_bytes': 10, 'complete_in_window_samples': 1},
                'comparison': {'python': {'differences': 0, 'cases': 1, 'targets': 6}}}

    samples = [sample('cold', index, f'cold{index}') for index in range(reconcile.COLD_RUNS)]
    samples += [sample('first', 0, 'same')]
    samples += [sample('warm', index, 'same') for index in range(1, reconcile.WARM_CALLS + 1)]
    summary = reconcile.summarize(samples, 1)
    assert summary['cold']['seconds']['median'] == 1.0
    assert summary['warm']['requests_per_second']['median'] == 2.0
    assert reconcile.ratios({'python-1': summary}) == {}
    with pytest.raises(ValueError, match='successful reconciliation'):
        reconcile.summarize(samples, 1, native_required=True)
    for field, bad in [('process_token', 'wrong'), ('sample', True), ('memory', {'peak_bytes': None}),
                       ('memory', {'peak_bytes': 10, 'complete_samples': 1}),
                       ('comparison', {'python': {'differences': 1, 'targets': 6}})]:
        invalid = deepcopy(samples)
        invalid[-1][field] = bad
        with pytest.raises(ValueError):
            reconcile.summarize(invalid, 1)
    with pytest.raises(ValueError, match='missing or repeated'):
        reconcile.summarize(samples[:-1], 1)
    for row in samples:
        row['backend'] = 'rust'
    with pytest.raises(ValueError, match='during result delivery'):
        reconcile.summarize(samples, 1)
    for row in samples[:reconcile.COLD_RUNS]:
        row['memory']['in_cold_wire_sample'] = True
    assert reconcile.summarize(samples, 1)['warm']['host_peak_bytes']['median'] == 10


def test_memory_peak_needs_a_whole_tree_inside_the_measured_window(reconcile):
    boundary = {'working_sets': {12: 20, 15: 40}, 'total_bytes': 60}
    partial = {'start': 1.1, 'end': 1.2, 'working_sets': {12: 15}, 'total_bytes': 15}
    crossing = {**boundary, 'start': 1.9, 'end': 2.1}
    complete = {'start': 1.4, 'end': 1.6, 'working_sets': {12: 10, 15: 30}, 'total_bytes': 40}
    missing = reconcile.memory_report([partial, crossing], (1, 2), boundary, {12, 15}, [], 1)
    assert missing['peak_bytes'] is None and missing['complete_in_window_samples'] == 0
    present = reconcile.memory_report([partial, crossing, complete], (1, 2), boundary, {12, 15}, [], 1)
    assert present['peak_bytes'] == 40 and present['complete_in_window_samples'] == 1
    assert present['boundary_bytes'] == 60


def test_in_api_rss_must_cover_every_active_process(reconcile):
    boundary = {'working_sets': {12: 60}, 'total_bytes': 60}
    sample = {'pid': 12, 'bytes': 40, 'offset_seconds': .25, 'seconds': .1}
    memory = reconcile.memory_report([], None, boundary, {12}, [], .5, sample)
    assert memory['peak_bytes'] == 40 and memory['in_api_self_sample']
    too_late = reconcile.memory_report([], None, boundary, {12}, [], .3, sample)
    assert too_late['peak_bytes'] is None
    multiprocess = reconcile.memory_report([], None, boundary, {12, 15}, [], .5, sample)
    assert multiprocess['peak_bytes'] is None
    sample['workers'] = [(15, 13)]
    multiprocess = reconcile.memory_report([], None, boundary, {12, 15}, [], .5, sample)
    assert multiprocess['peak_bytes'] == 53 and multiprocess['in_api_self_sample']


def test_rust_cold_wire_rss_contributes_only_after_api_and_before_delivery(reconcile):
    boundary = {'working_sets': {12: 100}, 'total_bytes': 100}
    api = {'pid': 12, 'bytes': 40, 'offset_seconds': .1, 'seconds': .01}
    wire = {'stage': 'result_wire', 'pid': 12, 'bytes': 60, 'offset_seconds': .3, 'seconds': .01}
    valid = reconcile.memory_report([], (0, .5), boundary, {12}, [], .2, api,
                                    rust_cold_seconds=.5, cold_wire_sample=wire)
    assert valid['peak_bytes'] == 60 and valid['in_cold_wire_sample']
    assert valid['complete_in_window_samples'] == 2
    for invalid in ({**wire, 'offset_seconds': .1}, {**wire, 'offset_seconds': .495},
                    {**wire, 'stage': 'after_delivery'}, {**wire, 'pid': 13}):
        evidence = reconcile.memory_report([], (0, .5), boundary, {12}, [], .2, api,
                                           rust_cold_seconds=.5, cold_wire_sample=invalid)
        assert evidence['peak_bytes'] == 40 and not evidence['in_cold_wire_sample']
    warm = reconcile.memory_report([], None, boundary, {12}, [], .2, api, cold_wire_sample=wire)
    assert warm['peak_bytes'] == 40 and 'in_cold_wire_sample' not in warm
