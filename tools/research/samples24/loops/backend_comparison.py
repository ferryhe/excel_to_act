"""Prepare and validate the public #132 backend aggregates without private cell data."""

import argparse
import json
import math
from pathlib import Path
import re
from statistics import median

ENGINES = {'python': 'project', 'rust': 'rust', 'ruby': 'ruby'}
STATUSES = ('pass', 'missing_reference', 'conversion_failed', 'build_failed', 'execution_failed', 'execution_difference')
SAMPLE_METRICS = ('conversion_ms', 'conversion_peak_mib', 'first_ms', 'repeat_ms', 'runtime_peak_mib',
                  'process_ms', 'source_bytes', 'package_bytes')
RUST_METRICS = ('compile_ms', 'compile_peak_mib', 'executable_bytes')
CUDA_METRICS = ('end_to_end_seconds', 'cpu_compute_seconds', 'host_pack_seconds', 'host_to_device_seconds',
                'first_kernel_call_seconds', 'cuda_compute_seconds', 'device_to_host_seconds', 'host_unpack_seconds',
                'host_to_device_bytes', 'device_to_host_bytes', 'device_tensor_peak_bytes', 'kernel_count')


def _require(condition, message):
    if not condition:
        raise ValueError(message)


def _positive(value):
    return type(value) in (int, float) and 0 < value < math.inf


def _json(path):
    return json.loads(path.read_bytes())


def _scope(books):
    return {'workbooks': len(books), 'targets': sum(book['targets'] for book in books),
            'comparable': sum(book['checked'] for book in books),
            'missing_reference': sum(book['targets'] - book['checked'] for book in books)}


def _coverage(rows, engines):
    return {engine: {'correct': sum(book[engine]['correct'] for book in rows),
                     'outcomes': {status: sum(book[engine]['status'] == status for book in rows) for status in STATUSES}}
            for engine in engines}


def _status(row):
    for stage, failure in (('convert', 'conversion_failed'), ('compile', 'build_failed'), ('run', 'execution_failed')):
        if row.get(stage, {}).get('status'):
            return failure
    if row['correct'] < row['checked']:
        return 'execution_difference'
    return 'missing_reference' if row['checked'] != row['targets'] else 'pass'


def _measure(row):
    samples = row['samples_ns']
    _require(len(samples) == 6 and all(map(_positive, samples))
             and row['first_ns'] == samples[0] and row['warm_ns'] == median(samples[1:]), 'Invalid fixed replay samples')
    values = dict(zip(SAMPLE_METRICS, (row['convert']['ms'], row['convert']['peak_mib'], samples[0] / 1e6,
                  median(samples[1:]) / 1e6, row['run']['peak_mib'], row['run']['ms'], row['source_bytes'],
                  row['package_bytes']), strict=True))
    if 'compile' in row:
        values.update(dict(zip(RUST_METRICS, (row['compile']['ms'], row['compile']['peak_mib'],
                                             row['executable_bytes']), strict=True)))
    return values


def _sample_totals(workbooks, subset):
    return {engine: {key: (max if key.endswith('peak_mib') else median)(book[engine]['metrics'][key]
                                                                      for book in workbooks if book['id'] in subset)
                     for key in (*SAMPLE_METRICS, *RUST_METRICS) if engine == 'rust' or key in SAMPLE_METRICS}
            for engine in ENGINES} if subset else {}


def _selector(pair_dir, interleaved):
    original = _json(pair_dir / 'ratios.json')['selector_measurements']['candidate']
    results = {}
    for engine in ('python', 'rust'):
        name = ENGINES[engine]
        paired = interleaved['pairs']['1'][name]['rows']
        record = paired['candidate']
        _require(record['generated_sha256'] == original[name]['generated_sha256'] == paired['baseline']['generated_sha256']
                 and record['program_sha256'] == paired['baseline']['program_sha256'], 'Different selector artifacts')
        # The interleaved replay writes its evidence only after switch and invalid-input assertions pass.
        results[engine] = {key: record[key] for key in ('checked', 'workers', 'maximum', 'samples_s', 'peaks_mib')} | {
            'replay_rows': interleaved['rows_per_round'], 'replay_columns': interleaved['columns'],
            'source_bytes': original[name]['source_bytes'], 'switch_verified': True, 'invalid_values_refused': True,
        }
    return results


def _cuda(raw, fallback, driver, excel):
    _require(raw['reconciliation'] == [0, 0] and len(raw['cases']) == raw['batch_size'] == 2
             and raw['copies'] == 1 and raw['toolchain']['backend'] == 'cuda', 'Wrong CUDA experiment')
    _require(fallback['backend'] == 'cpu' and fallback['timing']['kernel_count'] == 0
             and fallback['status'] == 'pass', 'Missing CPU fallback evidence')
    cases = raw['sample_results']
    _require(all(len(case['targets']) == 2 and len(case['cells']) == 6 for case in cases), 'Wrong CUDA targets')
    cpu, device = raw['cpu'], raw['cuda']
    return {'workbook_sha256': raw['workbook_sha256'], 'scenario_count': raw['batch_size'],
            'target_count': sum(len(case['targets']) for case in cases),
            'formula_count': sum(len(case['cells']) for case in cases), 'mismatches': raw['reconciliation'],
            'versions': {'python': raw['python'].split()[0], 'excel': excel, 'driver': driver,
                         **{key: raw['toolchain'][key] for key in ('device', 'device_bytes', 'compute_capability',
                                                                   'pytorch', 'cuda_toolkit', 'compiler')}},
            'fallback': {'executor': 'cpu', **{key: fallback['timing'][key] for key in ('kernel_count', 'end_to_end_seconds')}},
            'python': {'host_bytes': cpu['host_bytes'], 'host_scope': cpu['host_scope'],
                       'setup_seconds': cpu['setup_seconds'], 'binding_seconds': cpu['asset_and_request_binding_seconds'],
                       'seconds': [run['end_to_end_seconds'] for run in cpu['samples']]},
            'device': {key: device[key] for key in ('host_bytes', 'host_scope', 'peak_device_allocated_bytes',
                                                   'lowering_seconds', 'device_setup_seconds')} |
                      {'samples': [{key: row[key] for key in CUDA_METRICS} for row in device['samples']]}}


def build(pair_dir, ruby_dir, gpu, fallback, gpu_three, fallback_three, interleaved, books, *, baseline,
          candidate_tree, wheel_sha256, driver, excel, rust, date):
    workbooks = []
    previous = []
    for index, book in enumerate(books, 1):
        if not book['checked']:
            continue
        public = {key: book[key] for key in ('input_sha256', 'targets', 'checked')}
        workbook = {'id': index, **public}
        before = {}
        for engine, name in ENGINES.items():
            row = _json(ruby_dir / f'{index:02d}-ruby.json' if engine == 'ruby'
                        else pair_dir / f'{index:02d}-{name}-candidate.json')
            _require(all(row[key] == value for key, value in public.items()), 'Frozen input differs')
            refs = tuple(row[key] for key in ('target_file_sha256', 'reference_file_sha256', 'missing_reference'))
            if engine == 'python':
                reference = refs
            else:
                _require(refs == reference, 'Frozen targets or references differ')
            status = _status(row)
            item = {'status': status, 'correct': row.get('correct', 0)}
            if status == 'pass':
                item['metrics'] = _measure(row)
            workbook[engine] = item
            if engine != 'ruby':
                old = _json(pair_dir / f'{index:02d}-{name}-baseline.json')
                _require(all(old[key] == value for key, value in public.items())
                         and tuple(old[key] for key in ('target_file_sha256', 'reference_file_sha256', 'missing_reference')) == refs
                         and set(old.get('correct_targets', ())) <= set(row.get('correct_targets', ())),
                         'Previously correct targets lost or changed')
                before[engine] = {'status': _status(old), 'correct': old.get('correct', 0)}
        workbooks.append(workbook)
        previous.append(before)
    subset = [book['id'] for book in workbooks if all(book[engine]['status'] == 'pass' for engine in ENGINES)]
    toolchain = _json(ruby_dir / 'toolchain.json')
    return {'schema_version': 'issue132.v1', 'date': date, 'baseline': baseline, 'candidate_tree': candidate_tree,
            'ruby_wheel_sha256': wheel_sha256, 'scope': _scope(workbooks), 'workbooks': workbooks,
            'coverage': _coverage(workbooks, ENGINES), 'baseline_coverage': _coverage(previous, ('python', 'rust')),
            'matched': {'workbook_ids': subset, 'metrics': _sample_totals(workbooks, subset)},
            'selector': _selector(pair_dir, interleaved), 'cuda': _cuda(gpu, fallback, driver, excel),
            'cuda_three_arrays': _cuda(gpu_three, fallback_three, driver, excel),
            'environment': {'python': toolchain['python'], 'ruby': toolchain['ruby'], 'rust': rust,
                            'system': toolchain['system'], 'logical_cpu_affinity': toolchain['logical_cpu_affinity'],
                            'cpu': 'Intel Core Ultra 7 265KF'}}


def validate(data, books):
    _require(data['schema_version'] == 'issue132.v1' and re.fullmatch(r'20\d{2}-\d{2}-\d{2}', data['date'])
             and re.fullmatch(r'[a-f0-9]{40}', data['baseline'])
             and re.fullmatch(r'[a-f0-9]{40}', data['candidate_tree'])
             and re.fullmatch(r'[a-f0-9]{64}', data['ruby_wheel_sha256']), 'Invalid backend evidence identity')
    rows = data['workbooks']
    frozen = [(index, book) for index, book in enumerate(books, 1) if book['checked']]
    _require(len(rows) == len(frozen) == 23 and data['scope'] == _scope(rows)
             and tuple(data['scope'][key] for key in ('targets', 'comparable', 'missing_reference')) == (16478, 16475, 3),
             'Incomplete frozen backend coverage')
    for row, (index, book) in zip(rows, frozen, strict=True):
        _require(row.keys() == {'id', 'input_sha256', 'targets', 'checked', *ENGINES} and row['id'] == index
                 and all(row[key] == book[key] for key in ('input_sha256', 'targets', 'checked')), 'Wrong frozen workbook')
        for engine in ENGINES:
            result = row[engine]
            status, correct = result['status'], result['correct']
            _require(status in STATUSES and type(correct) is int and 0 <= correct <= row['checked'], 'Invalid workbook outcome')
            if status == 'pass':
                metrics = result['metrics']
                _require(result.keys() == {'status', 'correct', 'metrics'} and correct == row['targets']
                         and metrics.keys() == {*SAMPLE_METRICS, *(RUST_METRICS if engine == 'rust' else ())}
                         and all(map(_positive, metrics.values())) and metrics['source_bytes'] <= metrics['package_bytes'],
                         'Invalid successful backend replay')
            else:
                _require(result.keys() == {'status', 'correct'} and (
                    correct == row['checked'] < row['targets'] if status == 'missing_reference' else
                    correct < row['checked'] if status == 'execution_difference' else correct == 0), 'Invalid failed backend replay')
    _require(data['coverage'] == _coverage(rows, ENGINES), 'Backend coverage totals differ')
    for engine in ('python', 'rust'):
        previous = data['baseline_coverage'][engine]
        _require(previous['outcomes']['pass'] == 18 <= data['coverage'][engine]['outcomes']['pass']
                 and previous['correct'] <= data['coverage'][engine]['correct'], 'Lost established backend coverage')
    subset = [row['id'] for row in rows if all(row[engine]['status'] == 'pass' for engine in ENGINES)]
    _require(data['matched'] == {'workbook_ids': subset, 'metrics': _sample_totals(rows, subset)}, 'Unmatched timing subset')
    for record in data['selector'].values():
        _require((record['replay_rows'], record['replay_columns'], record['checked'], record['workers']) == (30000, 27, 750000, 12)
                 and 0 <= record['maximum'] <= 1e-6 and record['switch_verified'] and record['invalid_values_refused']
                 and all(len(record[key]) == 6 and all(map(_positive, record[key])) for key in ('samples_s', 'peaks_mib')),
                 'Invalid selector evidence')
    _validate_cuda(data['cuda'], 8)
    _validate_cuda(data['cuda_three_arrays'], 6)


def _validate_cuda(cuda, reads):
    _require((cuda['scenario_count'], cuda['target_count'], cuda['formula_count'], cuda['mismatches']) == (2, 4, 12, [0, 0])
             and cuda['fallback']['executor'] == 'cpu' and cuda['fallback']['kernel_count'] == 0
             and _positive(cuda['fallback']['end_to_end_seconds']) and len(cuda['python']['seconds']) == 6
             and all(map(_positive, cuda['python']['seconds'])), 'Incomplete CUDA and CPU evidence')
    samples = cuda['device']['samples']
    _require(len(samples) == 6 and _positive(samples[0]['first_kernel_call_seconds'])
             and samples[0]['cuda_compute_seconds'] == 0, 'Missing first synchronized CUDA sample')
    for index, row in enumerate(samples):
        _require(row.keys() == set(CUDA_METRICS)
                 and (row['kernel_count'], row['host_to_device_bytes'], row['device_to_host_bytes'],
                      row['device_tensor_peak_bytes']) == (1, 16 * reads, 16, 16 * (reads + 1))
                 and all(_positive(row[key]) for key in ('end_to_end_seconds', 'cpu_compute_seconds',
                                                        'host_to_device_seconds', 'device_to_host_seconds'))
                 and (index == 0 or (row['first_kernel_call_seconds'] == 0 and _positive(row['cuda_compute_seconds']))),
                 'Invalid synchronized CUDA sample')


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    for name in ('pair-dir', 'ruby-dir', 'gpu', 'fallback', 'gpu-three', 'fallback-three', 'interleaved', 'output'):
        parser.add_argument('--' + name, type=Path, required=True)
    for name in ('baseline', 'candidate-tree', 'wheel-sha256', 'driver', 'excel', 'rust', 'date'):
        parser.add_argument('--' + name, required=True)
    args = parser.parse_args()
    books = _json(Path(__file__).resolve().parents[1] / 'expanded/measurements.json')['samples']
    data = build(args.pair_dir, args.ruby_dir, _json(args.gpu), _json(args.fallback), _json(args.gpu_three),
                 _json(args.fallback_three), _json(args.interleaved), books,
                 baseline=args.baseline, candidate_tree=args.candidate_tree, wheel_sha256=args.wheel_sha256,
                 driver=args.driver, excel=args.excel, rust=args.rust, date=args.date)
    validate(data, books)
    args.output.write_text(json.dumps(data, ensure_ascii=False, allow_nan=False, indent=2) + '\n',
                           encoding='utf-8', newline='\n')


if __name__ == '__main__':
    main()
