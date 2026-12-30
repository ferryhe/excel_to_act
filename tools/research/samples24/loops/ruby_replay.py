"""Six independent recalculations in each new Ruby process, from an installed wheel."""

import hashlib
from importlib.metadata import distribution
import json
import os
from pathlib import Path
import platform
import shutil
from statistics import median
import subprocess
import sys
from tempfile import TemporaryDirectory

from replay import ROOT, matches, prepare, timed, write_json

REPO = Path(__file__).resolve().parents[4]
RUBY_RUN = '''
require_relative './model.rb'
request = JSON.parse(File.read('requests/0.json'))
6.times do
  start = Process.clock_gettime(Process::CLOCK_MONOTONIC, :nanosecond)
  result = run_model(request)
  elapsed = Process.clock_gettime(Process::CLOCK_MONOTONIC, :nanosecond) - start
  puts JSON.generate([elapsed, result])
end
'''


def convert(source):
    from excel_to_act.steps.step4 import ruby_project
    from excel_parity_support import read_source, source_programs
    from tools.research.samples24.project_replay import bound_projection

    installed = Path(distribution('excel-to-act').locate_file('excel_to_act')).resolve()
    assert Path(ruby_project.__file__).resolve().is_relative_to(installed), 'Install the project wheel before replay.'
    assert not installed.is_relative_to(REPO), 'Ruby replay requires an installed wheel outside the checkout.'
    targets = json.loads(Path('targets.json').read_bytes())
    _, trace = read_source(source, targets, complete_arrays=True)
    ruby_project.write_model(Path('ruby'), None, *bound_projection(trace, source_programs(trace), targets))


def sample(work, index, book):
    source, source_sha, targets, expected = prepare(work, index, book)
    private = Path(os.environ['ISSUE121_DATA']) / 'data' / str(index)
    row = {'id': index, 'input_sha256': source_sha, 'checked': book['checked'], 'targets': len(targets),
           'target_file_sha256': hashlib.sha256((private / 'targets.json').read_bytes()).hexdigest(),
           'reference_file_sha256': hashlib.sha256((private / 'base.json').read_bytes()).hexdigest(),
           'missing_reference': [address for address in targets if address not in expected]}
    row['convert'] = timed([sys.executable, __file__, 'convert', source.name], work, 'convert')
    if 'status' in row['convert']:
        row.update(status='conversion_failed', correct=0)
        return row
    source.unlink()
    assert not list(work.glob('*.xls*'))
    output = work / 'ruby'
    row['source_bytes'] = (output / 'model.rb').stat().st_size
    row['package_bytes'] = sum(path.stat().st_size for path in output.rglob('*') if path.is_file())
    ruby = shutil.which('ruby')
    assert ruby, 'Ruby is required'
    row['run'] = timed([ruby, '-e', RUBY_RUN], output, 'run')
    if 'status' in row['run']:
        row.update(status='execution_failed', correct=0)
        return row
    runs = [json.loads(line) for line in (output / 'run.log').read_text(encoding='utf-8').splitlines()]
    assert len(runs) == 6 and all(elapsed > 0 and result['case_id'] == 'base'
                                  and result['schema_version'] == 'excel_to_act.ruby_result.v1'
                                  and set(targets) == result['targets'].keys() for elapsed, result in runs)
    correct = [address for address in targets if address in expected and all(
        matches(expected[address], result['targets'][address]) for _, result in runs)]
    samples = [elapsed for elapsed, _ in runs]
    status = ('execution_difference' if len(correct) != row['checked'] else
              'missing_reference' if row['missing_reference'] else 'pass')
    row.update(status=status, correct=len(correct), correct_targets=correct, samples_ns=samples,
               first_ns=samples[0], warm_ns=median(samples[1:]))
    return row


def main(out, selected):
    from excel_to_act.steps.step4 import ruby_project

    out.mkdir(exist_ok=True)
    metadata = {'python': platform.python_version(), 'ruby': subprocess.check_output(['ruby', '--version'], text=True).strip(),
                'system': platform.platform(), 'logical_cpu_affinity': sorted(os.sched_getaffinity(0)),
                'distribution': distribution('excel-to-act').version,
                'module_sha256': hashlib.sha256(Path(ruby_project.__file__).read_bytes()).hexdigest(),
                'runtime_sha256': hashlib.sha256(Path(ruby_project.__file__).with_name('ruby_runtime.rb').read_bytes()).hexdigest()}
    toolchain = out / 'toolchain.json'
    if toolchain.exists():
        assert json.loads(toolchain.read_bytes()) == metadata, 'Use a new output for a changed runtime or toolchain.'
    else:
        write_json(toolchain, metadata)
    books = json.loads((Path(os.environ['ISSUE121_DATA']) / 'original.json').read_bytes())['samples']
    for index, book in enumerate(books, 1):
        if not book['checked'] or selected and index not in selected:
            continue
        path = out / f'{index:02d}-ruby.json'
        if path.exists():
            row = json.loads(path.read_bytes())
            assert row['input_sha256'] == book['input_sha256']
        else:
            with TemporaryDirectory(dir=out) as directory:
                row = sample(Path(directory), index, book)
            write_json(path, row)
        print(index, row['status'], row['correct'], '/', row['targets'], flush=True)


if __name__ == '__main__':
    sys.path.extend([str(REPO), str(REPO / 'tests')])
    if sys.argv[1] == 'convert':
        convert(Path(sys.argv[2]))
    else:
        main(ROOT / sys.argv[1], set(map(int, sys.argv[2:])))
