"""Emit one runtime-bound Rust evaluator using the #59 formula lowering and runtime."""

import json
import os
from pathlib import Path
import shutil
import subprocess
import time

from design import PERIODS, PROJECTION, RATES, SCALARS, TARGETS, digest
from excel_to_act.steps.step4 import rust_project


HERE = Path(__file__).resolve().parent
ROOT = HERE.parents[2]
ENGINE = Path(rust_project.__file__).resolve().parent


def generation_inputs(root):
    prepared = ['term-life-issue71.xlsx', 'trace.json', 'generated/bundle/input_layout.json']
    generators = [
        Path(__file__),
        HERE / "rust_batch.rs",
        HERE.parent / "issue71_cpu/design.py",
        ROOT / "tests/excel_parity_support.py",
        ENGINE.parent / "step3/operators.py",
        ENGINE.parent / "scalar_arithmetic.py",
        *(
            ENGINE / name
            for name in (
                "rust_project.py",
                "rust_runtime.rs",
                "modular_runtime.py",
                "rust_mod.rs",
                "rust_Cargo.lock",
                "exact_case_schedule.py",
            )
        ),
    ]
    return {'prepared': {name: digest(root / name) for name in prepared},
            'generators': {path.relative_to(ROOT).as_posix(): digest(path) for path in generators}}


def source(root):
    from excel_parity_support import source_programs

    layout = json.loads((root / 'generated/bundle/input_layout.json').read_bytes())
    trace = json.loads((root / 'trace.json').read_bytes())
    names = list(TARGETS)
    plan = {'order': [names[0], *PROJECTION, *names[1:]],
            'recurrences': [{'objects': list(PROJECTION)}]}
    cells, slots = rust_project._scheduled_cells(plan, layout['formula_cells'], trace['edges'])
    programs = source_programs(trace)
    if len(slots) != len(cells) or set(slots) != set(programs):
        raise ValueError('Rust schedule differs from the frozen formula trace')
    bindings = rust_project.scalar_bindings(layout, {'fixed_raw_bindings': []}, cells)
    keys = [*SCALARS, *RATES]
    raw = {bindings[name, ()]: index for index, name in enumerate(SCALARS)}
    raw.update({bindings[name, (i,)]: len(SCALARS) + col * PERIODS + i
                for col, name in enumerate(RATES) for i in range(PERIODS)})
    clocks = {bindings['period', (i,)]: i + 1 for i in range(PERIODS)}

    def read(address):
        if address in slots:
            return f'values[{slots[address]}]'
        if address in raw:
            return f'raw[{raw[address]}]'
        if address in clocks:
            return rust_project._literal(clocks[address])
        raise ValueError(f'Unbound Rust source address {address}')

    def named(name):
        spec = layout['named_bindings'][name.casefold()]
        return read(bindings[spec['variable_id'], tuple(spec['indices'])])

    def lower(node):
        return rust_project._expression(node, read, named)

    def emit(cell):
        node = programs[cell['address']]
        if cell['variable_id'] != 'present_value':
            return lower(node)
        kind, op, cash, (power_kind, power_op, rate, period) = node
        if (kind, op, power_kind, power_op) != ('binary', '/', 'binary', '^'):
            raise ValueError('Rust power adapter expects the frozen present-value formula')
        return f'binary("/", {lower(cash)}, binary("^", {lower(rate)}, {lower(period)}))'

    template = rust_project._value_runtime((ENGINE / 'rust_runtime.rs').read_text(encoding='utf-8'))
    entry = 'fn execute() -> Result<(), String> {'
    if template.count(entry) != 1:
        raise ValueError('The #59 runtime changed. Check the research adapter.')
    runtime = template.split(entry)[0] + rust_project.mod_source()
    selectors = ', '.join(map(rust_project._string, sorted(TARGETS)))
    inputs = ', '.join(map(rust_project._string, keys))
    outputs = ', '.join(read(bindings[layout['target_bindings'][name], ()]) for name in sorted(TARGETS))
    return '\n'.join([runtime, f'const PERIODS: usize = {PERIODS};',
                      f'const FORMULAS: usize = {len(cells)};', f'const TARGETS: &[&str] = &[{selectors}];',
                      f'const INPUTS: &[&str] = &[{inputs}];',
                      'fn evaluate(raw: &[Value]) -> [Value; 6] {',
                      '    let mut values: Vec<Value> = Vec::with_capacity(FORMULAS);',
                      *(f'    values.push({emit(cell)});' for cell in cells),
                      '    std::hint::black_box(&values);', f'    [{outputs}]', '}',
                      (HERE / 'rust_batch.rs').read_text(encoding='utf-8')])


def build(root):
    cargo, rustc = shutil.which('cargo'), shutil.which('rustc')
    if not cargo or not rustc:
        raise ValueError('Put the local Rust cargo and rustc executables on PATH')
    project = root / 'rust'
    (project / 'src').mkdir(parents=True, exist_ok=False)
    started = time.perf_counter()
    inputs = generation_inputs(root)
    (project / 'src/main.rs').write_text(source(root), encoding='utf-8', newline='\n')
    (project / 'Cargo.toml').write_text(
        '[package]\nname = "excel-to-act-model"\nversion = "0.1.0"\nedition = "2021"\n\n'
        '[dependencies]\nserde_json = { version = "=1.0.145", features = ["raw_value", "float_roundtrip"] }\n',
        encoding='utf-8', newline='\n')
    shutil.copyfile(ENGINE / 'rust_Cargo.lock', project / 'Cargo.lock')
    generation_seconds = time.perf_counter() - started
    command = [cargo, 'build', '--locked', '--release', '--target-dir', str(project / 'build')]
    started = time.perf_counter()
    with (project / 'build.log').open('wb') as log:
        subprocess.run(command, cwd=project, stdout=log, stderr=subprocess.STDOUT,
                       env={**os.environ, 'RUSTC': rustc}, check=True)
    build_seconds = time.perf_counter() - started
    binary = project / 'build/release' / ('excel-to-act-model.exe' if os.name == 'nt' else 'excel-to-act-model')
    return {'binary': binary.relative_to(root).as_posix(), 'binary_sha256': digest(binary),
            'cargo': subprocess.check_output([cargo, '-V'], text=True).strip(),
            'rustc': subprocess.check_output([rustc, '-vV'], text=True).strip(), 'command': command,
            'generation_seconds': generation_seconds, 'build_seconds': build_seconds, 'generation_inputs': inputs,
            'source_files': {name: digest(project / name)
                             for name in ('Cargo.toml', 'Cargo.lock', 'src/main.rs')}}
