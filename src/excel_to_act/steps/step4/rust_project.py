"""Lower the reviewed finite CPU plan to a standalone Rust crate."""

import math
from pathlib import Path

from openpyxl.utils.cell import get_column_letter

from excel_to_act.steps import conversion_workflow as workflow
from excel_to_act.steps.step3.calculation import ExcelError, _parse_reference
from excel_to_act.steps.step4.modular_compiler import _address_key


def _string(value):
    return '"' + ''.join(f'\\u{{{ord(char):x}}}' if not char.isprintable() else
                         '\\' + char if char in '\\"' else char for char in value) + '"'


def _literal(value):
    if value is None:
        return 'Blank'
    if isinstance(value, bool):
        return 'Boolean(true)' if value else 'Boolean(false)'
    if type(value) in (int, float) and math.isfinite(value):
        return f'Number({float(value)!r})'
    if isinstance(value, ExcelError):
        return f'Error({_string(value.code)})'
    if isinstance(value, dict) and value.keys() == {'excel_error'}:
        return f'Error({_string(value["excel_error"])})'
    raise ValueError('the CPU subset requires a finite number, boolean, blank or Excel error')


def _range_cells(ref):
    if ref.min_col != ref.max_col and ref.min_row != ref.max_row:
        raise ValueError(f'only a one-dimensional SUM range is supported: {ref.address}')
    return [f'{ref.sheet.casefold()}!{get_column_letter(col)}{row}'
            for row in range(ref.min_row, ref.max_row + 1)
            for col in range(ref.min_col, ref.max_col + 1)]


def _expression(node, read, name):
    kind, *args = node
    if kind == 'literal':
        return _literal(args[0])
    if kind == 'name':
        return name(args[0])
    if kind == 'reference' and args[0].single:
        return read(_address_key(args[0].address))
    if kind == 'unary' and args[0] in ('+', '-', '%'):
        return f'unary({_string(args[0])}, {_expression(args[1], read, name)})'
    if kind == 'binary' and args[0] in ('+', '-', '*', '/', '=', '<>', '<', '<=', '>', '>='):
        op, left, right = args
        return f'binary({_string(op)}, {_expression(left, read, name)}, {_expression(right, read, name)})'
    if kind == 'call':
        op, children = args[:2]
        if op == 'SUM' and len(children) == 1 and children[0][0] == 'reference':
            return 'sum(&[' + ', '.join(map(read, _range_cells(children[0][1]))) + '])'
        if op in ('IF', 'IFERROR', 'IFNA'):
            first, second, *rest = [_expression(child, read, name) for child in children]
            if op == 'IF':
                no = rest[0] if rest else 'Boolean(false)'
                return f'match truth({first}) {{ Ok(true) => {second}, Ok(false) => {no}, Err(e) => e }}'
            error = 'Error(_)' if op == 'IFERROR' else 'Error("#N/A")'
            return f'match {first} {{ {error} => {second}, value => value }}'
    detail = args[0] if kind in ('call', 'binary', 'unary') else kind
    raise ValueError(f'unsupported Rust operation {detail}; inspect this calculation in the execution plan')


def _scheduled_cells(plan, formulas, edges):
    order = {key: index for index, key in enumerate(plan['order'])}
    groups = {key: group['objects'][0] for group in plan['recurrences'] for key in group['objects']}

    def key(cell):
        owner = cell['variable_id']
        group = groups.get(owner)
        indices = cell['indices']
        if owner not in order or len(indices) > 1 or cell['role'] != 'ordinary_formula':
            raise ValueError(f'{owner} at {cell["address"]}: unsupported Rust shape or formula binding')
        if group and len(indices) != 1:
            raise ValueError(f'{owner} at {cell["address"]}: ordered recurrence requires one logical row axis')
        return order[group or owner], indices[0] if indices else 0, order[owner], cell['address']

    cells = sorted(formulas, key=key)
    slots = {cell['address']: index for index, cell in enumerate(cells)}
    for edge in edges:
        consumer = _address_key(edge['consumer'])
        if consumer not in slots:
            continue
        owner = cells[slots[consumer]]['variable_id']
        ref = _parse_reference(edge['prerequisite'], '')
        try:
            prerequisites = _range_cells(ref) if ref and ref.sheet else []
        except ValueError as exc:
            raise ValueError(f'{owner} at {consumer}: {exc}') from exc
        for prerequisite in prerequisites:
            if prerequisite in slots and slots[consumer] <= slots[prerequisite]:
                raise ValueError(f'{owner} at {consumer}: reviewed row order reads {prerequisite} before it is available')
    return cells, slots


def _case_source(plan, layout, case, programs, number):
    cells, slots = _scheduled_cells(plan, case['metadata']['formula_cells'], case['trace']['edges'])
    raw = {_address_key(record['address']): (record['address'], record['value']) for record in case['trace']['cells']
           if record['role'] == 'source_value'}

    def source_literal(address, value):
        try:
            return _literal(value)
        except (ValueError, TypeError, OverflowError) as exc:
            raise ValueError(f'Case {case["id"]}, source {address}: {exc}') from exc

    for item in case['raw_request']['input_overrides']:
        qualified = item['qualified_address']
        address = _address_key(qualified)
        value = item['value']
        if address in raw and source_literal(*raw[address]) != source_literal(qualified, value):
            raise ValueError(f'Case {case["id"]}, source {qualified}: approved raw input differs from the case trace')
        raw[address] = (qualified, value)
    bindings = {(item['variable_id'], tuple(item['indices'])): item['address']
                for item in (*layout['raw_bindings'], *case['metadata']['fixed_raw_bindings'], *cells)}
    names = case['metadata']['named_bindings']
    lines = [f'fn run_{number}() -> Result<Vec<Value>, String> {{', '    let mut values: Vec<Value> = Vec::new();']

    def read(address):
        if address in slots:
            return f'read(&values, {slots[address]}, {_string(address)})?'
        if address in raw:
            return source_literal(*raw[address])
        return f'missing({_string(address)})?'

    def named(name):
        spec = names.get(name.casefold(), {})
        if spec.get('kind') == 'source_literal':
            return read(spec['address'])
        if spec.get('kind') in ('variable', 'coordinate'):
            address = bindings.get((spec['variable_id'], tuple(spec.get('indices', []))))
            if address is not None:
                return read(address)
        raise ValueError(f'unsupported or unbound scalar name: {name}')

    for cell in cells:
        owner, address = cell['variable_id'], cell['address']
        try:
            expression = _expression(programs[address], read, named)
        except (ValueError, KeyError) as exc:
            raise ValueError(f'{owner} at {address}: {exc}') from exc
        lines.append(f'    values.push({expression});')
    targets = []
    for selector, variable in layout['target_bindings'].items():
        indices = tuple(layout.get('target_indices', {}).get(selector, []))
        address = bindings.get((variable, indices))
        if address is None or address not in (raw.keys() | slots.keys()):
            raise ValueError(f'{variable}: output {selector} has no bound scalar value in case {case["id"]}')
        targets.append(read(address))
    lines += ['    Ok(vec![' + ', '.join(targets) + '])', '}']
    return '\n'.join(lines)


def write_project(project, plan, layout, cases, programs):
    """Hash-bound request files select inputs and formula coordinates, never results."""
    sources = [_case_source(plan, layout, case, programs, i) for i, case in enumerate(cases)]
    project.mkdir(parents=True)
    (project / 'src').mkdir()
    (project / 'requests').mkdir()
    (project / 'Cargo.toml').write_text(
        '[package]\nname = "excel-to-act-model"\nversion = "0.1.0"\nedition = "2021"\n\n'
        '[dependencies]\nserde_json = { version = "=1.0.145", features = ["raw_value"] }\n',
        encoding='utf-8', newline='\n')
    lock = Path(__file__).with_name('rust_Cargo.lock').read_text(encoding='utf-8')
    (project / 'Cargo.lock').write_text(lock, encoding='utf-8', newline='\n')
    dispatch = []
    for i, case in enumerate(cases):
        (project / f'requests/{i}.json').write_bytes(case['request'])
        dispatch.append(f'    if same_request(request, parse_request(include_bytes!("../requests/{i}.json"))?)'
                        '.map_err(|error| format!("Invalid request JSON: {error}"))? {'
                        f' return Ok(({_string(case["id"])}, run_{i}()?)); }}')
    selectors = ', '.join(_string(key) for key in layout['target_bindings'])
    sources += [f'const TARGETS: &[&str] = &[{selectors}];',
                'fn approved(request: &Json) -> Result<(&\'static str, Vec<Value>), String> {',
                *dispatch, '    Err("Request values do not match an approved frozen case.".into())', '}']
    template = Path(__file__).with_name('rust_runtime.rs').read_text(encoding='utf-8')
    (project / 'src/main.rs').write_text(template + '\n'.join(sources) + '\n',
                                         encoding='utf-8', newline='\n')
    return {path.relative_to(project).as_posix(): workflow.hash_file(path)
            for path in sorted(project.rglob('*')) if path.is_file()}
