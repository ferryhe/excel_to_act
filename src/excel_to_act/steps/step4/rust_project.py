"""Lower the reviewed finite CPU plan to a standalone Rust crate."""

from bisect import bisect_left
from collections import Counter, defaultdict
from functools import lru_cache, partial
import json
import math
from pathlib import Path

from openpyxl.utils.cell import coordinate_to_tuple
from openpyxl.utils.datetime import MAC_EPOCH, WINDOWS_EPOCH

from excel_to_act.steps import conversion_workflow as workflow
from excel_to_act.steps.step3.calculation import ExcelError
from excel_to_act.steps.step3.operators import (
    DATE_FUNCTIONS, FINITE_BINARY, FINITE_UNARY, finite_scalar_call, materializes_scalar_formula, reference_sum,
    reference_sumproduct,
)
from excel_to_act.steps.step4.exact_case_schedule import checked_cell_order, range_cells, scalar_bindings, scheduled_cells
from excel_to_act.steps.step4.modular_compiler import _address_key, _ast_skeleton
from excel_to_act.steps.step4.modular_runtime import count_argument


_DATE_SYSTEMS = {WINDOWS_EPOCH.isoformat(): 'false', MAC_EPOCH.isoformat(): 'true'}


def _string(value):
    return '"' + ''.join(f'\\u{{{ord(char):x}}}' if not char.isprintable() else
                         '\\' + char if char in '\\"' else char for char in value) + '"'


def _literal(value, features=None):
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
    if isinstance(value, str):
        if features is not None:
            features.add('text')
        return f'Text(Rc::from({_string(value)}))'
    raise ValueError('the CPU subset requires a finite number, boolean, text, blank or Excel error')


def _count_argument(node, emit, read, count_cells, epoch):
    kind, value = node[:2]
    if kind in {'reference', 'columns'}:
        reads = () if count_cells is None else count_cells(value)
        return 'count_references(&[' + ', '.join(map(read, reads)) + '])'
    if kind == 'literal':
        return str(count_argument(value, epoch=epoch))
    if node[:2] == ('call', 'IF') and len(node[2]) in (2, 3):
        test, *arms = node[2]
        counts = [_count_argument(arm, emit, read, count_cells, epoch) for arm in arms]
        no = counts[1] if len(counts) == 2 else '1'
        return f'match truth({emit(test)}) {{ Ok(true) => {counts[0]}, Ok(false) => {no}, Err(_) => 0 }}'
    if kind == 'name':
        raise ValueError('COUNT requires a directly bound reference or a scalar value argument')
    operand = emit(node)
    if kind == 'call' and value in {'IFERROR', 'IFNA'}:
        operand = f'materialize_scalar({operand})'
    return f'count_value({operand})'


def _expression(node, read, name, features=None, *, epoch=None, count_cells=None):
    kind, *args = node
    if kind == 'literal':
        return _literal(args[0], features)
    if kind == 'name':
        return name(args[0])
    if kind == 'reference' and args[0].single:
        return read(_address_key(args[0].address))
    if kind == 'unary' and args[0] in FINITE_UNARY:
        value = _expression(args[1], read, name, features, epoch=epoch, count_cells=count_cells)
        return f'unary({_string(args[0])}, {value})'
    if kind == 'binary' and args[0] in FINITE_BINARY:
        op, left, right = args
        operands = ', '.join(_expression(child, read, name, features, epoch=epoch, count_cells=count_cells)
                             for child in (left, right))
        if op == '&':
            if features is not None:
                features.add('text')
            return f'concatenate({operands})'
        helper = 'comparison' if op in {'=', '<>', '<', '<=', '>', '>='} else 'binary'
        return f'{helper}({_string(op)}, {operands})'
    if kind == 'call' and (product := reference_sumproduct(*args[:2])):
        if features is not None:
            features.add('sumproduct')
        refs, pairs = product
        rectangles = ['&[' + ', '.join(map(read, range_cells(ref, vector_only=False))) + ']' for ref in refs]
        size = 'None' if pairs is None else f'Some({pairs})'
        return f'reference_sumproduct({size}, {", ".join(rectangles)})'
    if kind == 'call' and finite_scalar_call(*args[:2]):
        op, children = args[:2]
        emit = partial(_expression, read=read, name=name, features=features, epoch=epoch, count_cells=count_cells)
        if op in DATE_FUNCTIONS:
            if epoch not in _DATE_SYSTEMS:
                raise ValueError('date functions require a bound 1900 or 1904 workbook date system')
            if features is not None:
                features.update(('date', 'numeric_text'))
            mac = _DATE_SYSTEMS[epoch]
            return f'excel_date({_string(op)}, {mac}, &[' + ', '.join(map(emit, children)) + '])'
        if op in {'MATCH', 'ROWS', 'COUNT'}:
            if features is not None:
                features.update(('reference', 'numeric_text'))
            if op == 'ROWS':
                ref = children[0][1]
                return f'Number({ref.max_row - ref.min_row + 1}.0)'
            if op == 'MATCH':
                key = emit(children[0])
                vector = ', '.join(map(read, range_cells(children[1][1])))
                return f'match {key} {{ Error(code) => Error(code), key => exact_match(key, &[{vector}])? }}'
            counts = ', '.join(_count_argument(child, emit, read, count_cells, epoch) for child in children)
            return f'Number([{counts}].into_iter().sum::<usize>() as f64)'
        if op == 'MOD':
            left, right = map(emit, children)
            return f'binary("MOD", {left}, {right})'
        if ref := reference_sum(op, children):
            return 'sum(&[' + ', '.join(map(read, range_cells(ref))) + '])'
        first, second, *rest = map(emit, children)
        if op == 'IF':
            no = rest[0] if rest else 'Boolean(false)'
            return f'match truth({first}) {{ Ok(true) => {second}, Ok(false) => {no}, Err(e) => e }}'
        error = 'Error(_)' if op == 'IFERROR' else 'Error("#N/A")'
        return f'match {first} {{ {error} => {second}, value => value }}'
    detail = args[0] if kind in ('call', 'binary', 'unary') else kind
    raise ValueError(f'unsupported Rust operation {detail}; inspect this calculation in the execution plan')


def _scheduled_cells(plan, formulas, edges, steps=None):
    # Formal trials must still satisfy their reviewed owner plan. Research has only the trace schedule.
    if plan is not None:
        reviewed = scheduled_cells(plan, formulas, edges, backend='Rust')
        if steps is None:
            return reviewed
    elif steps is None:
        raise ValueError('missing formula schedule')
    return checked_cell_order(_step_order(steps, formulas), edges)


def _step_order(steps, cells):
    """Verify a one-to-one transfer from the reviewed coordinates to the grouped driver."""
    expected = {cell['address']: cell for cell in cells}
    seen = set()
    ordered = []
    for step in steps:
        members = []
        for rank, node in enumerate(step['nodes']):
            for _, calls in node['families']:
                for call in calls:
                    address = call['address']
                    cell = expected.get(address)
                    if (not cell or address in seen or cell['variable_id'] != call['variable_id']
                            or tuple(cell['indices']) != tuple(call['indices'])):
                        raise ValueError(f'{address}: duplicate or mismatched scheduled formula binding')
                    point = call.get('schedule_point', 0)
                    if step['loop_axis'] is not None and not (
                            step['loop_start'] <= point < step['loop_stop']
                            and tuple(cell['indices']) == (point + call['logical_offset'],)):
                        raise ValueError(f'{address}: scheduled point is outside its logical segment')
                    seen.add(address)
                    members.append((point, rank, cell))
        ordered.extend(cell for _, _, cell in sorted(members, key=lambda item: item[:2]))
    if len(seen) != len(cells):
        raise ValueError(f'{next(iter(expected.keys() - seen), "duplicate")}: incomplete formula schedule')
    return ordered


def _runs(calls, programs, operands, coordinates, scalar_inputs, reference_key):
    """A run advances by one physical row/column, with each read fixed or moving in lockstep."""
    run = []
    movement = None
    start = last = 0
    prior = previous = None
    for call in sorted(calls, key=lambda item: item.get('schedule_point', 0)):
        address = call['address']
        point = call.get('schedule_point', 0)
        skeleton = _ast_skeleton(programs[address], reference_key=reference_key)
        if 'group' in call:
            signature = (call['group'], call.get('logical_offset'), skeleton)
        else:
            # Older sealed schedules store Python function IDs and reference slots.
            bindings = tuple(None if key in scalar_inputs else key for key in call['bindings'])
            signature = (call['function_name'], bindings, call.get('logical_offset'), skeleton)
        positions = [coordinates[a] for a in (address, *operands[address])]
        if run:
            delta = [(s == t, y - r, x - c) for (s, y, x), (t, r, c) in zip(positions, previous)]
            if (signature != prior or point != last + 1 or len(positions) != len(previous)
                    or delta[0] not in ((True, 1, 0), (True, 0, 1))
                    or any(d not in (delta[0], (True, 0, 0)) for d in delta)
                    or movement is not None and movement != delta):
                yield start, run
                run = []
                movement = None
            else:
                movement = delta
        if not run:
            start = point
        run.append(address)
        last, prior, previous = point, signature, positions
    if run:
        yield start, run


def _grouped_source(steps, cells, raw, targets, programs, expression, source_literal, stats, scalar_inputs, features):
    # No prefilled formula results. None is unreadable, including in a pending snapshot.
    operands = {}
    for cell in cells:
        reads = []
        expression(cell, lambda address: reads.append(address) or '')
        operands[cell['address']] = reads

    def shape(node):
        ref = node[1]
        return ref.max_row - ref.min_row, ref.max_col - ref.min_col

    # A ROWS argument has no value slots to distinguish a growing range from a moving range.
    reference_key = shape if features is not None and 'reference' in features else None
    addresses = set(operands) | set(targets)
    for reads in operands.values():
        addresses.update(reads)
    coordinates = {a: (a.rsplit('!', 1)[0], *coordinate_to_tuple(a.rsplit('!', 1)[1])) for a in addresses}
    ordered = sorted(addresses, key=lambda a: (coordinates[a][0], coordinates[a][2], coordinates[a][1]))
    slots = {address: i for i, address in enumerate(ordered)}
    data = [f'Some({source_literal(*raw[a])})' if a in raw and a not in operands else 'None' for a in ordered]
    # Bound stack use and output code size while avoiding allocation overhead on small cases.
    small = max(len(ordered), len(targets)) <= 64
    storage = '' if small else 'vec!'
    lines = [
        '    const ADDRESSES: &[&str] = &[' + ', '.join(map(_string, ordered)) + '];',
        '    fn load(values: &[Option<Value>], index: usize) -> Result<Value, String> {',
        '        slot_value!(values[index]).map_or_else(|| missing(ADDRESSES[index]), Ok)',
        '    }',
        f'    let mut values = {storage}[' + ', '.join(data) + '];',
    ]
    by_address = {cell['address']: cell for cell in cells}
    for step in steps:
        loop = step['loop_axis'] is not None
        indent = '        ' if loop else '    '
        if loop:
            lo, hi = step['loop_start'], step['loop_stop']
            lines.append(f'    for i in {lo}..{hi} {{')
            stats['loops'] += 1
        for node in step['nodes']:
            if node['snapshot']:
                lines.append(f'{indent}let mut pending = Vec::new();')
            for _family_id, calls in node['families']:
                for start, run in _runs(calls, programs, operands, coordinates, scalar_inputs, reference_key):
                    end = start + len(run)
                    guard = loop and (start != lo or end != hi)
                    inner = indent
                    if guard:
                        lines.append(f'{indent}if ({start}..{end}).contains(&i) {{')
                        inner += '    '
                    if len(run) == 1:
                        reason = step.get('fallback', 'isolated member or variant' if loop else 'scalar')
                        stats['fallbacks'][reason] += 1
                    stats['bodies'] += 1

                    def index(addresses):
                        indices = [slots[a] for a in addresses]
                        first = indices[0]
                        if all(x == first for x in indices):
                            return str(first)
                        if all(x == first + n for n, x in enumerate(indices)):
                            return f'i + {first - start}' if first >= start else f'i - {start - first}'
                        return f'{indices}[i - {start}]'

                    destination = index(run)
                    reads = iter(zip(*(operands[a] for a in run), strict=True))
                    body = expression(by_address[run[0]], lambda _: f'load(&values, {index(next(reads))})?')
                    if node['snapshot']:
                        lines.append(f'{inner}pending.push(({destination}, {body}));')
                    else:
                        lines.append(f'{inner}values[{destination}] = Some({body});')
                    if guard:
                        lines.append(indent + '}')
            if node['snapshot']:
                lines.append(indent + 'for (slot, value) in pending.drain(..) { values[slot] = Some(value); }')
        if loop:
            lines.append('    }')
    selections = [slots[address] for address in targets]
    if small:
        lines.append('    Ok(vec![' + ', '.join(f'load(&values, {i})?' for i in selections) + '])')
    else:
        lines.append(f'    {selections}.into_iter().map(|i| load(&values, i)).collect()')
    return lines


def _case_source(plan, layout, case, programs, number, *, report=None, features=None):
    steps = case['metadata'].get('calculation_steps')
    cells, slots = _scheduled_cells(plan, case['metadata']['formula_cells'], case['trace']['edges'], steps)
    raw = {_address_key(record['address']): (record['address'], record['value']) for record in case['trace']['cells']
           if record['role'] == 'source_value'}

    def source_literal(address, value, *, validation_only=False):
        try:
            return _literal(value, None if validation_only else features)
        except (ValueError, TypeError, OverflowError) as exc:
            raise ValueError(f'Case {case["id"]}, source {address}: {exc}') from exc

    for item in case['raw_request']['input_overrides']:
        qualified = item['qualified_address']
        address = _address_key(qualified)
        value = item['value']
        if address in raw and (source_literal(*raw[address], validation_only=True)
                               != source_literal(qualified, value, validation_only=True)):
            raise ValueError(f'Case {case["id"]}, source {qualified}: approved raw input differs from the case trace')
        raw[address] = (qualified, value)
    epoch = case['metadata'].get('criteria_epoch', layout.get('criteria_epoch'))
    columns = None

    @lru_cache(maxsize=None)
    def count_cells(ref):
        nonlocal columns
        if columns is None:
            columns = defaultdict(list)
            for address in raw.keys() | slots.keys():
                sheet, local = address.rsplit('!', 1)
                row, col = coordinate_to_tuple(local)
                columns[sheet, col].append((row, address))
            for entries in columns.values():
                entries.sort()
        sheet = ref.sheet.casefold()
        addresses = []
        for col in range(ref.min_col, ref.max_col + 1):
            entries = columns.get((sheet, col), ())
            start = bisect_left(entries, (ref.min_row, ''))
            stop = bisect_left(entries, (ref.max_row + 1, ''))
            addresses.extend(address for _, address in entries[start:stop])
        return tuple(addresses)

    bindings = scalar_bindings(layout, case['metadata'], cells)
    names = case['metadata']['named_bindings']
    targets = []
    for selector, variable in layout['target_bindings'].items():
        indices = tuple(layout.get('target_indices', {}).get(selector, []))
        address = bindings.get((variable, indices))
        if address is None or address not in raw and address not in slots:
            raise ValueError(f'{variable}: output {selector} has no bound scalar value in case {case["id"]}')
        targets.append(address)

    def expression(cell, read):
        def named(name):
            spec = names.get(name.casefold(), {})
            if spec.get('kind') == 'source_literal':
                return read(spec['address'])
            if spec.get('kind') in ('variable', 'coordinate'):
                address = bindings.get((spec['variable_id'], tuple(spec.get('indices', []))))
                if address is not None:
                    return read(address)
            raise ValueError(f'unsupported or unbound scalar name: {name}')

        owner, address = cell['variable_id'], cell['address']
        try:
            program = programs[address]
            value = _expression(program, read, named, features, epoch=epoch, count_cells=count_cells)
            if materializes_scalar_formula(program, lambda _: True):
                return f'materialize_scalar({value})'
            return value
        except (ValueError, KeyError) as exc:
            raise ValueError(f'{owner} at {address}: {exc}') from exc

    stats = {'case_id': case['id'], 'members': len(cells), 'bodies': 0, 'loops': 0, 'fallbacks': Counter()}
    lines = [f'fn run_{number}() -> Result<Vec<Value>, String> {{']
    if steps and any(step['loop_axis'] is not None for step in steps):
        scalar_inputs = {variable for (variable, indices), address in bindings.items() if not indices and address in raw}
        lines.extend(_grouped_source(steps, cells, raw, targets, programs, expression, source_literal, stats,
                                     scalar_inputs, features))
    else:
        def read(address):
            if address in slots:
                return f'read(&values, {slots[address]}, {_string(address)})?'
            if address in raw:
                return source_literal(*raw[address])
            return f'missing({_string(address)})?'

        reason = 'legacy scalar schedule' if steps is None else (
            'checked cell order' if any('fallback' in step for step in steps) else 'scalar')
        stats['fallbacks'][reason] = stats['bodies'] = len(cells)
        lines.append('    let mut values: Vec<Value> = Vec::new();')
        for cell in cells:
            lines.append(f'    values.push({expression(cell, read)});')
        lines.append('    Ok(vec![' + ', '.join(map(read, targets)) + '])')
    if report is not None:
        report.append(stats)
    return '\n'.join([*lines, '}'])


def write_project(project, plan, layout, cases, programs):
    """Hash-bound request files select inputs and formula coordinates, never results."""
    sources = []
    report = []
    features = set()
    for i, case in enumerate(cases):
        try:
            sources.append(_case_source(plan, layout, case, programs, i, report=report, features=features))
        except (KeyError, ValueError) as exc:
            raise ValueError(f'Case {case["id"]}: {exc}') from exc
    project.mkdir(parents=True)
    (project / 'schedule.json').write_text(json.dumps(report, indent=2) + '\n', encoding='utf-8', newline='\n')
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
    template += mod_source() + ''.join(Path(__file__).with_name(f'rust_{feature}.rs').read_text(encoding='utf-8')
                                      for feature in sorted(features))
    template = template.replace('/* text */ any()', 'all()' if 'text' in features else 'any()')
    (project / 'src/main.rs').write_text(template + '\n'.join(sources) + '\n',
                                         encoding='utf-8', newline='\n')
    return {path.relative_to(project).as_posix(): workflow.hash_file(path)
            for path in sorted(project.rglob('*')) if path.is_file()}


def mod_source():
    return Path(__file__).with_name('rust_mod.rs').read_text(encoding='utf-8')
