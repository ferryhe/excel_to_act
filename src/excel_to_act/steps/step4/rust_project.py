"""Lower the reviewed finite CPU plan to a standalone Rust crate."""

from bisect import bisect_left
from collections import Counter, defaultdict
from dataclasses import replace
from functools import lru_cache, partial
import json
import math
from pathlib import Path
from unicodedata import combining, decomposition

from openpyxl.utils.cell import coordinate_to_tuple, get_column_letter
from openpyxl.utils.datetime import MAC_EPOCH, WINDOWS_EPOCH

from excel_to_act.references import static_range
from excel_to_act.steps import conversion_workflow as workflow
from excel_to_act.steps.step3.calculation import ExcelError
from excel_to_act.steps.step3.operators import (
    ARITHMETIC_BINARY, COMPARISONS, DATE_FUNCTIONS, FINITE_BINARY, FINITE_UNARY, RUST_TEXT_FUNCTIONS,
    array_offset_error_handler, finite_scalar_call, finite_sumproduct,
    materializes_scalar_formula, reference_sum, rust_geometry_form, rust_range_call,
)
from excel_to_act.steps.step4.exact_case_schedule import checked_cell_order, grouped_cell_order as _step_order
from excel_to_act.steps.step4.exact_case_schedule import range_cells, scalar_bindings, scheduled_cells
from excel_to_act.steps.step4.modular_compiler import _address_key, _ast_skeleton, lookup_active_bounds
from excel_to_act.steps.step4 import modular_runtime as runtime


_DATE_SYSTEMS = {WINDOWS_EPOCH.isoformat(): 'false', MAC_EPOCH.isoformat(): 'true'}
_INLINE_RANGE_LIMIT = 16


def _string(value):
    return '"' + ''.join(f'\\u{{{ord(char):x}}}' if not char.isprintable() else
                         '\\' + char if char in '\\"' else char for char in value) + '"'


def _value_runtime(template):
    patterns = dict(blank='Blank', number='Number(value)', text='Text(value)', logical='Boolean(value)', error='Error(code)')

    def arms(actions, emit, *, bindings=True):
        return '\n        '.join(('#[cfg(/* text */ any())]\n        ' if kind == 'text' else '')
                                 + f'{patterns[kind] if bindings else patterns[kind].replace("(value)", "(_)")} '
                                   f'=> {emit(kind, action)},' for kind, action in actions.items())

    numeric = dict(zero='Ok(0.0)', number='Ok(value)', logical='Ok(u8::from(value) as f64)',
                   numeric_text='criterion_number(&value).ok_or(Error("#VALUE!"))', error='Err(Error(code))')
    aggregate = dict(number='Ok(value)', ignore='Ok(0.0)', logical=numeric['logical'],
                     numeric_text=numeric['numeric_text'], error=numeric['error'])
    direct, referenced = (arms(actions, lambda k, a: aggregate[a]) for actions in runtime.SUM_ACTIONS)
    range_sum = dict(ignore='()', number='total += value', error='return Error(code)')
    sum_errors = ' '.join(f'if let Some(error) = errors[{int(origin)}] {{ return Error(error); }}'
                          for origin in runtime.SUM_ERROR_ORDER)
    helpers = f'''const VALUE_FORMAT_BLANK: &str = {_string(runtime.FORMAT_BLANK)};
const VALUE_FORMAT_LOGICAL: &[&str] = &[{', '.join(map(_string, runtime.FORMAT_LOGICAL))}];
const VALUE_TEXT_PRECISION: usize = {runtime.TEXT_PRECISION};
const VALUE_TEXT_FIXED_LIMIT: i32 = {runtime.TEXT_FIXED_LIMIT};

#[allow(unused_variables)]
fn operator_number(value: Value) -> Result<f64, Value> {{
    match value {{
        {arms(runtime.NUMBER_ACTIONS, lambda k, a: numeric[a])}
    }}
}}

#[allow(unused_variables)]
fn sum_arguments(values: &[(bool, Vec<Value>)]) -> Value {{
    let mut total = 0.0;
    let mut errors = [None, None];
    for (reference, items) in values {{
        for value in items {{
            let result = if *reference {{ match slot_value!(*value) {{
                {referenced}
            }} }} else {{ match slot_value!(*value) {{
                {direct}
            }} }};
            match result {{
                Ok(number) => total += number,
                Err(Error(code)) => {{ errors[usize::from(*reference)].get_or_insert(code); break; }},
                Err(_) => unreachable!(),
            }}
        }}
    }}
    {sum_errors}
    finite(total)
}}
'''
    order = {-1: 'Ordering::Less', 0: 'Ordering::Equal', 1: 'Ordering::Greater'}
    primitives = dict(add='left + right', subtract='left - right', multiply='left * right',
                      divide='left / right', power='left.powf(right)')
    binary = [f'{_string(symbol)} if right == 0.0 => Error({_string(code)}),'
              for symbol, code in runtime.ZERO_DIVISOR_ERROR.items()]
    power = next(symbol for symbol, primitive in runtime.NUMERIC_BINARY.items() if primitive == 'power')
    binary.extend(f'{_string(power)} if left == 0.0 && right {test} 0.0 => Error({_string(code)}),'
                  for test, code in zip(('<', '=='), runtime.POWER_ZERO_ERROR, strict=True))
    binary.extend(f'{_string(symbol)} => finite({primitives[primitive]}),'
                  for symbol, primitive in runtime.NUMERIC_BINARY.items())
    blank = runtime.COMPARISON_BLANK
    product = dict(
        singleton='for &values in ranges { match values { [Blank] => return Error("#VALUE!"), '
                  '[Error(code)] => return Error(code), _ => () } }',
        reference='if let Some(Error(code)) = ranges.iter().flat_map(|values| values.iter())'
                  '.find(|value| matches!(value, Error(_))) { return Error(code); }',
        shape='let Some(size) = size else { return Error("#VALUE!"); };',
    )
    operands = ('left', 'right')
    unary = dict(negative='-value', percent='value / 100.0')
    settings = {
        'VALUE_HELPERS': helpers,
        'PRODUCT_ERRORS': '\n    '.join(product[scan] for scan in runtime.PRODUCT_ERROR_ORDER),
        'CONDITION_TEXT': '\n        '.join(f'if text.eq_ignore_ascii_case({_string(word)}) {{ return Ok({str(test).lower()}); }}'
                                           for word, test in runtime.CONDITION_TEXT.items()),
        'COMPARISON_RANK': arms(runtime.COMPARISON_RANK, lambda k, a: str(a), bindings=False),
        'COMPARISON_BLANK': (
            f'(Blank, Number(b)) => {float(blank["number"])}_f64.partial_cmp(b).unwrap(),\n'
            f'        (Blank, Boolean(b)) => {str(blank["logical"]).lower()}.cmp(b),\n'
            '        #[cfg(/* text */ any())]\n'
            f'        (Blank, Text(b)) => compare_text(op, {_string(blank["text"])}, b),'),
        'COMPARE_ORDERS': '\n        '.join(f'{_string(symbol)} => matches!(order, {" | ".join(order[x] for x in accepted)}),'
                                           for symbol, accepted in runtime.COMPARE_ORDERS.items()),
        'UNARY_IDENTITY': ' '.join(f'if op == {_string(symbol)} {{ return value; }}'
                                   for symbol, rule in runtime.UNARY_RULES.items() if rule == 'identity'),
        'UNARY_NUMERIC': '\n        '.join(f'{_string(symbol)} => Number({unary[rule]}),'
                                           for symbol, rule in runtime.UNARY_RULES.items() if rule in unary),
        'NUMERIC_OPERANDS': '\n    '.join(f'let {name} = match operator_number({name}) '
                                          '{ Ok(value) => value, Err(error) => return error };'
                                          for pos in runtime.OPERAND_ORDER for name in (operands[pos],)),
        'OPERAND_ERRORS': '\n    '.join(f'if matches!({name}, Error(_)) {{ return {name}; }}'
                                         for pos in runtime.OPERAND_ORDER for name in (operands[pos],)),
        'NUMERIC_BINARY': '\n        '.join(binary),
        'SUM_REFERENCE': arms(runtime.SUM_ACTIONS[True], lambda k, a: range_sum[a]).replace(
            'Boolean(value)', 'Boolean(_)').replace('Text(value)', 'Text(_)'),
    }
    for name, source in settings.items():
        template = template.replace(f'// @{name}@', source)
    return template


@lru_cache(maxsize=4)
def _unicode_tables(unicode, casing):
    # Serialize the existing Python rules so the standalone crate needs no Unicode library or Python process.
    narrow, wide, marks, upper, lower = [], [], [], [], []
    if unicode:
        for code in range(128, 0x110000):
            if 0xD800 <= code <= 0xDFFF:
                continue
            char = chr(code)
            if weight := combining(char):
                marks.append((code, str(weight)))
            if code <= 0xFFFF:
                mapped = runtime._narrow_character(char)
                if mapped != char:
                    narrow.append((code, f"'\\u{{{ord(mapped):x}}}'"))
            if code <= 0xFFFF or decomposition(char):
                mapped = runtime._wide_unicode_text(char)
                if mapped != char:
                    wide.append((code, _string(mapped)))
            if casing and code <= 0xFFFF:
                for op, convert, table in (('UPPER', str.upper, upper), ('LOWER', str.lower, lower)):
                    if convert(char) == char:
                        continue
                    try:
                        mapped = runtime._excel_case(op, char)
                    except runtime.CalculationBlocked:
                        table.append((code, 'None'))
                    else:
                        if mapped != char:
                            table.append((code, f"Some('\\u{{{ord(mapped):x}}}')"))
    definitions = [f'const TEXT_RANK: &str = {_string("".join(runtime._CRITERION_TEXT_RANK))};\n']
    tables = [('NARROW', 'char', narrow), ('WIDE', '&str', wide), ('COMBINING', 'u8', marks)]
    if casing:
        tables.extend([('UPPER', 'Option<char>', upper), ('LOWER', 'Option<char>', lower)])
    for name, kind, pairs in tables:
        entries = ''.join(f"    ('\\u{{{code:x}}}', {value}),\n" for code, value in pairs)
        definitions.append(f'const {name}: &[(char, {kind})] = &[\n{entries}];\n')
    return ''.join(definitions)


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
            if not value.isascii():
                features.add('unicode_data')
        return f'Text(Rc::from({_string(value)}))'
    raise ValueError('the CPU subset requires a finite number, boolean, text, blank or Excel error')


def _count_argument(node, emit, read, count_cells, epoch):
    kind, value = node[:2]
    if kind in {'reference', 'columns'}:
        reads = () if count_cells is None else count_cells(value)
        return 'count_references(&[' + ', '.join(map(read, reads)) + '])'
    if kind == 'literal':
        return str(runtime.count_argument(value, epoch=epoch))
    if node[:2] == ('call', 'OFFSET'):
        return f'count_references(&{emit(node, matrix=True)}.values)'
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


def _shape(ref):
    return ref.max_row - ref.min_row + 1, ref.max_col - ref.min_col + 1


def _range_values(addresses, read, locate, batch_reads, features):
    if len(addresses) > _INLINE_RANGE_LIMIT:
        if features is not None:
            features.add('batch_ranges')
        if batch_reads:
            indices = ', '.join(map(locate, addresses))
            return f'load_range(&values, &[{indices}])?'
    return '[' + ', '.join(map(read, addresses)) + ']'


def _dynamic_reference(node):
    return node[0] == 'range' or node[:2] == ('call', 'OFFSET')


def _literal_selector(node):
    if node[0] == 'literal':
        return node[1]
    if node[0] == 'unary' and node[1] in {'+', '-'}:
        value = _literal_selector(node[2])
        if type(value) in (int, float):
            return -value if node[1] == '-' else value


def _check_aggregate_value(node, *, sum_argument=False):
    kind, value = node[:2]
    if kind == 'reference' and (sum_argument or value.single):
        return
    if kind in {'reference', 'columns', 'range', 'array'}:
        raise ValueError(f'Rust scalar aggregate argument cannot lower this {kind} shape')
    if kind in {'binary', 'unary'}:
        for child in node[2:]:
            _check_aggregate_value(child)
    if kind != 'call':
        return
    name, operands = value.removeprefix('_XLFN.'), node[2]
    if name == 'IF' or name in runtime.ERROR_HANDLING:
        for i, child in enumerate(operands):
            _check_aggregate_value(child, sum_argument=sum_argument and name == 'IF' and i > 0)
    elif name == 'INDEX' and rust_range_call(name, operands):
        rows = operands[0][1]
        for selector in operands[1:]:
            _check_aggregate_value(selector)
        # An unknown selector can be zero and select its entire axis.
        positions = list(map(_literal_selector, operands[1:]))
        if any(isinstance(position, ExcelError) for position in positions):
            return
        selection = runtime.index_window((len(rows), len(rows[0])), positions[0], positions[1:])
        if not isinstance(selection, runtime.ExcelError) and (selection[1] != (1, 1) or selection[2]):
            raise ValueError('Rust aggregate requires a scalar INDEX selection')
    elif name == 'OFFSET':
        raise ValueError('Rust scalar aggregate argument cannot lower an OFFSET reference')


def check_aggregate_arguments(name, operands):
    """Check the shapes the finite aggregate emitter can pass without scalarizing a range."""
    if name == 'SUM' and rust_range_call(name, operands):
        return
    for operand in operands:
        if operand[0] != 'reference':
            _check_aggregate_value(operand, sum_argument=name == 'SUM')


def _geometry(node, emit, locate):
    if node[0] == 'reference' and rust_geometry_form(node):
        ref = node[1]
        anchor = f'{ref.sheet.casefold()}!{get_column_letter(ref.min_col)}{ref.min_row}'
        return f'Ok(rect(COORDS[{locate(anchor)}], {_shape(ref)!r}))'
    if node[0] == 'range':
        left, right = (_geometry(part, emit, locate) for part in node[1:])
        return f'between({left}, {right})'
    if node[:2] == ('call', 'OFFSET') and rust_geometry_form(node):
        base, *offsets = node[2]
        geom = _geometry(base, emit, locate)
        args = ('None' if i >= 2 and item == ('literal', None) else f'Some({emit(item)})'
                for i, item in enumerate(offsets))
        return (f'match {geom} {{ Ok(base) => offset(base, &[' + ', '.join(args)
                + ']), Err(error) => Err(error) }')
    raise ValueError('Rust OFFSET and range endpoints require a bounded worksheet reference')


def _matrix(node, read, emit, locate, features):
    kind = node[0]
    if kind == 'reference' and rust_geometry_form(node):
        ref = node[1]
        values = ', '.join(map(read, range_cells(ref, vector_only=False)))
        return f'Matrix::new({_shape(ref)!r}, vec![{values}])'
    if kind == 'array':
        rows = node[1]
        if not rows or not rows[0] or any(len(row) != len(rows[0]) for row in rows):
            raise ValueError('Rust requires a rectangular array constant')
        values = ', '.join(emit(item) for row in rows for item in row)
        return f'Matrix::new(({len(rows)}, {len(rows[0])}), vec![{values}])'
    if _dynamic_reference(node):
        if features is not None:
            features.add('geometry')
        geom = _geometry(node, emit, locate)
        return f'window({geom}, COORDS.len(), |coordinate| load_coordinate(&values, coordinate))?'
    if kind == 'binary' and node[1] in ARITHMETIC_BINARY | COMPARISONS:
        if features is not None:
            features.add('numeric_text')
        left, right = (_matrix(child, read, emit, locate, features) for child in node[2:])
        return f'array_binary({_string(node[1])}, {left}, {right})'
    if kind == 'columns' or kind == 'reference':
        raise ValueError('Rust array values require a bounded worksheet rectangle')
    if kind == 'name' or kind == 'call' and (
            node[1] == 'INDEX' and rust_range_call(*node[1:3])
            or node[1] == 'IF' and finite_scalar_call(*node[1:3])
            or array_offset_error_handler(*node[1:3])):
        return emit(node, matrix=True)
    return f'Matrix::new((1, 1), vec![{emit(node)}])'


def _expression(node, read, name, features=None, *, epoch=None, text_version=1, owner='"formula"',
                count_cells=None, locate=str, matrix=False, batch_reads=False, lookup_column=False,
                sum_argument=False):
    kind, *args = node
    emit = partial(_expression, read=read, name=name, features=features, epoch=epoch, text_version=text_version,
                   owner=owner, count_cells=count_cells, locate=locate, batch_reads=batch_reads)
    if sum_argument and node[:2] != ('call', 'IF'):
        if kind == 'reference':
            return '(true, vec![' + ', '.join(map(read, range_cells(args[0], vector_only=False))) + '])'
        if kind == 'name':
            if features is not None:
                features.add('array')
            return f'(true, {name(args[0], matrix=True)}.values)'
        return f'(false, vec![{emit(node)}])'
    if lookup_column and node[:2] != ('call', 'IF'):
        reference = kind == 'name' or kind == 'reference' and args[0].single
        return f'({emit(node)}, {str(reference).lower()})'
    if kind == 'literal':
        return _literal(args[0], features)
    if kind == 'name':
        return name(args[0], matrix=True) if matrix else name(args[0])
    if kind == 'reference' and args[0].single:
        return read(_address_key(args[0].address))
    if _dynamic_reference(node):
        if matrix:
            return _matrix(node, read, emit, locate, features)
        if features is not None:
            features.add('geometry')
        return (f'dynamic_scalar({_geometry(node, emit, locate)}, '
                '|coordinate| load_coordinate(&values, coordinate))?')
    if kind == 'unary' and args[0] in FINITE_UNARY:
        return f'unary({_string(args[0])}, {emit(args[1])})'
    if kind == 'binary' and (args[0] in FINITE_BINARY or args[0] in runtime.NUMERIC_BINARY):
        op, left, right = args
        operands = f'{emit(left)}, {emit(right)}'
        if op == '&':
            if features is not None:
                features.add('text')
            return f'concatenate({operands})'
        helper = 'comparison' if op in COMPARISONS else 'binary'
        return f'{helper}({_string(op)}, {operands})'
    if kind == 'call' and args[0] == 'SUMPRODUCT':
        size = finite_sumproduct(args[1])
        check_aggregate_arguments(args[0], args[1])
        if features is not None:
            features.add('sumproduct')
        rectangles = ['&[' + (', '.join(map(read, range_cells(arg[1], vector_only=False)))
                               if arg[0] == 'reference' else emit(arg)) + ']' for arg in args[1]]
        count = 'None' if size is None else f'Some({size})'
        return f'reference_sumproduct({count}, &[{", ".join(rectangles)}])'
    if kind == 'call' and rust_range_call(*args[:2]):
        op, children = args[:2]
        if op == 'MAX':
            if features is not None:
                features.add('array')
            values = ', '.join(map(read, range_cells(children[0][1], vector_only=False)))
            return f'maximum(&[{values}])'
        if op == 'SUM':
            if features is not None:
                features.add('array')
            return f'sum(&{_matrix(children[0], read, emit, locate, features)}.values)'
        if op == 'COUNTIF':
            if features is not None:
                features.update(('criteria', 'numeric_text'))
            ref = children[0][1]
            addresses = () if count_cells is None else count_cells(ref)
            values = _range_values(addresses, read, locate, batch_reads, features)
            rows, cols = _shape(ref)
            return f'count_if({emit(children[1])}, &{values}, {rows * cols - len(addresses)})'
        if op == 'VLOOKUP':
            if features is not None:
                features.update(('lookup', 'reference', 'numeric_text'))
            key, table, column, *modes = children
            mode = modes[0] if modes else ('literal', True)
            head = emit(key)
            tail = f'{emit(column, lookup_column=True)}, {emit(mode)}'
            if table[0] in {'reference', 'name'}:
                if table[0] == 'name':
                    shape, addresses = name(table[1], lookup=True)
                else:
                    shape, addresses = _shape(table[1]), range_cells(table[1], vector_only=False)
                slots = ', '.join(map(locate, addresses))
                return (f'vlookup({head}, None, {tail}, {shape!r}, '
                        f'&|index| load(&values, [{slots}][index]), {owner})?')
            if table[0] == 'array':
                data = _matrix(table, read, emit, locate, features)
                if features is not None:
                    features.add('array')
                return (f'{{ let key = {head}; let table = {data}; vlookup(key, None, {tail}, table.shape, '
                        f'&|index| Ok(slot_value!(table.values[index])), {owner})? }}')
            return (f'vlookup({head}, Some({emit(table)}), {tail}, (0, 0), '
                    f'&|_| unreachable!(), {owner})?')
        if op == 'INDEX':
            if features is not None:
                features.update(('array', 'numeric_text'))
            source = _matrix(children[0], read, emit, locate, features)
            selectors = ', '.join(map(emit, children[1:]))
            helper = 'index_array' if matrix else 'index_scalar'
            return f'{helper}({source}, &[{selectors}])'
    if kind == 'call' and finite_scalar_call(*args[:2]):
        op, children = args[:2]
        if op in RUST_TEXT_FUNCTIONS:
            if features is not None:
                features.update(('text', 'text_functions', 'numeric_text'))
            operands = ', '.join(map(emit, children))
            return f'text_function({_string(op)}, &[{operands}], {_string(repr(text_version))}, {owner})?'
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
                vector = _range_values(range_cells(children[1][1]), read, locate, batch_reads, features)
                return f'match {key} {{ Error(code) => Error(code), key => exact_match(key, &{vector}) }}'
            counts = ', '.join(_count_argument(child, emit, read, count_cells, epoch) for child in children)
            return f'Number([{counts}].into_iter().sum::<usize>() as f64)'
        if op == 'MOD':
            left, right = map(emit, children)
            return f'binary("MOD", {left}, {right})'
        if ref := reference_sum(op, children):
            return 'sum(&[' + ', '.join(map(read, range_cells(ref, vector_only=False))) + '])'
        if op == 'SUM':
            check_aggregate_arguments(op, children)
            terms = ', '.join(emit(arg, sum_argument=True) for arg in children)
            return f'sum_arguments(&[{terms}])'
        if matrix and array_offset_error_handler(op, children):
            source, replacement = (_matrix(child, read, emit, locate, features) for child in children)
            code = runtime.ERROR_HANDLING[op]
            wanted = 'None' if code is None else f'Some({_string(code)})'
            return f'array_error_handler({source}, || Ok({replacement}), {wanted})?'
        if op == 'IF':
            first = emit(children[0])
            branch = (partial(_matrix, read=read, emit=emit, locate=locate, features=features) if matrix
                      else partial(emit, lookup_column=lookup_column, sum_argument=sum_argument))
            yes = branch(children[1])
            no = branch(children[2] if len(children) == 3 else ('literal', False))
            error = ('Matrix::new((1, 1), vec![e])' if matrix else '(e, false)' if lookup_column
                     else '(false, vec![e])' if sum_argument else 'e')
            return f'match truth({first}) {{ Ok(true) => {yes}, Ok(false) => {no}, Err(e) => {error} }}'
        first, second = map(emit, children)
        code = runtime.ERROR_HANDLING[op]
        error = 'Error(_)' if code is None else f'Error({_string(code)})'
        return f'match {first} {{ {error} => {second}, value => value }}'
    detail = args[0] if kind in ('call', 'binary', 'unary') else kind
    raise ValueError(f'unsupported Rust operation {detail}; inspect this calculation in the execution plan')


def _lookup_edges(trace):
    # Verify the active lookup footprint for order. Rust still searches and reads the result itself.
    lookups = defaultdict(list)
    for lookup in trace.get('lookups', ()):
        if lookup.get('function') == 'VLOOKUP' and lookup.get('match_mode') == 'exact':
            key = lookup['formula_cell'].casefold(), lookup['table_range'].casefold()
            lookups[key].append(lookup)
    if not lookups:
        return trace['edges']
    edges = []
    for edge in trace['edges']:
        key = edge['consumer'].casefold(), edge['prerequisite'].casefold()
        matches = lookups.get(key, ()) if edge.get('relationship') == 'lookup_table' else ()
        if not matches:
            edges.append(edge)
        for lookup in matches:
            table, row, column = lookup_active_bounds(lookup, edge['consumer'])
            keys = replace(table, max_row=row if row is not None else table.max_row, max_col=table.min_col)
            edges.append({**edge, 'prerequisite': keys.address})
            if row is not None:
                selected = replace(table, min_row=row, max_row=row, min_col=column, max_col=column)
                edges.append({**edge, 'prerequisite': selected.address})
    return edges


def _scheduled_cells(plan, formulas, edges, steps=None):
    # Formal trials must still satisfy their reviewed owner plan. Research has only the trace schedule.
    if plan is not None:
        reviewed = scheduled_cells(plan, formulas, edges, backend='Rust')
        if steps is None:
            return reviewed
    elif steps is None:
        raise ValueError('missing formula schedule')
    followers = defaultdict(list)
    for cell in formulas:
        if cell.get('role') == 'array_follower':
            followers[cell['array_anchor']].append(cell)
    anchors = [cell for cell in formulas if cell.get('role') != 'array_follower'] if followers else formulas
    ordered = _step_order(steps, anchors)
    expanded = [member for cell in ordered for member in (cell, *followers.get(cell['address'], ()))]
    if len(expanded) != len(formulas):
        raise ValueError('Rust array follower is missing its scheduled anchor')
    return checked_cell_order(expanded, edges)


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


def _grouped_source(steps, cells, raw, targets, programs, expression, source_literal, stats, scalar_inputs, features,
                    arrays, structural_blanks):
    # No prefilled formula results. None is unreadable, including in a pending snapshot.
    operands = {}
    for cell in cells:
        if cell.get('role') == 'array_follower':
            continue
        reads = []

        def record(address):
            reads.append(address)
            return ''

        expression(cell, record, record)
        operands[cell['address']] = reads

    # Geometry-only reads and equal-length rectangles may differ even with the same slots.
    def reference_key(node):
        return _shape(node[1])

    shape_key = reference_key if features.intersection({'array', 'criteria', 'geometry', 'reference'}) else None
    geometry = 'geometry' in features
    addresses = {cell['address'] for cell in cells} | set(targets)
    if geometry:
        addresses.update(raw)
        addresses.update(structural_blanks)
    for reads in operands.values():
        addresses.update(reads)
    coordinates = {a: (a.rsplit('!', 1)[0], *coordinate_to_tuple(a.rsplit('!', 1)[1])) for a in addresses}
    ordered = sorted(addresses, key=lambda a: (coordinates[a][0], coordinates[a][2], coordinates[a][1]))
    slots = {address: i for i, address in enumerate(ordered)}
    formula_addresses = {cell['address'] for cell in cells}
    data = ['None' if a in formula_addresses else f'Some({source_literal(*raw[a])})' if a in raw
            else 'Some(Blank)' if a in structural_blanks else 'None' for a in ordered]
    # Bound stack use and output code size while avoiding allocation overhead on small cases.
    small = max(len(ordered), len(targets)) <= 64
    batch_reads = 'batch_ranges' in features and (
        'text' in features or any(isinstance(value, str) for _, value in raw.values()))
    split_steps = (batch_reads or bool(features & {'geometry', 'lookup'})) and not small
    storage = '' if small else 'vec!'
    lines = ['    const ADDRESSES: &[&str] = &[' + ', '.join(map(_string, ordered)) + '];']
    if split_steps:
        lines.append('    #[inline(never)]')
    lines.extend([
        '    fn load(values: &[Option<Value>], index: usize) -> Result<Value, String> {',
        '        trace_access("read", ADDRESSES[index]);',
        '        slot_value!(values[index]).map_or_else(|| missing(ADDRESSES[index]), Ok)',
        '    }',
    ])
    if batch_reads:
        # Avoid a separate cleanup branch for each reference-counted value in a long Rust array literal.
        lines.extend([
            '    #[inline(never)]',
            '    fn load_range(values: &[Option<Value>], indices: &[usize]) -> Result<Vec<Value>, String> {',
            '        indices.iter().map(|&i| load(values, i)).collect()',
            '    }',
        ])
    if geometry:
        sheets = {sheet: i for i, sheet in enumerate(sorted({sheet for sheet, _, _ in coordinates.values()}))}
        keys = [(sheets[tab], col, row) for tab, row, col in map(coordinates.__getitem__, ordered)]
        lines.extend([
            f'    const COORDS: &[Coordinate] = &{keys};',
            '    #[inline(never)]',
            '    fn load_coordinate(values: &[Option<Value>], coordinate: Coordinate) -> Result<Value, String> {',
            '        let slot = COORDS.binary_search(&coordinate)',
            '            .map_err(|_| format!("Unavailable worksheet coordinate {coordinate:?} in the frozen case"))?;',
            '        load(values, slot)',
            '    }',
        ])
    if geometry and not small:
        entries = ', '.join(f'({i}, {value})' for i, value in enumerate(data) if value != 'None')
        lines.append(f'    let mut values = vec![None; {len(ordered)}];')
        if entries:
            lines.append(f'    for (slot, value) in [{entries}] {{ values[slot] = value; }}')
    else:
        lines.append(f'    let mut values = {storage}[' + ', '.join(data) + '];')
    by_address = {cell['address']: cell for cell in cells}
    for step_number, step in enumerate(steps):
        loop = step['loop_axis'] is not None
        indent = '        ' if loop else '    '
        first_line = len(lines)
        if loop:
            lo, hi = step['loop_start'], step['loop_stop']
            lines.append(f'    for i in {lo}..{hi} {{')
            stats['loops'] += 1
        for node in step['nodes']:
            if node['snapshot']:
                lines.append(f'{indent}let mut pending = Vec::new();')
            for _family_id, calls in node['families']:
                for start, run in _runs(calls, programs, operands, coordinates, scalar_inputs, shape_key):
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
                    anchor = run[0]
                    lines.append(f'{inner}trace_access("eval", ADDRESSES[{destination}]);')
                    body = expression(by_address[anchor], lambda _: f'load(&values, {index(next(reads))})?',
                                      lambda _: index(next(reads)), f'ADDRESSES[{destination}]', batch_reads)
                    if anchor in arrays:
                        if loop or node['snapshot'] or len(run) != 1:
                            raise ValueError(f'{anchor}: array anchor requires an atomic scalar step')
                        shape, members = arrays[anchor]
                        destinations = [slots[member] for member in members]
                        lines.append(f'{inner}let array = spill({body}, {shape!r});')
                        lines.append(f'{inner}for (slot, value) in {destinations}.into_iter().zip(array) {{'
                                     ' values[slot] = Some(value); }')
                    elif node['snapshot']:
                        lines.append(f'{inner}pending.push(({destination}, {body}));')
                    else:
                        lines.append(f'{inner}values[{destination}] = Some({body});')
                    if guard:
                        lines.append(indent + '}')
            if node['snapshot']:
                lines.append(indent + 'for (slot, value) in pending.drain(..) { values[slot] = Some(value); }')
        if loop:
            lines.append('    }')
        if split_steps:
            # Separate large scheduling regions before LLVM optimizes their independent bodies.
            body = lines[first_line:]
            del lines[first_line:]
            lines.extend([
                '    #[inline(never)]',
                f'    fn step_{step_number}(values: &mut [Option<Value>]) -> Result<(), String> {{',
                *('    ' + line for line in body), '        Ok(())', '    }',
                f'    step_{step_number}(&mut values)?;',
            ])
    selections = [slots[address] for address in targets]
    if small:
        lines.append('    Ok(vec![' + ', '.join(f'load(&values, {i})?' for i in selections) + '])')
    elif geometry:
        lines.extend([f'    const SELECTIONS: &[usize] = &{selections};',
                      '    SELECTIONS.iter().map(|&i| load(&values, i)).collect()'])
    else:
        lines.append(f'    {selections}.into_iter().map(|i| load(&values, i)).collect()')
    return lines


def _case_source(plan, layout, case, programs, number, *, report=None, features=None):
    steps = case['metadata'].get('calculation_steps')
    cells, slots = _scheduled_cells(plan, case['metadata']['formula_cells'], _lookup_edges(case['trace']), steps)
    case_features = set()
    by_address = {cell['address']: cell for cell in cells}
    followers = {cell['address'] for cell in cells if cell.get('role') == 'array_follower'}
    covered_followers = set()
    arrays = {}
    single_cell_arrays = {_address_key(cell['address']) for cell in case['trace']['cells']
                          if cell['role'] == 'calculated_formula' and cell.get('single_cell_array') is True}
    for instance in case['metadata'].get('array_instances', []):
        anchor = _address_key(instance['anchor'])
        ref = static_range(instance['array_ref'], anchor.rsplit('!', 1)[0])
        listed = [_address_key(address) for address in instance['source_members']]
        if ref is None or list(_shape(ref)) != instance['shape'] or math.prod(_shape(ref)) != len(listed) + 1:
            raise ValueError(f'{anchor}: invalid Rust array geometry')
        members = range_cells(ref, vector_only=False)
        if (not members or members[0] != anchor or set(members[1:]) != set(listed)
                or anchor in arrays or anchor not in by_address
                or covered_followers.intersection(members)
                or any(address not in followers or by_address[address]['array_anchor'] != anchor
                       or by_address[address]['variable_id'] != by_address[anchor]['variable_id']
                       for address in members[1:])):
            raise ValueError(f'{anchor}: invalid Rust array anchor and follower bindings')
        arrays[anchor] = _shape(ref), members
        covered_followers.update(members[1:])
    if followers != covered_followers:
        raise ValueError('Rust array mappings differ from the scheduled followers')
    raw = {_address_key(record['address']): (record['address'], record['value']) for record in case['trace']['cells']
           if record['role'] == 'source_value'}
    structural_blanks = {_address_key(record['address']) for record in case['trace']['cells']
                         if record['role'] == 'structural_blank' and record['value'] is None}

    def source_literal(address, value, *, validation_only=False):
        try:
            return _literal(value, None if validation_only else case_features)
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
    text_version = case['metadata'].get('text_compatibility_version', layout.get('text_compatibility_version', 1))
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

    def expression(cell, read, locate=str, owner_expression=None, batch_reads=False):
        def item_address(item):
            if 'address' in item:
                return item['address']
            return bindings.get((item.get('variable_id'), tuple(item.get('indices', []))))

        def named(name, *, matrix=False, lookup=False):
            spec = names.get(name.casefold(), {})
            if (matrix or lookup) and spec.get('kind') == 'table':
                height, width = spec['row_count'], spec['column_count']
                columns = [spec['columns'].get(str(col), ()) for col in range(1, width + 1)]
                if height < 1 or width < 1 or any(len(column) != height for column in columns):
                    raise ValueError(f'named array {name} has inconsistent bound geometry')
                addresses = []
                for row in zip(*columns, strict=True):
                    for item in row:
                        address = item_address(item)
                        if lookup and address is None:
                            address = item.get('missing_address')
                        if address is None or (not lookup and address not in raw and address not in slots
                                               and address not in structural_blanks):
                            raise ValueError(f'named array {name} has a cell without a bound value')
                        addresses.append(_address_key(address) if lookup else address)
                if lookup:
                    return (height, width), addresses
                return f'Matrix::new(({height}, {width}), vec![' + ', '.join(map(read, addresses)) + '])'
            if spec.get('kind') in ('source_literal', 'variable', 'coordinate'):
                address = item_address(spec)
                if address is not None:
                    if lookup:
                        return (1, 1), [address]
                    value = read(address)
                    return f'Matrix::new((1, 1), vec![{value}])' if matrix else value
            raise ValueError(f'unsupported or unbound scalar name: {name}')

        owner, address = cell['variable_id'], cell['address']
        try:
            program = programs[address]
            emit = partial(_expression, read=read, name=named, features=case_features, epoch=epoch,
                           text_version=text_version, owner=owner_expression or _string(address),
                           count_cells=count_cells, locate=locate, batch_reads=batch_reads)
            if address in arrays:
                case_features.add('array')
                return _matrix(program, read, emit, locate, case_features)
            if address in single_cell_arrays:
                case_features.add('array')
                value = _matrix(program, read, emit, locate, case_features)
                return f'materialize_scalar({value}.broadcast(0, 0))'
            value = emit(program)
            if materializes_scalar_formula(program, lambda _: True):
                return f'materialize_scalar({value})'
            return value
        except (ValueError, KeyError) as exc:
            raise ValueError(f'{owner} at {address}: {exc}') from exc

    stats = {'case_id': case['id'], 'members': len(cells), 'bodies': 0, 'loops': 0, 'fallbacks': Counter()}
    lines = [f'fn run_{number}() -> Result<Vec<Value>, String> {{']
    grouped = bool(arrays) or steps and any(step['loop_axis'] is not None for step in steps)
    if not grouped:
        def read(address):
            if address in slots:
                return f'read(&values, {slots[address]}, {_string(address)})?'
            if address in raw:
                return f'{{ trace_access("read", {_string(address)}); {source_literal(*raw[address])} }}'
            if address in structural_blanks:
                return f'{{ trace_access("read", {_string(address)}); Blank }}'
            return f'missing({_string(address)})?'

        bodies = [f'    trace_access("eval", {_string(cell["address"])});\n    values.push({expression(cell, read)});'
                  for cell in cells]
        grouped = bool({'geometry', 'lookup'} & case_features) or {'batch_ranges', 'text'} <= case_features
        if not grouped:
            reason = 'legacy scalar schedule' if steps is None else (
                'checked cell order' if any('fallback' in step for step in steps) else 'scalar')
            stats['fallbacks'][reason] = stats['bodies'] = len(cells)
            lines.extend(['    let mut values: Vec<Value> = Vec::new();', *bodies,
                          '    Ok(vec![' + ', '.join(map(read, targets)) + '])'])
    if grouped:
        if steps is None:
            steps = [{'loop_axis': None, 'fallback': 'legacy scalar schedule',
                      'nodes': [{'snapshot': False, 'families': [('', [cell])]} for cell in cells]}]
        scalar_inputs = {variable for (variable, indices), address in bindings.items() if not indices and address in raw}
        lines.extend(_grouped_source(steps, cells, raw, targets, programs, expression, source_literal, stats,
                                     scalar_inputs, case_features, arrays, structural_blanks))
    if features is not None:
        features.update(case_features)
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
        '[features]\ntrace-reads = []\n\n[dependencies]\n'
        'serde_json = { version = "=1.0.145", features = ["raw_value"] }\n',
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
    if 'geometry' in features:
        features.add('array')
    if 'array' in features or 'text' in features:
        features.add('numeric_text')
    template = Path(__file__).with_name('rust_runtime.rs').read_text(encoding='utf-8')
    unicode = 'unicode_data' in features
    features.difference_update(('unicode_data', 'batch_ranges'))
    template += mod_source() + ''.join(Path(__file__).with_name(f'rust_{feature}.rs').read_text(encoding='utf-8')
                                      for feature in sorted(features))
    if 'text' in features:
        template += _unicode_tables(unicode, 'text_functions' in features)
    if 'criteria' in features:
        errors = ', '.join(map(_string, runtime._CRITERION_ERRORS))
        template += f'const CRITERION_ERRORS: &[&str] = &[{errors}];\n'
    template = _value_runtime(template).replace('/* text */ any()', 'all()' if 'text' in features else 'any()')
    (project / 'src/main.rs').write_text(template + '\n'.join(sources) + '\n',
                                         encoding='utf-8', newline='\n')
    return {path.relative_to(project).as_posix(): workflow.hash_file(path)
            for path in sorted(project.rglob('*')) if path.is_file()}


def mod_source(remainder="left % right"):
    template = Path(__file__).with_name("rust_mod.rs").read_text(encoding="utf-8")
    return template.replace("__REMAINDER__", remainder)
