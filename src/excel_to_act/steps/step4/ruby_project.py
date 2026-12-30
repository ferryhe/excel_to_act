"""Write a standalone Ruby model from bound calculation cases and shared ASTs."""

import json
import math
from pathlib import Path
from unicodedata import combining

from excel_to_act.steps.conversion_workflow import hash_file
from excel_to_act.steps.step3.calculation import ExcelError
from excel_to_act.steps.step3.operators import (
    FINITE_BINARY, FINITE_UNARY, LAZY_CALLS, finite_sumproduct, valid_call_arguments,
)
from excel_to_act.steps.step4 import modular_runtime as runtime
from excel_to_act.steps.step4.exact_case_schedule import (
    checked_cell_order, grouped_cell_order, range_cells, scalar_bindings, scheduled_cells,
)
from excel_to_act.steps.step4.modular_compiler import _address_key

_BINARY = FINITE_BINARY | {'^'}


def _string(value):
    return json.dumps(value, ensure_ascii=False).replace('#', r'\#')


def _ruby_data(value):
    if isinstance(value, str):
        return _string(value)
    if isinstance(value, dict):
        return '{' + ', '.join(f'{_ruby_data(key)} => {_ruby_data(item)}' for key, item in value.items()) + '}'
    if isinstance(value, (tuple, list)):
        return '[' + ', '.join(map(_ruby_data, value)) + ']'
    return json.dumps(value)


def _value_runtime(template, sources):
    characters = {char for source in sources for char in source if not char.isascii()}
    folded = {char: word for char in sorted(characters) if (word := runtime._wide_unicode_text(char)) != char}
    characters.update(char for word in folded.values() for char in word)
    constants = {name: getattr(runtime, name) for name in (
        'SUM_ACTIONS', 'SUM_ERROR_ORDER', 'PRODUCT_ERROR_ORDER', 'COMPARISON_BLANK',
        'COMPARISON_RANK', 'COMPARE_ORDERS', 'FORMAT_BLANK', 'FORMAT_LOGICAL', 'CONDITION_TEXT',
        'UNARY_RULES', 'POWER_ZERO_ERROR',
        'TEXT_PRECISION', 'TEXT_FIXED_LIMIT',
    )}
    constants.update(WIDE_TEXT=folded, COMBINING={char: weight for char in sorted(characters) if (weight := combining(char))},
                     TEXT_RANK=''.join(runtime._CRITERION_TEXT_RANK), TEXT_ACCENTS=runtime.TEXT_ACCENTS,
                     SUPERSCRIPT_DIGITS=runtime.SUPERSCRIPT_DIGITS)
    definitions = '\n'.join(f'{name} = {_ruby_data(value)}.freeze' for name, value in constants.items())
    types = dict(blank='nil', number='Numeric', text='String', logical='true, false', error='Hash')
    actions = dict(zero='0.0', number='value.to_f', numeric_text='numeric_text(value)',
                   logical='value ? 1.0 : 0.0', error='value')
    numeric = dict(add='x + y', subtract='x - y', multiply='x * y', divide='x / y', power='x**y')
    operands = ('left', 'right')
    converted = ('x', 'y')
    operations = []
    for symbol, primitive in runtime.NUMERIC_BINARY.items():
        operations.append(f'when {_string(symbol)}')
        if error := runtime.ZERO_DIVISOR_ERROR.get(symbol):
            operations.append(f'  return excel_error({_string(error)}) if y.zero?')
        if primitive == 'power':
            operations.append('  return excel_error(POWER_ZERO_ERROR[y.zero? ? 1 : 0]) if x.zero? && y <= 0')
        operations.append(f'  cell_value({numeric[primitive]})')
    code = {
        'NUMBER_ACTIONS': '\n  '.join(f'when {types[kind]} then {actions[action]}'
                                       for kind, action in runtime.NUMBER_ACTIONS.items()),
        'OPERAND_ERRORS': '\n    '.join(f'return {operands[pos]} if {operands[pos]}.is_a?(Hash)'
                                         for pos in runtime.OPERAND_ORDER),
        'NUMERIC_OPERANDS': '\n  '.join(f'{converted[pos]} = number({operands[pos]})\n'
                                         f'  return {converted[pos]} if {converted[pos]}.is_a?(Hash)'
                                         for pos in runtime.OPERAND_ORDER),
        'NUMERIC_BINARY': '\n  '.join(operations),
        'SUM_NUMBER': 'if item.is_a?(Numeric)\n        total += item\n        next\n      end'
                      if all(policy['number'] == 'number' for policy in runtime.SUM_ACTIONS) else '',
    }
    for label, generated in code.items():
        template = template.replace(f'# @{label}@', generated)
    return (definitions + '\n\n' + template.replace('@PLAIN_NUMBER_TEXT@', runtime._AGGREGATE_NUMBER_TEXT.pattern)
            .replace('@NUMBER_TEXT@', runtime._CRITERION_FORMATTED_NUMBER.pattern.replace('(?P<', '(?<')))


def _literal(value):
    if isinstance(value, ExcelError):
        value = {'excel_error': value.code}
    if isinstance(value, dict) and value.keys() == {'excel_error'} and isinstance(value['excel_error'], str):
        return f'excel_error({_string(value["excel_error"])})'
    if value is None:
        return 'nil'
    if type(value) is bool:
        return 'true' if value else 'false'
    if type(value) in (int, float) and math.isfinite(value):
        return repr(float(value))
    if isinstance(value, str):
        return _string(value)
    raise ValueError('Ruby requires a finite number, boolean, text, blank or Excel error')


def _read(address):
    return f'values.fetch({_string(address)})'


def ruby_operand(node, *, sum_argument=False):
    """Check one bound operand before generating Ruby source."""
    kind, value = node[:2]
    if kind == 'literal' or kind == 'unary' and value in FINITE_UNARY or kind == 'binary' and value in _BINARY:
        return None
    if kind == 'reference':
        if value.single or sum_argument and value.shape[0] < 1_048_576:
            return None
        raise ValueError('Ruby requires a scalar reference or a bounded rectangle in an aggregate')
    if kind == 'call':
        if (value == 'SUM' or value in LAZY_CALLS) and valid_call_arguments(value, len(node[2])):
            return None
        if value == 'SUMPRODUCT':
            return finite_sumproduct(node[2])
    detail = value if kind in ('call', 'binary', 'unary') else kind
    raise ValueError(f'unsupported Ruby operation or argument form {detail}')


def _range(ref):
    return '[' + ', '.join(map(_read, range_cells(ref, vector_only=False))) + ']'


def _expression(node, *, sum_argument=False):
    kind, *args = node
    size = ruby_operand(node, sum_argument=sum_argument)
    if kind == 'literal':
        return _literal(args[0])
    if kind == 'reference':
        if sum_argument:
            return _range(args[0])
        return _read(_address_key(args[0].address))
    if kind == 'unary':
        return f'unary({_string(args[0])}, {_expression(args[1])})'
    if kind == 'binary':
        return f'binary({_string(args[0])}, {_expression(args[1])}, {_expression(args[2])})'
    if kind == 'call':
        name, operands = args[:2]
        if name == 'IF':
            test = _expression(operands[0])
            yes, *no = (_expression(arm, sum_argument=sum_argument) for arm in operands[1:])
            return f'excel_if({test}, -> {{ {yes} }}, -> {{ {no[0] if no else "false"} }})'
        if name in runtime.ERROR_HANDLING:
            value, fallback = map(_expression, operands)
            code = runtime.ERROR_HANDLING[name]
            return f'excel_error_handler({value}, -> {{ {fallback} }}, {"nil" if code is None else _string(code)})'
        if name == 'SUM':
            terms = [_expression(arg, sum_argument=True) for arg in operands]
            return 'excel_sum(' + ', '.join(terms) + ')'
        terms = [_range(arg[1]) if arg[0] == 'reference' else f'[{_expression(arg)}]' for arg in operands]
        return 'sumproduct(' + ', '.join(['nil' if size is None else str(size), *terms]) + ')'


def _case_source(plan, layout, case, programs, number):
    trace, metadata = case['trace'], case['metadata']
    formulas = metadata['formula_cells']
    if (metadata.get('array_instances') or any(cell['role'] != 'ordinary_formula' for cell in formulas)
            or any(cell.get('single_cell_array') for cell in trace['cells'])):
        raise ValueError('Ruby does not support array formulas')
    bindings = scalar_bindings(layout, metadata, formulas)
    targets = {selector: bindings.get((owner, tuple(layout.get('target_indices', {}).get(selector, []))))
               for selector, owner in layout['target_bindings'].items()}
    # These are the observed active edges for the immutable request selected by the standalone program.
    if plan is not None:
        cells, _ = scheduled_cells(plan, formulas, trace['edges'], backend='Ruby', active_targets=targets.values())
    else:
        cells = grouped_cell_order(metadata['calculation_steps'], formulas)
        cells, _ = checked_cell_order(cells, trace['edges'], active_targets=targets.values())
    raw = {_address_key(item['address']): item['value'] for item in trace['cells']
           if item['role'] in {'source_value', 'structural_blank'}}
    for item in case['raw_request']['input_overrides']:
        address = _address_key(item['qualified_address'])
        value = item['value']
        if address in raw and _literal(raw[address]) != _literal(value):
            raise ValueError(f'{address}: frozen input differs from its trace')
        raw[address] = value
    if raw.keys() & {cell['address'] for cell in cells}:
        raise ValueError('A frozen source value overlaps a scheduled formula.')
    lines = [f'def run_{number}', '  values = {}']
    for address, value in raw.items():
        try:
            lines.append(f'  values[{_string(address)}] = {_literal(value)}')
        except (ValueError, OverflowError) as exc:
            raise ValueError(f'source {address}: {exc}') from exc
    lines.append('  trace_access(values) if ENV["EXCEL_TO_ACT_TRACE_READS"] == "1"')
    for cell in cells:
        address = cell['address']
        try:
            expression = _expression(programs[address])
        except (ValueError, KeyError, OverflowError) as exc:
            raise ValueError(f'{address}: {exc}') from exc
        lines.append(f'  values[{_string(address)}] = cell_value({expression})')
    emitted = raw.keys() | {cell['address'] for cell in cells}
    lines.append('  {')
    for selector, address in targets.items():
        if address not in emitted:
            raise ValueError(f'{selector}: output has no bound scalar value')
        lines.append(f'    {_string(selector)} => {_read(address)},')
    return '\n'.join([*lines, '  }', 'end'])


def write_model(output: Path, plan, layout, cases, programs):
    """Generate Ruby source and JSON requests for the exact cases in a bound plan.

    A reviewed execution plan, or the shared grouped schedule in the research
    case metadata, supplies calculation order. The inputs do not include any
    expected results or require a workbook parser in the generated model.
    """
    if not cases:
        raise ValueError('Ruby requires at least one bound exact case.')
    if plan is not None and any(part['device'] != 'cpu' for part in plan['partitions']):
        raise ValueError('Ruby requires an approved CPU execution plan.')
    sources, dispatch = [], []
    for number, case in enumerate(cases):
        try:
            sources.append(_case_source(plan, layout, case, programs, number))
        except (ValueError, KeyError) as exc:
            raise ValueError(f'Case {case["id"]}: {exc}') from exc
        request = _string(case['request'].decode('utf-8'))
        dispatch.append(f'  when request_key(JSON.parse({request})) then [{_string(case["id"])}, run_{number}]')
    sources.extend(['def approved(request)', '  case request_key(request)', *dispatch,
                    '  else raise ArgumentError, "Request values do not match an approved frozen case."', '  end', 'end'])
    template = _value_runtime(Path(__file__).with_name('ruby_runtime.rb').read_text(encoding='utf-8'), sources)
    output.mkdir(parents=True)
    (output / 'model.rb').write_text(template + '\n'.join(sources) + '\n\nrun_cli if $PROGRAM_NAME == __FILE__\n',
                                   encoding='utf-8', newline='\n')
    (output / 'requests').mkdir()
    for number, case in enumerate(cases):
        (output / f'requests/{number}.json').write_bytes(case['request'])
    return {path.relative_to(output).as_posix(): hash_file(path)
            for path in sorted(output.rglob('*')) if path.is_file()}
