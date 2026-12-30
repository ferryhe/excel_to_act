"""Write a standalone Ruby model from bound calculation cases and shared ASTs."""

import json
import math
from pathlib import Path

from excel_to_act.steps.conversion_workflow import hash_file
from excel_to_act.steps.step3.calculation import ExcelError
from excel_to_act.steps.step3.operators import (
    FINITE_BINARY, FINITE_UNARY, sumproduct_rectangles, valid_call_arguments,
)
from excel_to_act.steps.step4.exact_case_schedule import (
    checked_cell_order, grouped_cell_order, range_cells, scalar_bindings, scheduled_cells,
)
from excel_to_act.steps.step4.modular_compiler import _address_key
from excel_to_act.steps.step4.modular_runtime import _CRITERION_FORMATTED_NUMBER

_BINARY = FINITE_BINARY | {'^'}


def _string(value):
    return json.dumps(value, ensure_ascii=False).replace('#', r'\#')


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
        if value in {'IF', 'SUM'} and valid_call_arguments(value, len(node[2])):
            return None
        if value == 'SUMPRODUCT':
            refs, _ = sumproduct_rectangles(node[2])
            if any(ref.shape[0] >= 1_048_576 for ref in refs):
                raise ValueError('Ruby requires a bounded reference rectangle')
            return refs
    detail = value if kind in ('call', 'binary', 'unary') else kind
    raise ValueError(f'unsupported Ruby operation or argument form {detail}')


def _range(ref):
    return '[' + ', '.join(map(_read, range_cells(ref, vector_only=False))) + ']'


def _expression(node, *, sum_argument=False):
    kind, *args = node
    rectangles = ruby_operand(node, sum_argument=sum_argument)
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
        if name == 'SUM':
            terms = [_expression(arg, sum_argument=True) for arg in operands]
            return 'excel_sum(' + ', '.join(terms) + ')'
        return 'sumproduct(' + ', '.join(map(_range, rectangles)) + ')'


def _case_source(plan, layout, case, programs, number):
    trace, metadata = case['trace'], case['metadata']
    formulas = metadata['formula_cells']
    if (metadata.get('array_instances') or any(cell['role'] != 'ordinary_formula' for cell in formulas)
            or any(cell.get('single_cell_array') for cell in trace['cells'])):
        raise ValueError('Ruby does not support array formulas')
    if plan is not None:
        cells, _ = scheduled_cells(plan, formulas, trace['edges'], backend='Ruby')
    else:
        cells = grouped_cell_order(metadata['calculation_steps'], formulas)
        checked_cell_order(cells, trace['edges'])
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
    for cell in cells:
        address = cell['address']
        try:
            expression = _expression(programs[address])
        except (ValueError, KeyError, OverflowError) as exc:
            raise ValueError(f'{address}: {exc}') from exc
        lines.append(f'  values[{_string(address)}] = cell_value({expression})')
    bindings = scalar_bindings(layout, metadata, cells)
    emitted = raw.keys() | {cell['address'] for cell in cells}
    lines.append('  {')
    for selector, owner in layout['target_bindings'].items():
        address = bindings.get((owner, tuple(layout.get('target_indices', {}).get(selector, []))))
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
    template = Path(__file__).with_name('ruby_runtime.rb').read_text(encoding='utf-8').replace(
        '@NUMBER_TEXT@', _CRITERION_FORMATTED_NUMBER.pattern.replace('(?P<', '(?<'))
    output.mkdir(parents=True)
    (output / 'model.rb').write_text(template + '\n'.join(sources) + '\n\nrun_cli if $PROGRAM_NAME == __FILE__\n',
                                   encoding='utf-8', newline='\n')
    (output / 'requests').mkdir()
    for number, case in enumerate(cases):
        (output / f'requests/{number}.json').write_bytes(case['request'])
    return {path.relative_to(output).as_posix(): hash_file(path)
            for path in sorted(output.rglob('*')) if path.is_file()}
