"""Coordinates and dependency order shared by finite backend trials."""

from openpyxl.utils.cell import coordinate_to_tuple, get_column_letter

from excel_to_act.references import static_range
from excel_to_act.steps.step4.modular_compiler import _address_key


def is_vector(ref):
    return ref.min_col == ref.max_col or ref.min_row == ref.max_row


def range_cells(ref, *, vector_only=True):
    if vector_only and not is_vector(ref):
        raise ValueError(f'only a one-dimensional SUM range is supported: {ref.address}')
    return [f'{ref.sheet.casefold()}!{get_column_letter(col)}{row}'
            for row in range(ref.min_row, ref.max_row + 1)
            for col in range(ref.min_col, ref.max_col + 1)]


def scheduled_cells(plan, formulas, edges, *, backend, active_targets=None):
    order = {key: index for index, key in enumerate(plan['order'])}
    groups = {key: group['objects'][0] for group in plan['recurrences'] for key in group['objects']}

    def key(cell):
        owner = cell['variable_id']
        group = groups.get(owner)
        indices = cell['indices']
        if owner not in order or len(indices) > 1 or cell['role'] != 'ordinary_formula':
            raise ValueError(f'{owner} at {cell["address"]}: unsupported {backend} shape or formula binding')
        if group and len(indices) != 1:
            raise ValueError(f'{owner} at {cell["address"]}: ordered recurrence requires one logical row axis')
        return order[group or owner], indices[0] if indices else 0, order[owner], cell['address']

    return checked_cell_order(sorted(formulas, key=key), edges, active_targets=active_targets)


def checked_cell_order(cells, edges, *, active_targets=None):
    """Require each active prerequisite to precede its consumer, optionally keeping its target closure."""
    slots = {cell['address']: index for index, cell in enumerate(cells)}
    dependencies = {} if active_targets is not None else None
    for edge in edges:
        consumer = _address_key(edge['consumer'])
        if consumer not in slots:
            continue
        owner = cells[slots[consumer]]['variable_id']
        ref = static_range(edge['prerequisite'], '')
        if ref is None or not ref.sheet:
            continue
        if ref.min_row == 1 and ref.max_row == 1_048_576:
            sheet = ref.sheet.casefold()
            prerequisites = (address for address in slots
                             for tab, local in (address.rsplit('!', 1),)
                             if tab == sheet and ref.min_col <= coordinate_to_tuple(local)[1] <= ref.max_col)
        else:
            prerequisites = range_cells(ref, vector_only=False)
        for prerequisite in prerequisites:
            if prerequisite in slots:
                if slots[consumer] <= slots[prerequisite]:
                    raise ValueError(f'{owner} at {consumer}: reviewed row order reads {prerequisite} before it is available')
                if dependencies is not None:
                    dependencies.setdefault(consumer, set()).add(prerequisite)
    if dependencies is not None:
        active = set()
        pending = list(active_targets)
        while pending:
            address = pending.pop()
            if address not in active:
                active.add(address)
                pending.extend(dependencies.get(address, ()))
        cells = [cell for cell in cells if cell['address'] in active]
        slots = {cell['address']: index for index, cell in enumerate(cells)}
    return cells, slots


def scalar_bindings(layout, metadata, cells):
    return {(item['variable_id'], tuple(item['indices'])): item['address']
            for item in (*layout['raw_bindings'], *metadata['fixed_raw_bindings'], *cells)}


def grouped_cell_order(steps, cells):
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
