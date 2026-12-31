"""Lower a finite exact-case schedule to CPU work and FP64 CUDA scenario kernels."""

import math
from time import perf_counter

from excel_to_act.steps.step3.operators import SIGNED_UNARY, reference_sum, sumproduct_rectangles
from excel_to_act.steps.step4.exact_case_schedule import (
    check_constrained_order, range_cells, scalar_bindings, scheduled_cells,
)
from excel_to_act.steps.step4.modular_compiler import _address_key
from excel_to_act.steps.step4.modular_runtime import binary_values, excel_sum

_CUDA_ARITHMETIC = {'+': '__dadd_rn', '-': '__dsub_rn', '*': '__dmul_rn'}
_MAX_READS = 8
_READ_LIMIT = 'a CUDA formula requires one to eight scalar read coordinates'


def _sumproduct_reads(args):
    refs, pairs = sumproduct_rectangles(args)
    if pairs > _MAX_READS:
        raise ValueError(_READ_LIMIT)
    return tuple(range_cells(ref, vector_only=False) for ref in refs)


def _finite(value):
    if type(value) not in (int, float) or not math.isfinite(value):
        raise ValueError('the trial requires finite binary64 numeric values')
    return float(value)


def _cuda_expression(tree, *, sumproduct=True):
    reads = {}

    def read(address):
        return reads.setdefault(address, f'x{len(reads)}')

    def lower(node):
        kind, *args = node
        if kind == 'literal':
            return repr(_finite(args[0]))
        if kind == 'reference' and args[0].single:
            return read(_address_key(args[0].address))
        if kind == 'unary' and args[0] in SIGNED_UNARY:
            return f'({args[0]}({lower(args[1])}))'
        if kind == 'binary' and args[0] in _CUDA_ARITHMETIC:
            return f'{_CUDA_ARITHMETIC[args[0]]}({lower(args[1])}, {lower(args[2])})'
        if sumproduct and kind == 'call' and args[0] == 'SUMPRODUCT':
            operands = [list(map(read, rectangle)) for rectangle in _sumproduct_reads(args[1])]
            total = '0.0'
            for product, *rest in zip(*operands, strict=True):
                for value in rest:
                    product = f'__dmul_rn({product}, {value})'
                total = f'__dadd_rn({total}, {product})'
            return total
        detail = args[0] if kind in ('call', 'binary', 'unary') else kind
        raise ValueError(f'unsupported CUDA operation {detail}')

    expression = lower(tree)
    if not 1 <= len(reads) <= _MAX_READS:
        raise ValueError(_READ_LIMIT)
    return expression, tuple(reads)


def _cuda_source(tree):
    expression, reads = _cuda_expression(tree)
    parameters = ', '.join(f'T x{i}' for i in range(len(reads)))
    return f'template <typename T> T e2a_scenario({parameters}) {{ return {expression}; }}', reads


def _cpu_expression(node, validate_read):
    kind, *args = node
    if kind == 'literal':
        number = _finite(args[0])
        return lambda values: number
    if kind == 'reference' and args[0].single:
        address = validate_read(_address_key(args[0].address))
        return lambda values: values[address]
    if kind == 'unary' and args[0] in SIGNED_UNARY:
        child = _cpu_expression(args[1], validate_read)
        return child if args[0] == '+' else lambda values: -child(values)
    if kind == 'binary' and args[0] in _CUDA_ARITHMETIC:
        operation, first, second = args
        left = _cpu_expression(first, validate_read)
        right = _cpu_expression(second, validate_read)
        return lambda values: binary_values(operation, left(values), right(values))
    if kind == 'call' and (ref := reference_sum(*args[:2])) is not None:
        addresses = [validate_read(address) for address in range_cells(ref)]
        return lambda values: excel_sum(*(lambda address=address: values[address] for address in addresses))
    detail = args[0] if kind in ('call', 'binary', 'unary') else kind
    raise ValueError(f'unsupported hybrid CPU operation {detail}')


def _source_values(case):
    values = {}

    def literal(address, value):
        try:
            return _finite(value)
        except (ValueError, OverflowError) as exc:
            raise ValueError(f'{case["id"]}, source {address}: {exc}') from exc

    for record in case['trace']['cells']:
        if record['role'] == 'source_value':
            address = record['address']
            values[_address_key(address)] = literal(address, record['value'])
    for override in case['raw_request']['input_overrides']:
        qualified = override['qualified_address']
        address = _address_key(qualified)
        value = literal(qualified, override['value'])
        if address in values and values[address] != value:
            raise ValueError(f'{case["id"]}, source {qualified}: frozen input differs from its trace')
        values[address] = value
    return values


def lower(plan, layout, cases, programs):
    if len(cases) < 2:
        raise ValueError('A CUDA trial requires two or more approved exact scenarios.')
    parts = {part['id']: part for part in plan['partitions']}
    owners = {owner: part for part in parts.values() for owner in part['objects']}
    gpu_objects = {owner for owner, part in owners.items() if part['device'] == 'gpu'}
    if not gpu_objects:
        raise ValueError('Approve at least one eligible GPU partition in the V6a execution plan.')
    for group in plan['recurrences']:
        if parts[group['partition']]['device'] == 'gpu':
            raise ValueError(f'{group["partition"]}: ordered recurrence must use a CPU partition in this trial.')

    inputs, targets, cells = [], [], None
    for case in cases:
        metadata = case['metadata']
        ordered, _ = scheduled_cells(plan, metadata['formula_cells'], case['trace']['edges'], backend='CUDA')
        if proof := case.get("execution_constraints"):
            check_constrained_order(ordered, proof)
        if cells is not None and ordered != cells:
            raise ValueError(f'{case["id"]}: CUDA requires the same active formula coordinates in every scenario.')
        cells = ordered
        values = _source_values(case)
        if values.keys() & {cell['address'] for cell in cells}:
            raise ValueError(f'{case["id"]}: a frozen source value overlaps a scheduled formula.')
        inputs.append({'case_id': case['id'], 'values': values})
        bindings = scalar_bindings(layout, metadata, cells)
        targets.append({selector: bindings[(variable, tuple(layout.get('target_indices', {}).get(selector, [])))]
                        for selector, variable in layout['target_bindings'].items()})

    if not gpu_objects <= {cell['variable_id'] for cell in cells}:
        raise ValueError('Every approved GPU calculation must have an active formula in the frozen scenarios.')
    available = set.intersection(*(set(case['values']) for case in inputs))
    steps = []

    def validate_read(reference):
        if reference not in available:
            raise ValueError(f'{reference} is unavailable before this formula in the approved order')
        return reference

    for cell in cells:
        owner, address = cell['variable_id'], cell['address']
        part = owners[owner]
        try:
            if part['device'] == 'gpu':
                if cell['indices'] or layout['variable_shapes'][owner]:
                    raise ValueError('CUDA requires an approved scalar calculation for each scenario lane')
                source, reads = _cuda_source(programs[address])
                for reference in reads:
                    validate_read(reference)
                work = (source, reads)
            else:
                work = _cpu_expression(programs[address], validate_read)
        except (ValueError, KeyError, OverflowError) as exc:
            raise ValueError(f'{owner} at {address}: {exc}') from exc
        steps.append((part['id'], address, work))
        available.add(address)
    for case, outputs in zip(cases, targets, strict=True):
        if not set(outputs.values()) <= available:
            raise ValueError(f'{case["id"]}: approved output is unavailable after execution.')
    return steps, inputs, targets


def cuda_device():
    try:
        import torch
        from torch.cuda import jiterator
    except (ImportError, OSError) as exc:
        raise ValueError('Install CUDA-enabled PyTorch with Jiterator on the Studio server, then retry.') from exc
    if not torch.version.cuda or not torch.cuda.is_available():
        raise ValueError('No supported NVIDIA CUDA device is available to PyTorch on the Studio server.')
    device = torch.device('cuda', torch.cuda.current_device())
    properties = torch.cuda.get_device_properties(device)
    if (properties.major, properties.minor) < (1, 3) or not callable(getattr(jiterator, '_create_jit_fn', None)):
        raise ValueError('The CUDA device and PyTorch build must support binary64 Jiterator kernels.')
    torch.cuda.synchronize(device)
    return torch, jiterator._create_jit_fn, device, {
        'backend': 'cuda', 'precision': 'binary64', 'device': properties.name,
        'device_index': device.index, 'device_bytes': properties.total_memory,
        'compute_capability': f'{properties.major}.{properties.minor}',
        'pytorch': str(torch.__version__), 'cuda_toolkit': torch.version.cuda,
        'compiler': 'PyTorch Jiterator / NVRTC',
    }


def execute(steps, inputs, targets, cuda, kernels, observed):
    start = perf_counter()
    torch, create, device, _ = cuda
    synchronized = torch.cuda.current_stream(device).synchronize
    values = [dict(row['values']) for row in inputs]
    timing = dict.fromkeys(('cpu_compute_seconds', 'host_pack_seconds', 'host_to_device_seconds',
                            'first_kernel_call_seconds', 'cuda_compute_seconds', 'device_to_host_seconds',
                            'host_unpack_seconds', 'host_to_device_bytes', 'device_to_host_bytes',
                            'device_tensor_peak_bytes', 'kernel_count'), 0)
    for partition, address, work in steps:
        try:
            if callable(work):
                tick = perf_counter()
                for row in values:
                    row[address] = _finite(work(row))
                timing['cpu_compute_seconds'] += perf_counter() - tick
                observed[partition] = 'cpu'
                continue

            source, reads = work
            tick = perf_counter()
            host = [torch.tensor([row[ref] for row in values], dtype=torch.float64, device='cpu') for ref in reads]
            timing['host_pack_seconds'] += perf_counter() - tick
            tick = perf_counter()
            operands = [tensor.to(device, non_blocking=False) for tensor in host]
            synchronized()
            timing['host_to_device_seconds'] += perf_counter() - tick

            tick = perf_counter()
            first = source not in kernels
            if first:
                kernels[source] = create(source)
            output = kernels[source](*operands)
            synchronized()
            timing['first_kernel_call_seconds' if first else 'cuda_compute_seconds'] += perf_counter() - tick
            if output.device != device or output.dtype != torch.float64 or output.shape != (len(values),):
                raise ValueError('CUDA did not return the binary64 scenario lanes on the selected device')
            observed[partition] = 'cuda'
            timing['kernel_count'] += 1
            input_bytes = sum(tensor.numel() * tensor.element_size() for tensor in operands)
            output_bytes = output.numel() * output.element_size()
            timing['host_to_device_bytes'] += input_bytes
            timing['device_to_host_bytes'] += output_bytes
            timing['device_tensor_peak_bytes'] = max(timing['device_tensor_peak_bytes'], input_bytes + output_bytes)

            tick = perf_counter()
            host_output = output.to('cpu', non_blocking=False)
            synchronized()
            timing['device_to_host_seconds'] += perf_counter() - tick
            del output, operands
            tick = perf_counter()
            for row, number in zip(values, host_output.tolist(), strict=True):
                row[address] = _finite(number)
            timing['host_unpack_seconds'] += perf_counter() - tick
        except (ValueError, RuntimeError, AssertionError, OSError) as exc:
            raise ValueError(f'{partition} at {address}: {exc}') from exc
    outputs = [{'case_id': case['case_id'], 'targets': {key: row[address] for key, address in outputs.items()},
                'cells': {address: row[address] for _, address, _ in steps}}
               for case, row, outputs in zip(inputs, values, targets, strict=True)]
    timing['end_to_end_seconds'] = perf_counter() - start
    return outputs, timing
