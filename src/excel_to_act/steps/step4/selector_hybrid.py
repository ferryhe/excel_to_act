"""Export independent selector lanes. Each lane follows the original ordered bound cells."""

from hashlib import sha256
import json
from pathlib import Path
import shutil

from excel_to_act.steps.step3.calculation import OPERATOR_SEMANTICS_VERSION
from excel_to_act.steps.step4.period_bounds import selector_period_bounds, selector_segment_starts
from excel_to_act.steps.step4.selector_model import (
    _batch_steps, _coordinate_source, _expression, _selector_binding, _source, _walk,
)


def _digest(value):
    return sha256(json.dumps(value, allow_nan=False).encode()).hexdigest()


def _slots(node):
    return {item[1] for item in _walk(node) if item[0] == "slot"}


def _bound_literal(steps, node):
    while node[0] == "slot":
        node = steps[node[1]][1]
    return node if node[0] == "literal" else None


def _partition(steps, outputs, *, period_groups=()):
    dependencies = [_slots(expr) for _, expr in steps]

    def closure(roots):
        needed, pending = set(), list(roots)
        while pending:
            slot = pending.pop()
            if slot not in needed:
                needed.add(slot)
                pending.extend(dependencies[slot])
        return needed

    # Keep exact decimal rounding and unguarded table routing with their prerequisites.
    # An INDEX inside IF stays inline, including any error from an active branch.
    host = closure(i for i, (_, expr) in enumerate(steps)
                   if expr[0] in ("INDEX", "input")
                   or any(node[0] == "ROUND" for node in _walk(expr)))
    # Keep literal outputs on the host while loading constants from device data.
    host.update(closure(i for output in outputs if _bound_literal(steps, output) for i in _slots(output)))
    while True:
        for i, (_, expr) in enumerate(steps):
            if expr[0] == "slot" and expr[1] in host:
                host.add(i)
        # Keep a split verified period group and its prerequisites together.
        split = [slot for group in period_groups if group & host and group - host for slot in group]
        if not split:
            break
        host.update(closure(split))
    direct, links = [], []
    for ordinal, output in enumerate(outputs):
        ancestors = closure(_slots(output))
        if ancestors - host:
            direct.append(ordinal)
        links.append(dict(cpu_steps=len(ancestors & host), device_steps=len(ancestors - host),
                          closure_sha256=_digest([output, sorted(ancestors)])))
    device_reads = {dep for i, deps in enumerate(dependencies) if i not in host for dep in deps & host}
    fixed_inputs = {dep: literal[1] for dep in sorted(device_reads)
                    if (literal := _bound_literal(steps, ("slot", dep))) is not None}
    inputs = sorted(device_reads - fixed_inputs.keys())
    return host, inputs, fixed_inputs, direct, links


def native_partition(plan, constraints):
    """Apply the Rust-host partition, keeping proven period groups together."""
    periods = selector_period_bounds(plan, constraints) if constraints is not None else None
    groups = [{slot for slot, _ in group["members"]} for group in (periods or {}).get("groups", ())]
    return periods, _partition(plan[1], plan[2], period_groups=groups)


def _route(plan, host, inputs, direct, constraints=None, *, reuse=None, groups=None):
    tables, steps, outputs = plan
    lines = ["def route(n):", f"    v = [0.0] * {max(host, default=-1) + 1}"]
    if reuse is None:
        for i in sorted(host):
            lines.append(f"    v[{i}] = {_expression(steps[i][1], tables)}")
    else:
        lines[0] = "def route_batch(n, scope):"
        lines.append(_coordinate_source(constraints, False)[1])
        lines.extend(_batch_steps(plan, reuse, sorted(host)))
    row = ["None" if i in direct else _expression(o, tables) for i, o in enumerate(outputs)]
    values = ["n", *(f"v[{i}]" for i in inputs)]
    extra = ""
    if groups is not None:
        lines[0] = ("def route_layout(n):" if reuse is None else "def route_layout_batch(n, scope):")
        endpoints = [_expression(group["endpoint"], tables) for group in groups]
        extra = f", [{', '.join(endpoints)}]"
    lines.append(f"    return [{', '.join(row)}], [{', '.join(values)}]{extra}")
    return "\n".join(lines) + "\n"


def _kernel(
    plan, host, inputs, fixed_inputs, direct, tile, *, groups=None, segments=None, ticket=False
):
    period_members = {slot: (number, period) for number, group in enumerate(groups or ())
                      for slot, period in group["members"]}
    tables, steps, outputs = plan
    static, offsets, code, templates = list(fixed_inputs.values()), {}, [], {}
    starts = selector_segment_starts(segments) if segments is not None else {}
    jumps, segment_cases = {}, {}
    workspace = max(len(steps), 1) + (len(segments["groups"]) if segments is not None else 0)

    def emit(node):
        op, *args = node
        if op == "input":
            return "row[0]"
        if op in ("literal", "slot"):
            k = len(operands)
            operands.append(args[0])
            return f"p[{k}]" if op == "literal" else f"v[(int)p[{k}]]"
        if op == "INDEX":
            name, row, *col = args
            data = tables[name]
            if name not in offsets:
                offsets[name] = len(static)
                static.extend(n for values in data for n in values)
            width = len(data[0])
            j = f"index_of({emit(col[0])},{width},bad)" if col else "0"
            return f"x[{offsets[name]}+index_of({emit(row)},{len(data)},bad)*{width}+{j}]"
        if op == "negate":
            return f"(-{emit(args[0])})"
        if op == "compare":
            return f"({emit(args[1])} {args[0]} {emit(args[2])})"
        if op == "IF":
            test, yes, no = map(emit, args)
            return f"({test} ? (bad ? 0.0 : {yes}) : (bad ? 0.0 : {no}))"
        if op == "SUM":
            return "(" + "+".join(map(emit, args)) + ")"
        if op == "product":
            return "(" + "*".join(map(emit, args)) + ")"
        if op == "SUMPRODUCT":
            # Long direct ranges need a loop, not hundreds of unrolled indexed loads.
            if all(child[0] == "slot" for term in args for child in term[1:]):
                start = len(operands)
                operands.extend(child[1] for term in args for child in term[1:])
                return f"dot(v,p+{start},{len(args)},{len(args[0])-1},bad)"
            return "checked(0.0+" + "+".join(map(emit, args)) + ",bad)"
        if op == "^":
            return f"power({emit(args[0])},{emit(args[1])},bad)"
        a, b = map(emit, args[:2])
        if op == "power_positive_exponent":
            return f"checked(pow({a},{b}),bad)"
        if op in {"MOD", "checked_mod"}:
            return f"excel_mod({a},{b},bad)"
        if op in ("MIN", "MAX"):
            return f"f{op.lower()}({a},{b})"
        if op == "checked_div":
            return f"checked({a}/{b},bad)"
        if op in ("+", "-", "*", "/"):
            return f"({a}{op}{b})"
        raise ValueError(f"unsupported CUDA expression {op}")

    def mark_segment(number, group, run, first):
        begin, end = run["span"]
        count = end - begin

        def operand(value):
            operand_index = len(operands)
            operands.append(value)
            return f"p[{operand_index}]"

        def location(slot):
            return f"v[(int){operand(slot)}]"

        cutoff = location(len(steps) + number)
        lines = []
        if first:
            limit = segments["integer_limit"]
            domain = (
                " && ".join(
                    f"period_integer({emit(expr)}, {limit}.0)" for expr in group["domain_operands"]
                )
                or "true"
            )
            start, endpoint = (emit(group[key]) for key in ("origin", "endpoint"))
            strict = int(group["comparison"] == "<")
            lines.append(
                f"if (cut) {cutoff} = ({domain}) ? ({endpoint}) - ({start}) - {strict}.0"
                f" : {group['end']}.0;"
            )
        tests = [f"cut && {cutoff} < {operand(run['period'])}"]
        tests.extend(f"isfinite({location(slot)})" for slot in run["finite_slots"])
        lines.append(f"if ({' && '.join(tests)}) {{")
        lines.extend(
            f"{location(slot)} = {emit(expr)};"
            for slot, expr in zip(range(begin, end), run["fill"], strict=True)
        )
        jump = operand(0)
        lines.extend(
            [
                f"p += (int){jump}; i += {count};",
                f"++skipped_periods; skipped_slots += {count};",
                "continue;",
                "}",
                f"p += {len(operands)};",
                "continue;",
            ]
        )
        # A negative opcode jumps over the original dispatches after writing their proved values.
        opcode = segment_cases.setdefault(tuple(lines), -1 - len(segment_cases))
        operand_start = len(code) + 2
        code.extend((-1, opcode, *operands))
        jumps[end - 1] = (operand_start, len(code) - 1)

    for i, (_, expr) in enumerate(steps):
        if i not in host:
            operands = []
            if i in starts:
                mark_segment(*starts[i])
                operands = []
            body = emit(expr)
            if i in period_members:
                number, period = period_members[i]
                bound = len(inputs) + 1 + number
                operands.append(period)
                body = f"(row[{bound}] < p[{len(operands)-1}] ? (++omitted, 0.0) : {body})"
            opcode = templates.setdefault((body, len(operands)), len(templates))
            code.extend([i, opcode, *operands])
            if i in jumps:
                operand_start, jump = jumps[i]
                code[jump] = len(code) - operand_start
    prefix = len(static) + len(code)
    input_width = len(inputs) + 1
    row_start = prefix + 1
    output_width = len(direct) + 1
    if groups is not None:
        input_width += len(groups)
        row_start += 1
        output_width += 2
    if segments is not None:
        row_start += 1
        output_width += 2
    if ticket:
        row_start += 1
        output_width += 1
    lines = [
        f'extern "C" {{ __device__ double workspace[{workspace}][{tile}]; }}',
        *([_CUDA_SEGMENT_DOMAIN] if segments is not None else []),
        _CUDA,
        f"    if (lane >= x[{prefix}]) return;",
        f"    const double *row = x + {row_start} + lane * {input_width};",
        "    Row v{lane};",
        "    bool bad = false;",
    ]
    if groups is not None:
        lines.append("    int omitted = 0;")
    if segments is not None:
        lines.extend(
            (
                f"    const bool cut = x[{prefix + 1}] != 0.0;",
                "    int skipped_periods = 0, skipped_slots = 0;",
            )
        )
    lines.extend(f"    v[{slot}] = row[{j}];" for j, slot in enumerate(inputs, 1))
    lines.extend(f"    v[{slot}] = x[{j}];" for j, slot in enumerate(fixed_inputs))
    lines += [
        f"    const double *p = x + {len(static)};",
        f"    for (int i=0; i<{len(steps) - len(host) + len(starts)}; ++i) {{",
        "        const int dst = (int)*p++;",
        "        switch ((int)*p++) {",
    ]
    for statements, opcode in segment_cases.items():
        lines.append(f"        case {opcode}: {{")
        lines.extend(f"            {statement}" for statement in statements)
        lines.append("        }")
    for (body, count), opcode in templates.items():
        lines.append(f"        case {opcode}: v[dst] = {body}; p += {count}; break;")
    lines += ["        }", "        bad |= !isfinite(v[dst]);", "    }",
              f"    out += lane * {output_width};"]
    lines.extend(f"    out[{j}] = v[{outputs[i][1]}];" for j, i in enumerate(direct))
    lines.append(f"    out[{len(direct)}] = bad;")
    if groups is not None:
        lines.extend((f"    out[{len(direct)+1}] = x[{prefix+1}];",
                      f"    out[{len(direct)+2}] = omitted;"))
    if segments is not None:
        lines.extend(
            (
                f"    out[{len(direct) + 1}] = skipped_periods;",
                f"    out[{len(direct) + 2}] = skipped_slots;",
            )
        )
    if ticket:
        lines.append(f"    out[{output_width - 1}] = x[{row_start - 1}];")
    lines.append("}")
    return "\n".join(lines) + "\n", static + code, len(templates) + len(segment_cases)


def _layout_period_groups(proof, host):
    if proof is None:
        return [], [], ["no_verified_selector_coordinates"]
    groups, retained, reasons = [], [], set(proof["retention_reasons"])
    for group in proof["groups"]:
        device_members = sum(slot not in host for slot, _ in group["members"])
        if device_members != len(group["members"]):
            reasons.add("group_has_host_members")
        elif _slots(group["endpoint"]) - host:
            reasons.add("endpoint_needs_device_values")
        else:
            groups.append(group)
            continue
        if device_members:
            retained.append(device_members)
    return groups, retained, sorted(reasons)


def write_selector_hybrid(source, output, selector, targets, lower, upper, *, evidence=None, device_layouts=False,
                          memory_bytes=None, budget_trace=None):
    """Write a new self-contained selector package, with optional CUDA bindings at run time."""
    if type(device_layouts) is not bool:
        raise ValueError("device_layouts must be a boolean")
    if not targets or len(set(targets)) != len(targets):
        raise ValueError("expected distinct outputs")
    plan, constraints, reuse = _selector_binding(source, selector, targets, lower, upper, evidence,
                                                  memory_bytes=memory_bytes, budget_trace=budget_trace)
    from excel_to_act.steps.step4.selector_evidence import _admit_serialization, _proof_limit

    _admit_serialization(plan, constraints, reuse, memory_bytes, budget_trace)
    with _proof_limit(memory_bytes):
        tables, steps, _ = plan
        host, inputs, fixed_inputs, direct, links = _partition(steps, plan[2])
        # Explicitly bound the shared workspace instead of reserving a large local array per thread.
        tile = min(4096, max(128, upper - lower + 1))
        kernel, constants, shapes = _kernel(plan, host, inputs, fixed_inputs, direct, tile)
        output = Path(output)
        output.mkdir()
        periods = selector_period_bounds(plan, constraints) if device_layouts and constraints is not None else None
        python = _source(plan, selector, targets, lower, upper, constraints=constraints, reuse=reuse, periods=periods)
        python += _route(plan, host, inputs, direct)
        if reuse is not None:
            python += _route(plan, host, inputs, direct, constraints, reuse=reuse)
        layout = None
        if device_layouts:
            groups, retained, reasons = _layout_period_groups(periods, host)
            python += _route(plan, host, inputs, direct, groups=groups)
            if reuse is not None:
                python += _route(plan, host, inputs, direct, constraints, reuse=reuse, groups=groups)
            layout_kernel, layout_constants, _ = _kernel(plan, host, inputs, fixed_inputs, direct, tile, groups=groups)
            (output / "layout.cu").write_text(layout_kernel, encoding="utf-8")
            (output / "layout_constants.json").write_text(json.dumps(layout_constants, allow_nan=False), encoding="utf-8")
            device_tables = sorted({node[1] for i, (_, expr) in enumerate(steps) if i not in host
                                    for node in _walk(expr) if node[0] == "INDEX"})
            layout = {
                "groups": groups, "retained_group_periods": retained, "retention_reasons": reasons,
                "coordinates": constraints["scope"]["coordinate_map"] if constraints is not None else None,
                "inputs": len(inputs) + 1 + len(groups),
                "retained_device_slots": len(steps) - len(host) - sum(len(group["members"]) for group in groups),
                "device_tables": {name: [len(tables[name]), len(tables[name][0])] for name in device_tables},
            }
        (output / "model.py").write_text(python, encoding="utf-8")
        (output / "kernel.cu").write_text(kernel, encoding="utf-8")
        (output / "constants.json").write_text(json.dumps(constants, allow_nan=False), encoding="utf-8")
        shutil.copyfile(Path(__file__).with_name("hybrid_runtime.py"), output / "device.py")
        shutil.copyfile(Path(__file__).with_name("selector_runtime.py"), output / "batch.py")
        shutil.copyfile(Path(__file__).with_name("ordered_output.py"), output / "ordered_output.py")
        shutil.copyfile(Path(__file__).with_name("resource_budget.py"), output / "resource_budget.py")
        source_sha = (constraints["binding"]["source_sha256"] if constraints is not None
                      else sha256(Path(source).read_bytes()).hexdigest())
        metadata = dict(source_sha256=source_sha, selector=selector,
                        operator_semantics_version=OPERATOR_SEMANTICS_VERSION,
                        targets=targets, bounds=[lower, upper], ordered_sha256=_digest(plan), tables_sha256=_digest(tables),
                        cpu_steps=len(host), device_steps=len(steps)-len(host), device_targets=direct,
                        dependencies=links, inputs=len(inputs)+1, cached=len(constants), templates=shapes,
                        tile=tile, workspace_bytes=8*tile*len(steps),
                        files={p.name: sha256(p.read_bytes()).hexdigest() for p in sorted(output.iterdir())})
        if layout is not None:
            metadata["device_layouts"] = layout
        if constraints is not None:
            metadata["execution_constraints"] = constraints
            metadata["effective_reuse"] = reuse
            device_targets = set(direct)
            metadata["generated_variant"] = {
                "cpu": "model.py", "cuda": "kernel.cu",
                "execution_phases": ["host_route", "device_kernel", "writeback"],
                "effective_reuse_sha256": reuse["sha256"],
                "effective_reuse_members": "host_step_ordinals",
                "host_step_ordinals": sorted(host),
                "device_step_ordinals": [i for i in range(len(steps)) if i not in host],
                "host_target_ordinals": [i for i in range(len(targets)) if i not in device_targets],
                "target_ordinals": direct, "device_error_flag_ordinal": len(direct),
                "serial_replay": {
                    "entrypoint": "model.calculate", "order": "execution_constraints.schedule.ordered_members",
                    "host_routing_error": "shard_prefix_through_failed_request",
                    "device_error_flag": "first_flagged_request_in_original_order",
                },
                "layout": "original_request_order", "shard_capacity": tile,
                "buffer_ownership": "one workspace lane per request in each shard",
            }
        (output / "plan.json").write_text(json.dumps(metadata, indent=2) + "\n", encoding="utf-8")


_CUDA_SEGMENT_DOMAIN = """
__device__ bool period_integer(double value, double limit) {
    return fabs(value) <= limit && trunc(value) == value;
}
"""


_CUDA = """
struct Row {
    int lane;
    __device__ double &operator[](int slot) const { return workspace[slot][lane]; }
};
__device__ double checked(double value, bool &bad) {
    bad |= !isfinite(value);
    return value;
}
__device__ double power(double base, double exponent, bool &bad) {
    bad |= !isfinite(base) || !isfinite(exponent) || (base == 0.0 && exponent <= 0.0);
    return checked(pow(base, exponent), bad);
}
__device__ int index_of(double value, int size, bool &bad) {
    if (value >= 1.0 && value < size + 1.0) return (int)value - 1;
    bad = true;
    return 0;
}
__device__ double excel_mod(double left, double right, bool &bad) {
    double rem = checked(fmod(left, right), bad);
    return rem != 0.0 && (rem < 0.0) != (right < 0.0) ? rem + right : rem;
}
__device__ double dot(Row v, const double *p, int terms, int width, bool &bad) {
    double sum = 0.0;
    #pragma unroll 1
    for (int i=0; i<terms; ++i) {
        double product = v[(int)*p++];
        for (int j=1; j<width; ++j) product *= v[(int)*p++];
        sum += product;
    }
    return checked(sum, bad);
}
extern "C" __global__ void calculate(const double *x, double *out) {
    int lane = blockIdx.x * blockDim.x + threadIdx.x;"""
