"""Export the experimental CPU and CUDA selector from one verified binding."""

from hashlib import sha256
import json
from pathlib import Path

from excel_to_act.steps.step3.calculation import OPERATOR_SEMANTICS_VERSION
from excel_to_act.steps.step4.period_bounds import (
    selector_period_bounds,
    selector_period_segments,
    selector_segment_starts,
)
from excel_to_act.steps.step4.rust_project import _string
from excel_to_act.steps.step4.resource_budget import rust_memory_source
from excel_to_act.steps.step4.selector_evidence import _address, _resolve_slot
from excel_to_act.steps.step4.selector_hybrid import (
    _digest,
    _kernel,
    _layout_period_groups,
    _partition,
    _slots,
)
from excel_to_act.steps.step4.selector_model import (
    _batch_steps, _coordinate_source, _expression, _selector_binding, _source,
)
from tools.research.issue153.protocol import file_sha


_LAYOUTS = ("original", "sorted", "bounded", "sorted-bounded", "policy", "combined")


def _profile(tables, constraints, groups, retained, segments, host):
    """Use only available host operands as ordering hints. The device checks its own cuts."""
    code = [_coordinate_source(constraints, True)[1] if constraints else "    let p = 0;"]
    limits = []
    shape = []
    for i, group in enumerate(groups):
        expr = _expression(group["endpoint"], tables, True)
        start, end = group["start"] - 1, group["end"]
        strict = int(group["comparison"] == "<")
        code.append(f"    let limit{i} = group_bound({expr}, {start}.0, {end}.0, {strict}.0);")
        limits.append(f"limit{i}")
        shape.append(f"(limit{i} - ({start}.0)) as usize")
    shape.extend(map(str, retained))
    for group in (segments or {}).get("groups", ()):
        length = len(group["segments"])
        if any(_slots(expr) - host for expr in group["domain_operands"]):
            shape.append(str(length))
            continue
        check, threshold = _segment_limit(tables, group, segments["integer_limit"], "true")
        periods = sorted(run["period"] for run in group["segments"])
        shape.append(
            f"if {check} {{ let bound = {threshold}; "
            f"{periods}.partition_point(|&period| period as f64 <= bound) }} else {{ {length} }}"
        )
    code.append(
        f"    Profile {{ policy: p, bounds: [{', '.join(limits)}], shape: [{', '.join(shape)}] }}"
    )
    ends = ", ".join(f"{group['end']}.0" for group in groups)
    return f"""
const GROUP_ENDS: &[f64] = &[{ends}];
const PROFILE_WIDTH: usize = {len(shape)};
struct Profile {{
    policy: u64,
    bounds: [f64; {len(groups)}],
    shape: [usize; PROFILE_WIDTH],
}}

fn group_bound(value: f64, start: f64, end: f64, strict: f64) -> f64 {{
    if value.abs() <= 1073741824.0 && value.trunc() == value {{
        (value - strict).clamp(start, end)
    }} else {{ end }}
}}

fn profile(input: u64, v: &[f64]) -> Profile {{
    let n = input as f64;
{chr(10).join(code)}
}}
"""


def _segment_limit(tables, group, limit, enabled):
    domain = []
    for operand in group["domain_operands"]:
        expr = _expression(operand, tables, True)
        domain.append(
            f"{{ let value: f64 = {expr}; value.abs() <= {limit}.0 && value.trunc() == value }}"
        )
    origin, endpoint = (_expression(group[key], tables, True) for key in ("origin", "endpoint"))
    strict = int(group["comparison"] == "<")
    return " && ".join((enabled, *domain)), f"({endpoint}) - ({origin}) - {strict}.0"


def _route(plan, host, inputs, direct, constraints=None, reuse=None):
    tables, steps, outputs = plan
    name, argument = ("route", "") if reuse is None else ("route_reuse", ", scope: &SelectorBatch")
    lines = [
        f"fn {name}(input: u64, layout: bool{argument}) -> (Row, [f64; INPUT_WIDTH], Option<Profile>) {{",
        "    let n = input as f64;",
        f"    let mut v = [0.0_f64; {max(host, default=-1) + 1}];",
    ]
    if reuse is None:
        lines.extend(f"    v[{i}] = {_expression(steps[i][1], tables, True)};" for i in sorted(host))
    else:
        lines.append(_coordinate_source(constraints, True)[1])
        lines.extend(_batch_steps(plan, reuse, sorted(host), rust=True))
    row = ["f64::NAN" if i in direct else _expression(node, tables, True)
           for i, node in enumerate(outputs)]
    packed = ["n", *(f"v[{i}]" for i in inputs)]
    lines.extend(
        (
            f"    ([{', '.join(row)}], [{', '.join(packed)}], layout.then(|| profile(input, &v)))",
            "}",
        )
    )
    return "\n".join(lines)


def _reuse_members(steps, reuse):
    if reuse is None:
        return set()
    addresses = {address for group in reuse["groups_by_axis"].values() for address in group}
    return ({i for i, (address, _) in enumerate(steps) if address.casefold() in addresses}
            | {i for rule in reuse["physical_indexes"].values()
               if rule["mode"] == "checked_immutable_cell" for i in rule["members"]})


def _segmented_cpu(plan, proof, constraints, reuse, math_sites):
    if proof is None:
        return "fn calculate_segmented(_: u64, _: bool, _: Option<&Optimization>) -> (Row, usize, usize) { unreachable!() }"
    tables, steps, outputs = plan
    starts = selector_segment_starts(proof)
    lines = [
        """
fn idx_at(value: f64, size: usize, address: &str, axis: &str) -> usize {
    assert!(value >= 1.0 && value < size as f64 + 1.0,
            "{address}: INDEX outside source table ({axis} {value}, size {size})");
    value as usize - 1
}

fn calculate_segmented(input: u64, cut: bool, optimization: Option<&Optimization>) -> (Row, usize, usize) {
    let n = input as f64;
    let (mut skipped_periods, mut skipped_slots) = (0, 0);""",
        f"    let mut v = [0.0_f64; {len(steps)}];",
    ]
    original = [
        f"v[{i}] = {_expression(node, tables, True, index_address=address, math_sites=math_sites)};"
        for i, (address, node) in enumerate(steps)
    ]
    if reuse is not None:
        lines.append(_coordinate_source(constraints, True)[1])
        members = sorted(_reuse_members(steps, reuse))
        batch = _batch_steps(
            plan, reuse, members, rust=True, trace_indexes=True, math_sites=math_sites
        )
        for i, statement in zip(members, batch):
            original[i] = (
                f"if let Some(scope) = optimization.and_then(|opt| opt.scope.as_ref()) {{ {statement.strip()} }}"
                f" else {{ {original[i]} }}"
            )
    slot = 0
    while slot < len(steps):
        if slot not in starts:
            lines.append(f"    {original[slot]}")
            slot += 1
            continue
        number, group, run, first = starts[slot]
        name = f"period_limit_{number}"
        if first:
            checks, threshold = _segment_limit(tables, group, proof["integer_limit"], "cut")
            lines.append(
                f"    let {name} = if {checks} {{ {threshold} }} else {{ {group['end']}.0 }};"
            )
        begin, end = run["span"]
        checks = [f"cut && {run['period']}.0 > {name}"]
        checks.extend(f"v[{dep}].is_finite()" for dep in run["finite_slots"])
        lines.append(f"    if {' && '.join(checks)} {{")
        lines.extend(
            f"        v[{member}] = {_expression(expr, tables, True)};"
            for member, expr in zip(range(begin, end), run["fill"], strict=True)
        )
        lines.extend(
            (
                "        skipped_periods += 1;",
                f"        skipped_slots += {end - begin};",
                "    } else {",
            )
        )
        lines.extend(f"        {statement}" for statement in original[begin:end])
        lines.append("    }")
        slot = end
    row = ", ".join(_expression(node, tables, True) for node in outputs)
    lines.append(f"    ([{row}], skipped_periods, skipped_slots)\n}}")
    return "\n".join(lines)


def _optimization(reuse, periods, host_reuse, variants):
    scopes = "scope: Option<SelectorBatch>," if reuse is not None else ""
    init = ""
    cpu = ""
    route = ""
    counters = ""
    if reuse is not None:
        init = """scope: if variant == "full" || variant.starts_with("segment") { None } else {
            Some(SelectorBatch::with_snapshot(snapshot, if variant == "bounded" { Some(0) } else { entries },
                                              memory, pending)?)
        },"""
        calculate = "return calculate_batch(input, scope);"
        if periods is not None:
            calculate = f"""
            if self.bounded {{
                scope.last_period_bounds.borrow_mut().clear();
                return calculate_bounded_batch(input, scope);
            }}
            {calculate}"""
        cpu = f"if let Some(scope) = &self.scope {{ {calculate} }}"
        if host_reuse:
            route = "if let Some(scope) = &self.scope { return route_reuse(input, layout, scope); }"
        period_counts = ""
        if periods is not None:
            period_counts = """
            let (processed, omitted, _) = scope.period_work();
            stats.add("processed_group_periods", processed);
            stats.add("omitted_group_periods", omitted);"""
        counters = f"""
        if let Some(scope) = &self.scope {{
            for (total, hits) in stats.formula_reuses.iter_mut().zip(scope.formula_reuses_by_axis()) {{
                *total += hits;
            }}
            stats.add("index_reads", scope.index_reads.get());
            stats.add("cache_entries", scope.entries.borrow().len());
            stats.add("cache_capacity", scope.limit);
            stats.add("cache_allocation_upper_bytes", scope.cache_upper_bytes());
            stats.add("formula_preparations", scope.counts.get()[..3].iter().sum());
            stats.add("cache_hits", scope.hits.get()[..3].iter().sum());
            stats.cache_budget = Some(scope.budget.json.clone());
            {period_counts}
        }}"""
    cache_entry_bytes = "CACHE_ENTRY_BYTES" if reuse is not None else "0"
    batch_work_bytes = "BATCH_WORK_BYTES" if reuse is not None else "0"
    cache_growth = (
        """
        fn remaining<K, V>(entries: &std::collections::HashMap<K, V>, limit: usize) -> usize {
            if entries.capacity() >= limit { return 0; }
            // The snapshot already charges the resident table. Deduct only its payload,
            // keeping the control, spare bucket and replacement-table allowance.
            let payload = entries.capacity().saturating_mul(std::mem::size_of::<(K, V)>());
            limit.saturating_mul(CACHE_ENTRY_BYTES).saturating_sub(payload)
        }
        self.scope.as_ref().map_or(0, |s| remaining(&s.entries.borrow(), s.limit))"""
        if reuse is not None
        else "0"
    )
    throttle = (
        """
        if let Some(scope) = &self.scope {
            if scope.requested.is_some() { return; }
            let capacity = scope.entries.borrow().capacity();
            scope.active_limit.set(scope.limit.min(capacity.max(room / CACHE_ENTRY_BYTES)));
        }"""
        if reuse is not None
        else ""
    )
    return f"""
mod selector_cuda;
mod selector_runtime;

const CPU_VARIANTS: &[&str] = &{json.dumps(variants["cpu"])};
const CUDA_VARIANTS: &[&str] = &{json.dumps(variants["require-device"])};

struct Optimization {{
    bounded: bool,
    {scopes}
}}

impl Optimization {{
    fn new(variant: &str, snapshot: &resource_budget::Snapshot, entries: Option<usize>,
           memory: Option<u64>, pending: u64)
        -> Result<Self, String> {{
        Ok(Self {{ bounded: variant.ends_with("bounded"), {init} }})
    }}

    fn required_cache_bytes(variant: &str, entries: Option<usize>) -> usize {{
        if variant == "full" || variant.starts_with("segment") {{ return 0; }}
        let required = if variant == "bounded" {{ 0 }} else {{ entries.unwrap_or(0) }};
        required.saturating_mul({cache_entry_bytes}).saturating_add({batch_work_bytes})
    }}

    fn cache_growth_bytes(&self) -> usize {{
        {cache_growth}
    }}

    fn throttle(&self, room: usize) {{
        {throttle}
    }}

    fn cpu(&self, input: u64) -> Row {{
        {cpu}
        calculate_cpu(input)
    }}

    fn route(&self, input: u64, layout: bool) -> (Row, [f64; INPUT_WIDTH], Option<Profile>) {{
        {route}
        route(input, layout)
    }}

    fn record(&self, stats: &mut selector_runtime::Stats) {{
        {counters}
    }}
}}

fn main() -> std::process::ExitCode {{
    selector_runtime::main()
}}
"""


def _identity_keys(plan, constraints, targets):
    if constraints is None:
        return {}
    tables, steps, outputs = plan
    by_address = dict(zip(map(_address, targets), outputs, strict=True))
    scope = constraints["scope"]
    keys = {}
    for axis, identity in scope["identities"].items():
        roles = scope["lookup_roles"].get(identity.get("key_source"))
        if roles is not None:
            _, table, *_ = _resolve_slot(by_address[identity["identity_output"]], steps)
            values = tables[table]
            keys[axis] = [row[0] for row in values] if roles[0] == axis else values[0]
    return keys


def native_contract(plan):
    keys = (
        "variants",
        "cuda",
        "device_layouts",
        "tile",
        "device_targets",
        "input_width",
        "host_steps",
        "device_steps",
        "workspace_bytes",
        "period_segments",
        "kernel_sha256",
    )
    if "cpu_math" in plan:
        keys += ("cpu_math",)
    return _digest({key: plan.get(key) for key in keys})


def generate(
    source,
    output,
    selector,
    targets,
    lower,
    upper,
    *,
    evidence=None,
    memory_bytes=None,
    budget_trace=None,
    period_segments=False,
    cpu_math=False,
    id_columns=None,
):
    """Write source and traceable operands. Optional CUDA is loaded by the binary at runtime."""
    if not targets or len(set(map(_address, targets))) != len(targets):
        raise ValueError("expected distinct targets")
    if type(cpu_math) is not bool:
        raise ValueError("cpu_math must be a boolean")
    if id_columns is not None and (
        not cpu_math or type(id_columns) is not int or not 0 <= id_columns <= min(2, len(targets))
    ):
        raise ValueError("id_columns requires CPU math and zero, one or two leading targets")
    if type(period_segments) is not bool:
        raise ValueError("period_segments must be a boolean")
    source, output = Path(source), Path(output)
    source_sha = file_sha(source)
    facts = {}
    plan, constraints, reuse = _selector_binding(source, selector, targets, lower, upper, evidence, facts=facts,
                                                  memory_bytes=memory_bytes, budget_trace=budget_trace)
    if file_sha(source) != source_sha:
        raise ValueError("selector source changed during generation")
    from excel_to_act.steps.step4.selector_evidence import (
        _admit_serialization,
        _proof_limit,
        _proof_phase,
    )

    _admit_serialization(plan, constraints, reuse, memory_bytes, budget_trace)
    if period_segments:
        _proof_phase(
            "selector period segments", memory_bytes, budget_trace, prediction=2048 * len(plan[1])
        )
    with _proof_limit(memory_bytes):
        tables, steps, outputs = plan
        periods = selector_period_bounds(plan, constraints) if constraints is not None else None
        groups = periods["groups"] if periods is not None else []
        period_groups = [{slot for slot, _ in group["members"]} for group in groups]
        host, inputs, fixed, direct, links = _partition(steps, outputs, period_groups=period_groups)
        tile = min(4096, max(128, upper - lower + 1))
        kernel, constants, templates = _kernel(plan, host, inputs, fixed, direct, tile)
        reuse_members = _reuse_members(steps, reuse)
        host_reuse = bool(host & reuse_members)
        variants = {"cpu": ["full"], "require-device": ["full"] if direct else []}
        if reuse_members:
            variants["cpu"].append("reuse")
        if host_reuse and direct:
            variants["require-device"].append("reuse")
        if groups:
            variants["cpu"].append("bounded")
            if reuse_members:
                variants["cpu"].append("reuse-bounded")
        variants["auto"] = list(variants["cpu"])
        period_count = f"Some({sum(map(len, period_groups))})" if period_groups else "None"
        period_slots = {slot: {"group": i, "period": period} for i, group in enumerate(groups)
                        for slot, period in group["members"]}
        bound = {
            "steps": [{"slot": i, "address": address, "expression": expr,
                       "phase": "host" if i in host else "device", **period_slots.get(i, {})}
                      for i, (address, expr) in enumerate(steps)],
            "outputs": [{"ordinal": i, "address": address, "expression": expr}
                        for i, (address, expr) in enumerate(zip(targets, outputs, strict=True))],
            "tables": {name: {"shape": [len(values), len(values[0])], "sha256": _digest(values),
                              "address": (facts["tables"][name] if reuse is None
                                          else reuse["physical_indexes"][name]["source"])}
                       for name, values in tables.items()},
            "coordinate_map": constraints["scope"]["coordinate_map"] if constraints is not None else None,
            "identity_keys": _identity_keys(plan, constraints, targets),
            "host_device_inputs": {"slots": inputs, "fixed": fixed},
        }
        bound_bytes = (json.dumps(bound, ensure_ascii=False, indent=2, allow_nan=False) + "\n").encode()
        ordered_digest = _digest(plan)
        mapping_digest = sha256(bound_bytes).hexdigest()
        kernel_digest = sha256(kernel.encode()).hexdigest()
        segments, segment_files, segment_summary, segment_values = None, {}, None, []
        if period_segments:
            segments = selector_period_segments(plan, constraints, host, inputs + list(fixed))
            segments.update(ordered_sha256=ordered_digest, mapping_sha256=mapping_digest)
            # Keep the full renderer and its operands resident while producing the second device image.
            cells = sum(len(table) * len(table[0]) for table in tables.values())
            _proof_phase(
                "selector segment serialization",
                memory_bytes,
                budget_trace,
                prediction=160 * cells + 2048 * len(steps),
            )
            segment_kernel, segment_values, _ = _kernel(
                plan, host, inputs, fixed, direct, tile, segments=segments
            )
            segment_files = {
                "period-segments.json": json.dumps(segments, indent=2, allow_nan=False) + "\n",
                "kernel-segments.cu": segment_kernel,
                "constants-segments.json": json.dumps(segment_values, allow_nan=False),
            }
            opportunities = [run for group in segments["groups"] for run in group["segments"]]
            segment_summary = {
                "schema_version": segments["schema_version"],
                "sha256": sha256(segment_files["period-segments.json"].encode()).hexdigest(),
                "kernel_sha256": sha256(segment_kernel.encode()).hexdigest(),
                "group_periods_per_row": len(opportunities),
                "skippable_slots_per_row": sum(
                    run["span"][1] - run["span"][0] for run in opportunities
                ),
                "workspace_bytes": 8 * tile * (max(len(steps), 1) + len(segments["groups"])),
            }
            variants["cpu"].extend(("segment-full", "segmented"))
            if reuse_members and opportunities:
                variants["cpu"].append("reuse-segmented")
            if direct:
                variants["require-device"].extend(("segment-full", "segmented"))
                if host_reuse and opportunities:
                    variants["require-device"].append("reuse-segmented")
        layout_groups, retained, reasons = _layout_period_groups(periods, host)
        layouts = list(_LAYOUTS) if direct and constraints is not None else []
        layout_values = []
        if layouts:
            layout_code, layout_values, _ = _kernel(
                plan, host, inputs, fixed, direct, tile, groups=layout_groups
            )
            segment_files["kernel-layout.cu"] = layout_code
            segment_files["constants-layout.json"] = json.dumps(layout_values, allow_nan=False)
        if layouts and segments is not None:
            ticket_kernel, _, _ = _kernel(
                plan, host, inputs, fixed, direct, tile, segments=segments, ticket=True
            )
            segment_files["kernel-segments-layout.cu"] = ticket_kernel
        layout_digests = {
            name: sha256(code.encode()).hexdigest()
            for name, code in segment_files.items()
            if name.endswith("-layout.cu")
        }
        metadata = {
            "schema_version": "step5.selector_native_research.v1",
            "qualification": "research_only",
            "source_sha256": source_sha,
            "ordered_sha256": ordered_digest,
            "mapping_sha256": mapping_digest,
            "kernel_sha256": kernel_digest,
            "tables_sha256": _digest(tables),
            "operator_semantics_version": OPERATOR_SEMANTICS_VERSION,
            "selector": selector,
            "targets": targets,
            "bounds": [lower, upper],
            "dependencies": links,
            "host_steps": len(host),
            "device_steps": len(steps) - len(host),
            "device_targets": direct,
            "input_width": len(inputs) + 1,
            "cached": len(constants),
            "templates": templates,
            "tile": tile,
            "workspace_bytes": 8 * tile * max(len(steps), 1),
            "variants": variants,
            "effective_reuse": reuse,
            "period_bounds": periods,
            "execution_constraints": constraints,
            "exclusions": {
                **(
                    {}
                    if layouts
                    else {"device_layouts_159": "no verified coordinates or device targets"}
                ),
                "automatic_device": "no qualified selection policy for this research entry",
                "errors": "only finite result rows; an active Excel error fails the whole attempt",
                **({"reuse": "no proved eligible reuse members"} if not reuse_members else {}),
                **({"bounded": "no proved numeric-zero group suffix"} if not groups else {}),
            },
            "cuda": {
                "platforms": ["linux", "windows"],
                "fp": "binary64",
                "flags": ["--fmad=false"],
                "tile_order": "original",
                "device_ordinal": "runtime",
                "threads_per_block": 128,
                "serial_full_tile_sm_widths": [64, 32],
            },
            "device_layouts": {
                "names": layouts,
                "groups": layout_groups,
                "retained_group_periods": retained,
                "retention_reasons": reasons,
                "kernels": layout_digests,
                "inputs": 1 + len(inputs) + len(layout_groups),
                "group_cut": ["bounded", "sorted-bounded", "combined"],
                "segmented_cut": "segment proof only",
            },
        }
        math_sites = ()
        if cpu_math:
            from tools.research.issue165.math_sites import classify, trial_source

            # The shared host still parses device options, but this build only admits CPU.
            metadata["variants"] = {"cpu": variants["cpu"]}
            metadata["device_layouts"]["names"] = []
            metadata["exclusions"]["device_layouts_159"] = "CPU math requires forced cpu mode"
            _proof_phase("CPU math sites", memory_bytes, budget_trace, prediction=2048 * len(steps))
            identities = constraints["scope"]["identities"].values() if constraints else ()
            keys = {
                axis.get(key)
                for axis in identities
                for key in ("identity_output", "position_output")
            }
            ordinal = {i for i, target in enumerate(targets) if _address(target) in keys}
            if id_columns is not None:
                ordinal.update(range(id_columns))
            elif not constraints:
                # Without a role declaration the verifier may require either leading ID.
                ordinal.update(range(min(2, len(targets))))
            math_sites, metadata["cpu_math"] = classify(plan, upper, ordinal)
            if id_columns is not None:
                metadata["cpu_math"]["id_columns"] = id_columns
            segment_files["selector_math.rs"] = (
                Path(__file__).with_name("selector_math.rs").read_text("utf-8")
            )
        rust = _source(
            plan,
            selector,
            targets,
            lower,
            upper,
            rust=True,
            constraints=constraints,
            reuse=reuse,
            periods=periods if groups else None,
            native=True,
            math_sites=math_sites,
        )
        if cpu_math:
            rust += trial_source(
                any(s["operation"] == "checked_mod" for s in metadata["cpu_math"]["sites"])
            )
        if segments is not None:
            metadata["period_segments"] = segment_summary
        if reuse is None:
            rust += "mod resource_budget {\n" + rust_memory_source() + "\n}\n"
        metadata["native_contract_sha256"] = native_contract(metadata)
        rust += f"""
const NATIVE_CONTRACT: &str = "{metadata["native_contract_sha256"]}";
type Row = [f64; {len(targets)}];
const LOWER: u64 = {lower};
const UPPER: u64 = {upper};
const INPUT_WIDTH: usize = {len(inputs) + 1};
const TILE: usize = {tile};
const DEFAULT_THREADS: usize = {metadata["cuda"]["threads_per_block"]};
const SERIAL_FULL_TILE_SM_WIDTHS: &[usize] = &{metadata["cuda"]["serial_full_tile_sm_widths"]};
const WORKSPACE_BYTES: usize = {metadata["workspace_bytes"]};
const PERIOD_GROUP_MEMBERS: Option<usize> = {period_count};
const LAYOUTS: &[&str] = &{json.dumps(layouts)};
const LAYOUT_KERNEL: &str = {'include_str!("kernel-layout.cu")' if layouts else '""'};
const LAYOUT_ID: &str = "{layout_digests.get("kernel-layout.cu", "")}";
const SEGMENT_LAYOUT_KERNEL: &str = {'include_str!("kernel-segments-layout.cu")' if layouts and segments else '""'};
const SEGMENT_LAYOUT_ID: &str = "{layout_digests.get("kernel-segments-layout.cu", "")}";
const LAYOUT_CONSTANTS: &[f64] = &[{", ".join(repr(float(value)) for value in layout_values)}];
const TARGETS: &[usize] = &{direct};
const CONSTANTS: &[f64] = &[{", ".join(repr(float(value)) for value in constants)}];
const PLAN_ID: &str = {_string(ordered_digest)};
const MAPPING_ID: &str = {_string(mapping_digest)};
const KERNEL_ID: &str = {_string(kernel_digest)};
const SOURCE_ID: &str = {_string(source_sha)};
const FORMULA_STEPS: usize = {len(steps)};
const DEVICE_STEPS: usize = {len(steps) - len(host)};
const SEGMENT_PERIODS: usize = {(segment_summary or {}).get("group_periods_per_row", 0)};
const SEGMENT_SLOTS: usize = {(segment_summary or {}).get("skippable_slots_per_row", 0)};
const SEGMENT_WORKSPACE_BYTES: usize = {(segment_summary or {}).get("workspace_bytes", 0)};
const SEGMENT_KERNEL: &str = {'include_str!("kernel-segments.cu")' if segments is not None else '""'};
const SEGMENT_KERNEL_ID: &str = {_string((segment_summary or {}).get("kernel_sha256", ""))};
const SEGMENT_ID: &str = {_string((segment_summary or {}).get("sha256", ""))};
const SEGMENT_CONSTANTS: &[f64] = &[{", ".join(repr(float(value)) for value in segment_values)}];
"""
        rust += _profile(tables, constraints, layout_groups, retained, segments, host)
        rust += _route(plan, host, inputs, direct)
        if host_reuse:
            rust += "\n" + _route(plan, host, inputs, direct, constraints, reuse)
        rust += _optimization(reuse, periods if groups else None, host_reuse, variants)
        rust += _segmented_cpu(plan, segments, constraints, reuse, math_sites)

        output.mkdir()
        for name, content in {
            "selector.rs": rust,
            "kernel.cu": kernel,
            "constants.json": json.dumps(constants, allow_nan=False),
            **segment_files,
        }.items():
            (output / name).write_bytes(content.encode())
        (output / "binding.json").write_bytes(bound_bytes)
        for name in (
            "selector_cuda.rs",
            "selector_runtime.rs",
            "selector_pipeline.rs",
            "selector_platform.rs",
            "selector_layout.rs",
        ):
            (output / name).write_bytes(Path(__file__).with_name(name).read_bytes())
        metadata["files"] = {path.name: file_sha(path) for path in sorted(output.iterdir())}
        (output / "plan.json").write_bytes((json.dumps(metadata, ensure_ascii=False, indent=2) + "\n").encode())
        return metadata
