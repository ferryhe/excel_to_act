"""Export the experimental CPU and CUDA selector from one verified binding."""

from hashlib import sha256
import json
from pathlib import Path

from excel_to_act.steps.step3.calculation import OPERATOR_SEMANTICS_VERSION
from excel_to_act.steps.step4.period_bounds import selector_period_bounds
from excel_to_act.steps.step4.rust_project import _string
from excel_to_act.steps.step4.resource_budget import rust_memory_source
from excel_to_act.steps.step4.selector_evidence import _address, _resolve_slot
from excel_to_act.steps.step4.selector_hybrid import _digest, _kernel, _partition
from excel_to_act.steps.step4.selector_model import (
    _batch_steps, _coordinate_source, _expression, _selector_binding, _source,
)
from tools.research.issue153.protocol import file_sha


def _route(plan, host, inputs, direct, constraints=None, reuse=None):
    tables, steps, outputs = plan
    name, argument = ("route", "") if reuse is None else ("route_reuse", ", scope: &SelectorBatch")
    lines = [
        f"fn {name}(input: u64{argument}) -> (Row, [f64; INPUT_WIDTH]) {{",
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
    lines.extend((f"    ([{', '.join(row)}], [{', '.join(packed)}])", "}"))
    return "\n".join(lines)


def _reuse_members(steps, reuse):
    if reuse is None:
        return set()
    addresses = {address for group in reuse["groups_by_axis"].values() for address in group}
    return ({i for i, (address, _) in enumerate(steps) if address.casefold() in addresses}
            | {i for rule in reuse["physical_indexes"].values()
               if rule["mode"] == "checked_immutable_cell" for i in rule["members"]})


def _optimization(reuse, periods, host_reuse, variants):
    scopes = "scope: Option<SelectorBatch>," if reuse is not None else ""
    init = ""
    cpu = ""
    route = ""
    counters = ""
    if reuse is not None:
        init = """scope: if variant == "full" { None } else {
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
            route = "if let Some(scope) = &self.scope { return route_reuse(input, scope); }"
        period_counts = ""
        if periods is not None:
            period_counts = """
            let (processed, omitted, _) = scope.period_work();
            stats.add("processed_group_periods", processed);
            stats.add("omitted_group_periods", omitted);"""
        counters = f"""
        if let Some(scope) = &self.scope {{
            stats.formula_reuses = scope.formula_reuses_by_axis();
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
        if variant == "full" {{ return 0; }}
        let required = if variant == "bounded" {{ 0 }} else {{ entries.unwrap_or(0) }};
        required.saturating_mul({cache_entry_bytes}).saturating_add({batch_work_bytes})
    }}

    fn cpu(&self, input: u64) -> Row {{
        {cpu}
        calculate_cpu(input)
    }}

    fn route(&self, input: u64) -> (Row, [f64; INPUT_WIDTH]) {{
        {route}
        route(input)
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


def generate(source, output, selector, targets, lower, upper, *, evidence=None,
             memory_bytes=None, budget_trace=None):
    """Write source and traceable operands. Optional CUDA is loaded by the binary at runtime."""
    if not targets or len(set(map(_address, targets))) != len(targets):
        raise ValueError("expected distinct targets")
    source, output = Path(source), Path(output)
    source_sha = file_sha(source)
    facts = {}
    plan, constraints, reuse = _selector_binding(source, selector, targets, lower, upper, evidence, facts=facts,
                                                  memory_bytes=memory_bytes, budget_trace=budget_trace)
    if file_sha(source) != source_sha:
        raise ValueError("selector source changed during generation")
    from excel_to_act.steps.step4.selector_evidence import _admit_serialization, _proof_limit

    _admit_serialization(plan, constraints, reuse, memory_bytes, budget_trace)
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
        variants["auto"] = variants["cpu"]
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
        metadata = {
            "schema_version": "step5.selector_native_research.v1",
            "qualification": "research_only",
            "source_sha256": source_sha,
            "ordered_sha256": ordered_digest,
            "mapping_sha256": mapping_digest,
            "kernel_sha256": kernel_digest,
            "tables_sha256": _digest(tables),
            "operator_semantics_version": OPERATOR_SEMANTICS_VERSION,
            "selector": selector, "targets": targets, "bounds": [lower, upper],
            "dependencies": links, "host_steps": len(host), "device_steps": len(steps) - len(host),
            "device_targets": direct, "input_width": len(inputs) + 1, "cached": len(constants),
            "templates": templates, "tile": tile, "workspace_bytes": 8 * tile * max(len(steps), 1),
            "variants": variants, "effective_reuse": reuse, "period_bounds": periods,
            "execution_constraints": constraints,
            "exclusions": {
                "device_layouts_159": "awaiting verified layouts",
                "bounded_cuda": "no verified device group cutoff implementation",
                "automatic_device": "no qualified selection policy for this research entry",
                "errors": "only finite result rows; an active Excel error fails the whole attempt",
                **({"reuse": "no proved eligible reuse members"} if not reuse_members else {}),
                **({"bounded": "no proved numeric-zero group suffix"} if not groups else {}),
            },
            "cuda": {"platform": "linux", "fp": "binary64", "flags": ["--fmad=false"],
                     "tile_order": "original", "device_ordinal": 0, "threads_per_block": 128},
        }
        rust = _source(plan, selector, targets, lower, upper, rust=True, constraints=constraints,
                       reuse=reuse, periods=periods if groups else None, native=True)
        if reuse is None:
            rust += "mod resource_budget {\n" + rust_memory_source() + "\n}\n"
        rust += f"""
type Row = [f64; {len(targets)}];
const LOWER: u64 = {lower};
const UPPER: u64 = {upper};
const INPUT_WIDTH: usize = {len(inputs) + 1};
const TILE: usize = {tile};
const WORKSPACE_BYTES: usize = {metadata["workspace_bytes"]};
const PERIOD_GROUP_MEMBERS: Option<usize> = {period_count};
const TARGETS: &[usize] = &{direct};
const CONSTANTS: &[f64] = &[{", ".join(repr(float(value)) for value in constants)}];
const PLAN_ID: &str = {_string(ordered_digest)};
const MAPPING_ID: &str = {_string(mapping_digest)};
const KERNEL_ID: &str = {_string(kernel_digest)};
const SOURCE_ID: &str = {_string(source_sha)};
"""
        rust += _route(plan, host, inputs, direct)
        if host_reuse:
            rust += "\n" + _route(plan, host, inputs, direct, constraints, reuse)
        rust += _optimization(reuse, periods if groups else None, host_reuse, variants)

        output.mkdir()
        for name, content in {"selector.rs": rust, "kernel.cu": kernel,
                              "constants.json": json.dumps(constants, allow_nan=False)}.items():
            (output / name).write_bytes(content.encode())
        (output / "binding.json").write_bytes(bound_bytes)
        for name in ("selector_cuda.rs", "selector_runtime.rs"):
            (output / name).write_bytes(Path(__file__).with_name(name).read_bytes())
        metadata["files"] = {path.name: file_sha(path) for path in sorted(output.iterdir())}
        (output / "plan.json").write_bytes((json.dumps(metadata, ensure_ascii=False, indent=2) + "\n").encode())
        return metadata
