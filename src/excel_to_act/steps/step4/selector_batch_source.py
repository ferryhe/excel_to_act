"""Generate the same selector reuse groups for each native batch entry point."""

from excel_to_act.steps.step4.execution_plan import constraint_digest


def selector_reuse(plan, constraints, table_sources, coordinate_evidence_sha256):
    """Bind the effective calculation and physical-read rules to the verified selector plan."""
    tables, steps, _ = plan
    scope = constraints["scope"]
    positions = {row["address"]: row["operand"] for row in constraints["targets"]}
    projections, digits = {}, {}
    for axis, mask in (("P", 1), ("S", 2)):
        position = scope["identities"][axis]["position_output"]
        op, *args = positions[position]
        projections[axis] = {"output": position, "slot": args[0] if op == "slot" else None}
        if op == "slot":
            digits[args[0]] = mask

    indexes = {}
    for name, data in tables.items():
        source = table_sources.get(name)
        denied = scope["unproved_lookup_roles"].get(source) if source is not None else "No bound table source."
        indexes[name] = {
            "source": source, "shape": [len(data), len(data[0])],
            "mode": "per_request" if denied else "checked_immutable_cell",
            "coordinate_role": scope["lookup_roles"].get(source), "members": [],
            **({"reason": denied} if denied else {}),
        }

    def dependencies(node, member):
        op, *args = node
        if op == "input":
            return 3, None
        if op == "slot":
            return slots[args[0]]

        mask, reason = 0, None
        if op == "INDEX":
            index = indexes[args[0]]
            if not index["members"] or index["members"][-1] != member:
                index["members"].append(member)
            if index["mode"] == "per_request":
                reason = "unproved_lookup"
        for arg in args:
            if isinstance(arg, tuple):
                child_mask, child_reason = dependencies(arg, member)
                mask |= child_mask
                reason = reason or child_reason
        return mask, reason

    # The verified coordinate slots are exact projections within the accepted grid.
    # A denied INDEX or observable guarded error also rules out its downstream group.
    slots, groups = [], {}
    for i, (address, expr) in enumerate(steps):
        address = address.casefold()
        mask, reason = dependencies(expr, i)
        inlined = constraints["groups"][address].get("inline_formulas", ())
        if not reason and any("possible_error" in arm["ordered_barriers"] for arm in inlined):
            reason = "guarded_error"
        if reason is None:
            mask = digits.get(i, mask)
        slots.append((mask, reason))
        previous, blocked = groups.get(address, (0, None))
        groups[address] = previous | mask, blocked or reason

    by_axis = {axis: [] for axis in ("fixed", "P", "S")}
    per_request = {}
    for address, (mask, reason) in groups.items():
        if reason is None and mask == 3:
            reason = "varies_on_both_axes"
        if reason is None:
            by_axis[("fixed", "P", "S")[mask]].append(address)
        else:
            per_request.setdefault(reason, []).append(address)

    mapping = scope["coordinate_map"]
    grid = {"bounds": scope["bounds"], "sizes": mapping["sizes"], "projections": projections}
    if "explicit" in mapping:
        grid["mapping"] = "verified_explicit_coordinates"
    else:
        grid["quotient_remainder"] = mapping["quotient_remainder"]
    record = {
        "schema_version": "step5.selector_effective_reuse.v1",
        "coordinate_evidence_sha256": coordinate_evidence_sha256,
        "coordinate_constraints_sha256": constraint_digest(constraints),
        "binding": constraints["binding"],
        "grid": grid,
        "groups_by_axis": by_axis,
        "per_request_groups": per_request,
        "physical_indexes": indexes,
        "formula_identity": "verified axis coordinates and ordered bound dependencies",
        "index_identity": "bound immutable table and checked row and column in the active branch",
    }
    return {**record, "sha256": constraint_digest(record)}


PYTHON_BATCH = """
from decimal import getcontext

class SelectorBatch:
    def __init__(self, reuse, cache_entries__PERIOD_PY_PARAM__):
        if type(reuse) is not bool or type(cache_entries) is not int or cache_entries < 0:
            raise ValueError("expected a boolean reuse flag and a nonnegative cache entry limit")
__PERIOD_PY_INIT__        self.limit = cache_entries if reuse else 0
        self.entries = {}
        self.closed = False

    def __enter__(self):
        return self

    def __exit__(self, *_):
        self.entries.clear()
        self.closed = True

    def start(self):
        if self.closed:
            raise ValueError("selector batch is closed")
        context = getcontext()
        state = repr(context)
        if state != getattr(self, "decimal_state", None):
            self.entries.clear()
        self.counts = [0, 0, 0, 0]
        self.hits = [0, 0, 0, 0]
        self.index_reads = self.interval_updates = self.rounds = 0
__PERIOD_PY_RESET__
    def finish(self):
        self.decimal_state = repr(getcontext())
        axes = ("fixed", "P", "S", "PS")
        self.stats = {
            "formula_evaluations_by_axes": dict(zip(axes, self.counts)),
            "formula_reuses_by_axes": dict(zip(axes, self.hits)),
            "index_reads": self.index_reads, "interval_updates": self.interval_updates, "rounds": self.rounds,
            "cache_peak_entries": len(self.entries),
            "cache_peak_bytes": sys.getsizeof(self.entries) + 184 * len(self.entries),
        }

__PERIOD_PY_METHODS__    def count(self, axis, count):
        self.counts[axis] += count

    def group(self, slot, axis, coordinate, compute):
        if self.limit:
            key = (slot, coordinate)
            value = self.entries.get(key)
            if value is not None:
                self.hits[axis] += 1
                return value
            self.counts[axis] += 1
            value = compute()
            if len(self.entries) < self.limit and math.isfinite(value):
                self.entries[key] = value
            return value
        self.counts[axis] += 1
        value = compute()
        return value

    def indexed(self, table_id, table, row, column):
        if self.limit:
            key = (table_id, row, column)
            value = self.entries.get(key)
            if value is not None:
                return value
        self.index_reads += 1
        value = table[row][column]
        if len(self.entries) < self.limit:
            self.entries[key] = value
            self.interval_updates += 1
        return value

    def index_unproved(self, table, row, column):
        self.index_reads += 1
        return table[row][column]

    def rounded(self, value, places):
        self.rounds += 1
        return rounded(value, places)

    def run(self, selectors):
        self.start()
        try:
            selectors = list(selectors)
            if not selectors or any(type(n) is not int or not __LOWER__ <= n <= __UPPER__ for n in selectors):
                raise ValueError("invalid selector batch")
            rows = []
            for n in selectors:
__PERIOD_PY_STEP__
                if not all(map(math.isfinite, row)):
                    raise ValueError("non-finite output")
__PERIOD_PY_TRACE__                rows.append(row)
        except BaseException:
            self.entries.clear()
__PERIOD_PY_ERROR__            raise
        self.finish()
        return rows

def batch(*, reuse=True, cache_entries=65536__PERIOD_PY_BATCH_PARAM__):
    return SelectorBatch(reuse, cache_entries__PERIOD_PY_ARGUMENTS__)
"""


RUST_BATCH = """
use std::cell::{Cell, RefCell};
use std::collections::HashMap;

pub struct SelectorBatch {
    entries: RefCell<HashMap<(usize, u64, usize), f64>>,
    limit: usize,
    counts: Cell<[usize; 4]>,
    hits: Cell<[usize; 4]>,
    index_reads: Cell<usize>,
    interval_updates: Cell<usize>,
    rounds: Cell<usize>,
__PERIOD_RS_FIELDS__}

impl SelectorBatch {
    pub fn new(limit: usize) -> Self {
        Self { entries: RefCell::default(), limit, counts: Cell::default(), hits: Cell::default(),
               index_reads: Cell::default(), interval_updates: Cell::default(), rounds: Cell::default()__PERIOD_RS_INIT__ }
    }
__PERIOD_RS_METHODS__
    pub fn formula_reuses_by_axis(&self) -> [usize; 4] {
        self.hits.get()
    }

    pub fn run(&self, selectors: &[u64]) -> Result<Vec<[f64; __OUTPUTS__]>, &'static str> {
__PERIOD_RS_RUN__        self.counts.set([0; 4]);
        self.hits.set([0; 4]);
        self.index_reads.set(0);
        self.interval_updates.set(0);
        self.rounds.set(0);
__PERIOD_RS_RESET__        let chunk = std::panic::catch_unwind(std::panic::AssertUnwindSafe(|| {
            if selectors.is_empty() || selectors.iter().any(|input| !(__BOUNDS__).contains(input)) {
                return Err("invalid selector batch");
            }
            let mut rows = Vec::with_capacity(selectors.len());
            for &input in selectors {
__PERIOD_RS_STEP__
                if row.iter().any(|value| !value.is_finite()) {
                    return Err("non-finite output");
                }
__PERIOD_RS_TRACE__                rows.push(row);
            }
            Ok(rows)
        }));
        match chunk {
            Ok(Ok(rows)) => Ok(rows),
            Ok(Err(message)) => {
                self.entries.borrow_mut().clear();
__PERIOD_RS_ERROR__                Err(message)
            }
            Err(error) => {
                self.entries.borrow_mut().clear();
__PERIOD_RS_ERROR__                std::panic::resume_unwind(error)
            }
        }
    }

    fn count(&self, axis: usize, count: usize) {
        let mut counts = self.counts.get();
        counts[axis] += count;
        self.counts.set(counts);
    }

    fn group(&self, slot: usize, axis: usize, coordinate: u64, compute: impl FnOnce() -> f64) -> f64 {
        let key = (slot, coordinate, usize::MAX);
        if let Some(value) = self.entries.borrow().get(&key) {
            let mut hits = self.hits.get();
            hits[axis] += 1;
            self.hits.set(hits);
            return *value;
        }
        self.count(axis, 1);
        let value = compute();
        let mut entries = self.entries.borrow_mut();
        if entries.len() < self.limit && value.is_finite() {
            entries.insert(key, value);
        }
        value
    }

    fn indexed<const R: usize, const C: usize>(&self, table_id: usize, table: &[[f64; C]; R],
                                                row: usize, column: usize) -> f64 {
        let key = (table_id, row as u64, column);
        if let Some(value) = self.entries.borrow().get(&key) {
            return *value;
        }
        self.index_reads.set(self.index_reads.get() + 1);
        let value = table[row][column];
        let mut entries = self.entries.borrow_mut();
        if entries.len() < self.limit {
            entries.insert(key, value);
            self.interval_updates.set(self.interval_updates.get() + 1);
        }
        value
    }

    fn index_unproved<const R: usize, const C: usize>(&self, table: &[[f64; C]; R],
                                                      row: usize, column: usize) -> f64 {
        self.index_reads.set(self.index_reads.get() + 1);
        table[row][column]
    }

    fn rounded(&self, value: f64, places: i32) -> f64 {
        self.rounds.set(self.rounds.get() + 1);
        rounded(value, places)
    }
}

fn batch_main() -> Option<io::Result<()>> {
    let mut args = std::env::args().skip(1);
    if args.next().as_deref() != Some("--batch") {
        return None;
    }
    let limit = args.next().map_or(65536, |arg| arg.parse().expect("nonnegative cache entry limit"));
__PERIOD_RS_OPTIONS__    Some((|| {
        let selectors: Vec<u64> = io::stdin().lock().lines()
            .map(|line| line.map(|s| s.trim().parse().expect("integer selector")))
            .collect::<io::Result<_>>()?;
__PERIOD_RS_MAIN__
        let mut out = io::BufWriter::new(io::stdout().lock());
        for row in rows {
            writeln!(out, "{row:?}")?;
        }
__PERIOD_RS_SUMMARY__        eprintln!("{{\\"formula_evaluations_fixed_p_s_ps\\":{:?},\\"formula_reuses_fixed_p_s_ps\\":{:?},\\
\\"index_reads\\":{},\\"interval_updates\\":{},\\"rounds\\":{},\\"cache_peak_entries\\":{}__PERIOD_RS_SUMMARY_FIELD__}}",
                  scope.counts.get(), scope.hits.get(), scope.index_reads.get(), scope.interval_updates.get(),
                  scope.rounds.get(), scope.entries.borrow().len());
        out.flush()
    })())
}
"""


def selector_batch_source(*, rust, lower, upper, output_count, periods):
    """Fill the optional period ABI without changing the disabled batch template."""
    template = RUST_BATCH if rust else PYTHON_BATCH
    blanks = {
        "PY_PARAM": "", "PY_INIT": "", "PY_RESET": "", "PY_METHODS": "",
        "PY_STEP": "                row = calculate_batch(n, self)", "PY_BATCH_PARAM": "", "PY_ARGUMENTS": "",
        "PY_TRACE": "", "PY_ERROR": "",
        "RS_FIELDS": "", "RS_INIT": "", "RS_METHODS": "", "RS_RUN": "", "RS_RESET": "", "RS_TRACE": "", "RS_ERROR": "",
        "RS_STEP": "                let row = calculate_batch(input, self);", "RS_OPTIONS": "",
        "RS_MAIN": ('        let scope = SelectorBatch::new(limit);\n'
                    '        let rows = scope.run(&selectors).unwrap_or_else(|message| panic!("{message}"));'),
        "RS_SUMMARY": "", "RS_SUMMARY_FIELD": "",
    }
    if periods is not None:
        blanks.update(_RUST_PERIODS if rust else _PYTHON_PERIODS)
    for key, replacement in blanks.items():
        template = template.replace(f"__PERIOD_{key}__", replacement)
    total = sum(len(group["members"]) for group in (periods or {}).get("groups", ()))
    return (template.replace("__PERIOD_TOTAL__", str(total))
            .replace("__BOUNDS__", f"{lower}..={upper}").replace("__OUTPUTS__", str(output_count))
            .replace("__LOWER__", str(lower)).replace("__UPPER__", str(upper)))


_PYTHON_PERIODS = {
    "PY_PARAM": ", bounded, period_trace",
    "PY_INIT": """        if type(bounded) is not bool or period_trace is not None and not callable(period_trace):
            raise ValueError("expected a boolean bounded flag and an optional period trace callback")
        self.bounded = bounded
        self.period_trace = period_trace
""",
    "PY_RESET": """        self.processed = self.omitted = 0
        self.last_period_bounds = []
        self.outside_period_domain = False
""",
    "PY_METHODS": """        self.stats["period_work"] = {
            "processed_group_periods": self.processed, "omitted_group_periods": self.omitted,
            "last_request_bounds": self.last_period_bounds,
            "path_last_required_upper_bound": None,
            "retention_reasons": self.period_retention_reasons(self.outside_period_domain),
        }

    def period_retention_reasons(self, outside_domain):
        reasons = list(PERIOD_BOUNDS["retention_reasons"])
        if not self.bounded:
            reasons.append("disabled")
        if outside_domain:
            reasons.append("effective_input_outside_bound_domain")
        return reasons

    def period_limit(self, group, endpoint, start, end, strict):
        valid = math.isfinite(endpoint) and abs(endpoint) <= 2**30 and int(endpoint) == endpoint
        proved = max(start - 1, min(end, int(endpoint) - strict)) if valid else None
        limit = end if proved is None else proved
        if proved is None:
            self.outside_period_domain = True
        self.last_period_bounds.append((group, proved))
        self.processed += limit - start + 1
        self.omitted += end - limit
        return limit

""",
    "PY_STEP": """                if self.bounded:
                    self.last_period_bounds.clear()
                    row = calculate_bounded_batch(n, self)
                else:
                    row = calculate_batch(n, self)
                    self.processed += __PERIOD_TOTAL__""",
    "PY_TRACE": """                if self.period_trace is not None:
                    reasons = self.period_retention_reasons(any(bound is None for _, bound in self.last_period_bounds))
                    self.period_trace({"selector": n, "last_required_by_group": tuple(self.last_period_bounds),
                                       "path_last_required_upper_bound": None, "retention_reasons": reasons})
""",
    "PY_ERROR": """            self.stats = {}
""",
    "PY_BATCH_PARAM": ", bounded=False, period_trace=None",
    "PY_ARGUMENTS": ", bounded, period_trace",
}


_RUST_PERIODS = {
    "RS_FIELDS": """    bounded: bool,
    processed: Cell<usize>,
    omitted: Cell<usize>,
    outside_period_domain: Cell<bool>,
    last_period_bounds: RefCell<Vec<(usize, Option<i32>)>>,
""",
    "RS_INIT": """,
               bounded: false, processed: Cell::default(), omitted: Cell::default(),
               outside_period_domain: Cell::default(), last_period_bounds: RefCell::default()""",
    "RS_METHODS": """
    pub fn with_period_bounds(limit: usize, bounded: bool) -> Self {
        Self { bounded, ..Self::new(limit) }
    }

    pub fn period_work(&self) -> (usize, usize, Vec<(usize, Option<i32>)>) {
        (self.processed.get(), self.omitted.get(), self.last_period_bounds.borrow().clone())
    }

    #[allow(dead_code)]
    fn period_limit(&self, group: usize, endpoint: f64, start: i32, end: i32, strict: bool) -> i32 {
        let valid = endpoint.is_finite() && endpoint.abs() <= 1_073_741_824.0 && endpoint.fract() == 0.0;
        let proved = valid.then(|| (endpoint as i32 - i32::from(strict)).clamp(start - 1, end));
        let limit = proved.unwrap_or(end);
        if proved.is_none() {
            self.outside_period_domain.set(true);
        }
        self.last_period_bounds.borrow_mut().push((group, proved));
        self.processed.set(self.processed.get() + (limit - start + 1) as usize);
        self.omitted.set(self.omitted.get() + (end - limit) as usize);
        limit
    }
""",
    "RS_RUN": """        self.run_with_period_trace(selectors, |_, _| {})
    }

    pub fn run_with_period_trace(&self, selectors: &[u64],
                                 mut trace: impl FnMut(u64, &[(usize, Option<i32>)]))
                                 -> Result<Vec<[f64; __OUTPUTS__]>, &'static str> {
""",
    "RS_RESET": """        self.processed.set(0);
        self.omitted.set(0);
        self.outside_period_domain.set(false);
        self.last_period_bounds.borrow_mut().clear();
""",
    "RS_STEP": """                let row = if self.bounded {
                    self.last_period_bounds.borrow_mut().clear();
                    calculate_bounded_batch(input, self)
                } else {
                    self.processed.set(self.processed.get() + __PERIOD_TOTAL__);
                    calculate_batch(input, self)
                };""",
    "RS_TRACE": """                trace(input, &self.last_period_bounds.borrow());
""",
    "RS_ERROR": """                self.processed.set(0);
                self.omitted.set(0);
                self.outside_period_domain.set(false);
                self.last_period_bounds.borrow_mut().clear();
""",
    "RS_OPTIONS": """    let options: Vec<_> = args.collect();
    let bounded = options.iter().any(|arg| arg == "--bounded");
    let trace = options.iter().any(|arg| arg == "--period-trace");
""",
    "RS_MAIN": """        let scope = SelectorBatch::with_period_bounds(limit, bounded);
        let rows = if trace {
            scope.run_with_period_trace(&selectors, |selector, limits| {
                let reasons = period_retention_reasons(bounded, limits.iter().any(|(_, bound)| bound.is_none()));
                eprintln!("{{\\"selector\\":{selector},\\"last_required_by_group\\":[{}],\\"path_last_required_upper_bound\\":null,\\"retention_reasons\\":{reasons:?}}}",
                          period_limit_json(limits));
            })
        } else {
            scope.run(&selectors)
        }.unwrap_or_else(|message| panic!("{message}"));""",
    "RS_SUMMARY": """        let (processed, omitted, limits) = scope.period_work();
        let reasons = period_retention_reasons(bounded, scope.outside_period_domain.get());
        let period_summary = format!(",\\"period_work\\":{{\\"processed_group_periods\\":{processed},\\"omitted_group_periods\\":{omitted},\\"last_request_bounds\\":[{}],\\"path_last_required_upper_bound\\":null,\\"enabled\\":{bounded},\\"retention_reasons\\":{reasons:?}}}", period_limit_json(&limits));
""",
    "RS_SUMMARY_FIELD": "{period_summary}",
}


RUST_PERIOD_TRACE = """
fn period_retention_reasons(bounded: bool, outside_domain: bool) -> Vec<&'static str> {
    let mut reasons = PERIOD_REASONS.to_vec();
    if !bounded {
        reasons.push("disabled");
    }
    if outside_domain {
        reasons.push("effective_input_outside_bound_domain");
    }
    reasons
}

fn period_limit_json(limits: &[(usize, Option<i32>)]) -> String {
    limits.iter().map(|(id, last)| {
        let last = last.map_or_else(|| "null".to_string(), |period| period.to_string());
        format!("[{id},{last}]")
    }).collect::<Vec<_>>().join(",")
}
"""
