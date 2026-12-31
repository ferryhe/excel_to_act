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
    def __init__(self, reuse, cache_entries):
        if type(reuse) is not bool or type(cache_entries) is not int or cache_entries < 0:
            raise ValueError("expected a boolean reuse flag and a nonnegative cache entry limit")
        self.limit = cache_entries if reuse else 0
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

    def count(self, axis, count):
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
                row = calculate_batch(n, self)
                if not all(map(math.isfinite, row)):
                    raise ValueError("non-finite output")
                rows.append(row)
        except BaseException:
            self.entries.clear()
            raise
        self.finish()
        return rows

def batch(*, reuse=True, cache_entries=65536):
    return SelectorBatch(reuse, cache_entries)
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
}

impl SelectorBatch {
    pub fn new(limit: usize) -> Self {
        Self { entries: RefCell::default(), limit, counts: Cell::default(), hits: Cell::default(),
               index_reads: Cell::default(), interval_updates: Cell::default(), rounds: Cell::default() }
    }

    pub fn formula_reuses_by_axis(&self) -> [usize; 4] {
        self.hits.get()
    }

    pub fn run(&self, selectors: &[u64]) -> Result<Vec<[f64; __OUTPUTS__]>, &'static str> {
        self.counts.set([0; 4]);
        self.hits.set([0; 4]);
        self.index_reads.set(0);
        self.interval_updates.set(0);
        self.rounds.set(0);
        let chunk = std::panic::catch_unwind(std::panic::AssertUnwindSafe(|| {
            if selectors.is_empty() || selectors.iter().any(|input| !(__BOUNDS__).contains(input)) {
                return Err("invalid selector batch");
            }
            let mut rows = Vec::with_capacity(selectors.len());
            for &input in selectors {
                let row = calculate_batch(input, self);
                if row.iter().any(|value| !value.is_finite()) {
                    return Err("non-finite output");
                }
                rows.push(row);
            }
            Ok(rows)
        }));
        match chunk {
            Ok(Ok(rows)) => Ok(rows),
            Ok(Err(message)) => {
                self.entries.borrow_mut().clear();
                Err(message)
            }
            Err(error) => {
                self.entries.borrow_mut().clear();
                std::panic::resume_unwind(error)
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
    Some((|| {
        let selectors: Vec<u64> = io::stdin().lock().lines()
            .map(|line| line.map(|s| s.trim().parse().expect("integer selector")))
            .collect::<io::Result<_>>()?;
        let scope = SelectorBatch::new(limit);
        let rows = scope.run(&selectors).unwrap_or_else(|message| panic!("{message}"));
        let mut out = io::BufWriter::new(io::stdout().lock());
        for row in rows {
            writeln!(out, "{row:?}")?;
        }
        eprintln!("{{\\"formula_evaluations_fixed_p_s_ps\\":{:?},\\"formula_reuses_fixed_p_s_ps\\":{:?},\\
\\"index_reads\\":{},\\"interval_updates\\":{},\\"rounds\\":{},\\"cache_peak_entries\\":{}}}",
                  scope.counts.get(), scope.hits.get(), scope.index_reads.get(), scope.interval_updates.get(),
                  scope.rounds.get(), scope.entries.borrow().len());
        out.flush()
    })())
}
"""
