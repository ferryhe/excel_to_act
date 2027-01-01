"""Generate the same selector reuse groups for each native batch entry point."""

from pathlib import Path
import sys

from excel_to_act.steps.step4.resource_budget import rust_memory_source


def selector_reuse(plan, constraints, table_sources, coordinate_evidence_sha256, constraints_sha256, digest):
    """Bind the effective calculation and physical-read rules to the verified selector plan."""
    tables, steps, _ = plan
    scope = constraints["scope"]
    positions = {row["address"]: row["operand"] for row in constraints["targets"]}
    projections, digits = {}, {}
    proof = scope.get("coordinate_proof")
    for i, axis in (proof or {}).get("position_slots", {}).items():
        digits[int(i)] = 1 if axis == "P" else 2
    for axis, mask in (("P", 1), ("S", 2)):
        position = scope["identities"][axis]["position_output"]
        op, *args = positions.get(position, ("slot", next(
            (i for i, (address, _) in enumerate(steps) if address.casefold() == position), None)))
        projections[axis] = {"output": position, "slot": args[0] if op == "slot" else None}
        if op == "slot":
            digits[args[0]] = mask

    indexes = {}
    for name, data in tables.items():
        source = table_sources.get(name)
        denied = scope["unproved_lookup_roles"].get(source) if source is not None else "No bound table source."
        if (proof is not None and source not in scope["lookup_roles"]
                and source not in proof["bounded_non_axis_reads"]):
            denied = denied or "INDEX source or active subscript could not be bounded"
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
        "coordinate_constraints_sha256": constraints_sha256,
        "binding": constraints["binding"],
        "grid": grid,
        "groups_by_axis": by_axis,
        "per_request_groups": per_request,
        "physical_indexes": indexes,
        "formula_identity": "verified axis coordinates and ordered bound dependencies",
        "index_identity": "bound immutable table and checked row and column in the active branch",
    }
    return {**record, "sha256": digest(record)}


PYTHON_BATCH = """
from decimal import getcontext
from struct import calcsize
from tempfile import TemporaryFile

_POINTER_BYTES = calcsize("P")
_ROW_BYTES, _WORK_BYTES = selector_buffers(__STEPS__, __OUTPUTS__)
# Account for the keys, boxed coordinates, values, and old and new hash arrays during a resize.
_CACHE_BYTES = sys.getsizeof((0, 0, 0)) + 3 * sys.getsizeof(2**53) + sys.getsizeof(0.0) + 16 * _POINTER_BYTES


class SelectorBatch:
    def __init__(self, reuse, cache_entries, memory_bytes, pending_bytes__PERIOD_PY_PARAM__):
        if type(reuse) is not bool or (cache_entries is not None
                and (type(cache_entries) is not int or cache_entries < 0)):
            raise ValueError("expected a boolean reuse flag and a nonnegative cache entry limit")
__PERIOD_PY_INIT__        requested = cache_entries if reuse else 0
        self.budget = require_memory(memory_budget(
            memory_snapshot(), memory_bytes=memory_bytes, pending_bytes=pending_bytes,
            minimum_bytes=_WORK_BYTES + (requested or 0) * _CACHE_BYTES), "selector batch")
        available = self.budget["additional_bytes"] - _WORK_BYTES
        self.limit = min(__CACHE_KEYS__, available // _CACHE_BYTES) if requested is None else requested
        self.memory_bytes = memory_bytes
        self.pending_bytes = pending_bytes
        self.requested_capacity = requested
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
        self._check_cache_context()
        self.counts = [0, 0, 0, 0]
        self.hits = [0, 0, 0, 0]
        self.index_reads = self.interval_updates = self.rounds = 0
__PERIOD_PY_RESET__
    def _check_cache_context(self):
        if repr(getcontext()) != getattr(self, "decimal_state", None):
            self.entries.clear()

    def finish(self):
        self.decimal_state = repr(getcontext())
        axes = ("fixed", "P", "S", "PS")
        self.stats = {
            "formula_evaluations_by_axes": dict(zip(axes, self.counts)),
            "formula_reuses_by_axes": dict(zip(axes, self.hits)),
            "index_reads": self.index_reads, "interval_updates": self.interval_updates, "rounds": self.rounds,
            "cache_peak_entries": len(self.entries),
            "cache_peak_bytes": sys.getsizeof(self.entries) + (
                _CACHE_BYTES - 16 * _POINTER_BYTES) * len(self.entries),
            "cache_capacity": self.limit,
            "cache_allocation_upper_bytes": _CACHE_BYTES * len(self.entries),
            "working_set_bytes": _WORK_BYTES,
            "resource_budget": self.budget,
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

    def reserve_result(self, count, pending_bytes=0):
        self._check_cache_context()
        live = len(self.entries)
        allocator_slack = selector_allocator_slack()
        minimum = _WORK_BYTES + count * (_ROW_BYTES + 2 * _POINTER_BYTES) + pending_bytes + allocator_slack
        growth = max(0, (self.requested_capacity or 0) - live)
        # The current process charge already includes existing entries. A resize may also need
        # replacement buckets, so keep room for an additional copy of the current table.
        replacement = sys.getsizeof(self.entries) if live else 0
        if growth:
            minimum += growth * _CACHE_BYTES + replacement
        self.budget = require_memory(memory_budget(
            memory_snapshot(), memory_bytes=self.memory_bytes, pending_bytes=self.pending_bytes,
            minimum_bytes=minimum), "requested materialized result")
        self.budget["allocator_slack_bytes"] = allocator_slack
        if self.requested_capacity is None:
            available = max(0, self.budget["additional_bytes"] - minimum - replacement)
            self.limit = min(__CACHE_KEYS__, live + available // _CACHE_BYTES)

    def ordered_rows(self, selectors):
        self.start()
        try:
            seen = False
            for n in selectors:
                if type(n) is not int or not __LOWER__ <= n <= __UPPER__:
                    raise ValueError("invalid selector batch")
                seen = True
__PERIOD_PY_STEP__
                if not all(map(math.isfinite, row)):
                    raise ValueError("non-finite output")
__PERIOD_PY_TRACE__                yield row
            if not seen:
                raise ValueError("invalid selector batch")
        except BaseException:
            self.entries.clear()
__PERIOD_PY_ERROR__            raise
        self.finish()

    def run(self, selectors):
        # The list-returning API holds its result. The CLI uses ordered_rows and stages to disk.
        if self.closed:
            raise ValueError("selector batch is closed")
        limit = self.limit
        try:
            with TemporaryFile(buffering=SELECTOR_BUFFER_BYTES) as requests:
                count, checked = stage_selector_requests(selectors, requests, __LOWER__, __UPPER__)
                self.reserve_result(count)
                return list(self.ordered_rows(checked))
        except BaseException:
            self.entries.clear()
__PERIOD_PY_ERROR__            raise
        finally:
            self.limit = limit


def batch(*, reuse=True, cache_entries=None, memory_bytes=None, _pending_bytes=0__PERIOD_PY_BATCH_PARAM__):
    return SelectorBatch(reuse, cache_entries, memory_bytes, _pending_bytes__PERIOD_PY_ARGUMENTS__)
"""


RUST_BATCH = """
use std::cell::{Cell, RefCell};
use std::collections::HashMap;

const BATCH_WORK_BYTES: usize = __RUST_WORK_BYTES__;
const CACHE_ENTRY_BYTES: usize = 8 * (std::mem::size_of::<((usize, u64, usize), f64)>() + 1);

pub struct SelectorBatch {
    entries: RefCell<HashMap<(usize, u64, usize), f64>>,
    limit: usize,
    active_limit: Cell<usize>,
    requested: Option<usize>,
    memory: Option<u64>,
    pending: u64,
    budget: resource_budget::Budget,
    counts: Cell<[usize; 4]>,
    hits: Cell<[usize; 4]>,
    index_reads: Cell<usize>,
    interval_updates: Cell<usize>,
    rounds: Cell<usize>,
__PERIOD_RS_FIELDS__}

impl SelectorBatch {
    pub fn new(limit: usize) -> Self {
        Self::with_memory(Some(limit), None, 0).unwrap_or_else(|error| panic!("{error}"))
    }

    fn with_memory(requested: Option<usize>, memory: Option<u64>, pending: u64) -> Result<Self, String> {
        Self::with_snapshot(&resource_budget::snapshot(), requested, memory, pending)
    }

    fn with_snapshot(snapshot: &resource_budget::Snapshot, requested: Option<usize>,
                     memory: Option<u64>, pending: u64) -> Result<Self, String> {
        let needed = __RUST_WORK_BYTES__u64.saturating_add(
            requested.unwrap_or(0).saturating_mul(CACHE_ENTRY_BYTES) as u64);
        let budget = resource_budget::decide(snapshot, memory, pending, needed, 0);
        if budget.reason != "admitted" {
            return Err(format!("selector memory budget rejected selector batch: {}", budget.json));
        }
        let available = budget.additional_bytes - __RUST_WORK_BYTES__;
        let limit = requested.unwrap_or_else(|| __CACHE_KEYS__.min((available / CACHE_ENTRY_BYTES as u64) as usize));
        Ok(Self { entries: RefCell::default(), limit, active_limit: Cell::new(limit), requested, memory, pending,
                  budget, counts: Cell::default(), hits: Cell::default(),
                  index_reads: Cell::default(), interval_updates: Cell::default(), rounds: Cell::default()__PERIOD_RS_INIT__ })
    }

    fn cache_upper_bytes(&self) -> usize {
        // Hash-table occupancy, control bytes, and coexisting arrays during reserve.
        self.entries.borrow().len().saturating_mul(CACHE_ENTRY_BYTES)
    }

    fn start(&self) {
        self.counts.set([0; 4]);
        self.hits.set([0; 4]);
        self.index_reads.set(0);
        self.interval_updates.set(0);
        self.rounds.set(0);
__PERIOD_RS_RESET__    }

    fn calculate_one(&self, input: u64) -> Result<[f64; __OUTPUTS__], &'static str> {
        if !(__BOUNDS__).contains(&input) {
            return Err("invalid selector batch");
        }
__PERIOD_RS_STEP__
        if row.iter().any(|value| !value.is_finite()) {
            return Err("non-finite output");
        }
        Ok(row)
    }
__PERIOD_RS_METHODS__
    pub fn formula_reuses_by_axis(&self) -> [usize; 4] {
        self.hits.get()
    }

    pub fn run(&self, selectors: &[u64]) -> Result<Vec<[f64; __OUTPUTS__]>, &'static str> {
__PERIOD_RS_RUN__        self.start();
        let chunk = std::panic::catch_unwind(std::panic::AssertUnwindSafe(|| {
            if selectors.is_empty() || selectors.iter().any(|input| !(__BOUNDS__).contains(input)) {
                return Err("invalid selector batch");
            }
            let result_bytes = selectors.len().saturating_mul(std::mem::size_of::<[f64; __OUTPUTS__]>());
            let capacity = self.entries.borrow().capacity();
            // Existing buckets are already in the snapshot. Growing may need a full replacement table.
            let growth = self.requested.filter(|limit| *limit > capacity).unwrap_or(0);
            let snapshot = resource_budget::snapshot();
            let minimum = (BATCH_WORK_BYTES.saturating_add(result_bytes)
                .saturating_add(growth.saturating_mul(CACHE_ENTRY_BYTES)) as u64)
                .saturating_add(snapshot.granularity.unwrap_or(0));
            let decision = resource_budget::decide(&snapshot, self.memory, self.pending, minimum, 0);
            if decision.reason != "admitted" {
                return Err("selector memory budget cannot hold the requested materialized result");
            }
            if self.requested.is_none() {
                let room = (decision.additional_bytes - minimum) / CACHE_ENTRY_BYTES as u64;
                self.active_limit.set(__CACHE_KEYS__.min(capacity.max(room as usize)));
            }
            let mut rows = Vec::new();
            rows.try_reserve_exact(selectors.len()).map_err(|_| "selector result allocation failed")?;
            for &input in selectors {
                let row = self.calculate_one(input)?;
__PERIOD_RS_TRACE__                rows.push(row);
            }
            Ok(rows)
        }));
        self.active_limit.set(self.limit);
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
        if entries.len() < self.active_limit.get() && value.is_finite() {
            entries.try_reserve(1).expect("selector cache allocation failed");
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
        if entries.len() < self.active_limit.get() {
            entries.try_reserve(1).expect("selector cache allocation failed");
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
    Some((|| {
        let invalid = |message| io::Error::new(io::ErrorKind::InvalidInput, message);
        let mut options = args.peekable();
        let limit = if options.peek().is_some_and(|arg| !arg.starts_with("--")) {
            Some(options.next().unwrap().parse().map_err(|_| invalid("invalid cache entry capacity"))?)
        } else { None };
        let (mut memory, mut bounded, mut trace) = (None, false, false);
        while let Some(arg) = options.next() {
            match arg.as_str() {
                "--memory-bytes" => memory = Some(options.next().and_then(|bytes| bytes.parse().ok())
                    .ok_or_else(|| invalid("invalid memory byte budget"))?),
                "--bounded" if __HAS_PERIODS__ => bounded = true,
                "--period-trace" if __HAS_PERIODS__ => trace = true,
                _ => return Err(invalid("unknown selector batch option")),
            }
        }
        let mut scope = SelectorBatch::with_memory(limit, memory, 0)
            .map_err(|message| io::Error::new(io::ErrorKind::OutOfMemory, message))?;
        let address_space_limit = memory.map(resource_budget::enforce_address_space).transpose()?
            .map_or("null".to_owned(), |bytes| bytes.to_string());
__PERIOD_RS_CONFIGURE__        scope.start();
        let (file, _request_cleanup) = batch_staging()?;
        let mut requests = io::BufWriter::new(file);
        let mut source = io::stdin().lock();
        let mut count_requests = 0_u64;
        let mut line = String::new();
        use std::io::{Read, Seek};
        loop {
            line.clear();
            let count = (&mut source).take(129).read_line(&mut line)?;
            if count == 0 { break; }
            if count == 129 { return Err(invalid("selector input line is too long")); }
            let input: u64 = line.trim().parse().map_err(|_| invalid("invalid selector batch"))?;
            if !(__BOUNDS__).contains(&input) { return Err(invalid("invalid selector batch")); }
            requests.write_all(&input.to_le_bytes())?;
            count_requests = count_requests.checked_add(1).ok_or_else(|| invalid("selector request count overflow"))?;
        }
        if count_requests == 0 { return Err(invalid("invalid selector batch")); }
        let mut requests = requests.into_inner().map_err(|error| error.into_error())?;
        requests.rewind()?;
        let mut requests = io::BufReader::new(requests);
        let (file, _output_cleanup) = batch_staging()?;
        let mut staging = io::BufWriter::new(file);
        for _ in 0..count_requests {
            let mut bytes = [0; 8];
            requests.read_exact(&mut bytes)?;
            let input = u64::from_le_bytes(bytes);
            let row = scope.calculate_one(input).map_err(invalid)?;
__PERIOD_RS_CLI_TRACE__            writeln!(staging, "{row:?}")?;
        }
        let mut staging = staging.into_inner().map_err(|error| error.into_error())?;
        staging.rewind()?;
        let mut out = io::BufWriter::new(io::stdout().lock());
        io::copy(&mut staging, &mut out)?;
__PERIOD_RS_SUMMARY__        eprintln!("{{\\"formula_evaluations_fixed_p_s_ps\\":{:?},\\"formula_reuses_fixed_p_s_ps\\":{:?},\\
\\"index_reads\\":{},\\"interval_updates\\":{},\\"rounds\\":{},\\"cache_peak_entries\\":{},\\"cache_capacity\\":{},\\"cache_allocation_upper_bytes\\":{},\\"address_space_limit_bytes\\":{},\\"resource_budget\\":{}__PERIOD_RS_SUMMARY_FIELD__}}",
                  scope.counts.get(), scope.hits.get(), scope.index_reads.get(), scope.interval_updates.get(),
                  scope.rounds.get(), scope.entries.borrow().len(), scope.limit, scope.cache_upper_bytes(),
                  address_space_limit, scope.budget.json);
        out.flush()
    })())
}

struct BatchStaging(std::path::PathBuf);
impl Drop for BatchStaging {
    fn drop(&mut self) { let _ = std::fs::remove_file(&self.0); }
}

fn batch_staging() -> io::Result<(std::fs::File, BatchStaging)> {
    let stamp = std::time::SystemTime::now().duration_since(std::time::UNIX_EPOCH).unwrap().as_nanos();
    let path = std::env::temp_dir().join(format!("selector-{}-{stamp}.tmp", std::process::id()));
    let mut options = std::fs::OpenOptions::new();
    options.create_new(true).read(true).write(true);
    #[cfg(unix)]
    {
        use std::os::unix::fs::OpenOptionsExt;
        options.mode(0o600);
    }
    let file = options.open(&path)?;
    #[cfg(unix)]
    std::fs::remove_file(&path)?;
    Ok((file, BatchStaging(path)))
}
"""


def selector_batch_source(*, rust, lower, upper, output_count, step_count, cache_keys, periods):
    """Fill the optional period ABI without changing the disabled batch template."""
    template = RUST_BATCH if rust else PYTHON_BATCH
    blanks = {
        "PY_PARAM": "", "PY_INIT": "", "PY_RESET": "", "PY_METHODS": "",
        "PY_STEP": "                row = calculate_batch(n, self)", "PY_BATCH_PARAM": "", "PY_ARGUMENTS": "",
        "PY_TRACE": "", "PY_ERROR": "",
        "RS_FIELDS": "", "RS_INIT": "", "RS_METHODS": "", "RS_RUN": "", "RS_RESET": "", "RS_TRACE": "", "RS_ERROR": "",
        "RS_STEP": "        let row = calculate_batch(input, self);",
        "RS_CONFIGURE": "", "RS_CLI_TRACE": "",
        "RS_SUMMARY": "", "RS_SUMMARY_FIELD": "",
    }
    if periods is not None:
        blanks.update(_RUST_PERIODS if rust else _PYTHON_PERIODS)
    for key, replacement in blanks.items():
        template = template.replace(f"__PERIOD_{key}__", replacement)
    total = sum(len(group["members"]) for group in (periods or {}).get("groups", ()))
    budget = ("mod resource_budget {\n" + rust_memory_source() + "\n}\n" if rust else
              Path(__file__).with_name("resource_budget.py").read_text(encoding="utf-8"))
    return budget + (template.replace("__PERIOD_TOTAL__", str(total))
            .replace("__STEPS__", str(step_count)).replace("__CACHE_KEYS__", str(min(cache_keys, sys.maxsize)))
            .replace("__HAS_PERIODS__", str(periods is not None).lower())
            .replace("__RUST_WORK_BYTES__", str(8 * (step_count + output_count) + 64 * 1024))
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
    "RS_STEP": """        let row = if self.bounded {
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
    "RS_CONFIGURE": "        scope.bounded = bounded;\n",
    "RS_CLI_TRACE": """            if trace {
                let limits = scope.last_period_bounds.borrow();
                let reasons = period_retention_reasons(bounded, limits.iter().any(|(_, bound)| bound.is_none()));
                eprintln!("{{\\"selector\\":{input},\\"last_required_by_group\\":[{}],\\"path_last_required_upper_bound\\":null,\\"retention_reasons\\":{reasons:?}}}",
                          period_limit_json(&limits));
            }
""",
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
