//! Bounded windows of independent requests. Commit only in the original sequence.
use super::*;
use std::sync::mpsc;
use std::thread;

#[derive(Clone, Copy, PartialEq)]
struct Window {
    rows: usize,
    flights: usize,
    workers: usize,
    cache: usize,
}

impl Window {
    fn json(&self) -> String {
        format!(r#"{{"block_rows":{},"in_flight":{},"workers":{},"cache_growth_bytes":{}}}"#,
                self.rows, self.flights, self.workers, self.cache)
    }
}

pub(super) struct Schedule {
    window: Window,
    row_bytes: usize,
    fixed: usize,
    previous: resource_budget::Snapshot,
}

impl Schedule {
    pub(super) fn window_json(&self) -> String { self.window.json() }

    pub(super) fn config(&self, capacity: usize) -> String {
        format!("{}:{}:{}:{capacity}", self.window.rows, self.window.flights, self.window.workers)
    }

    pub(super) fn selected_window(&self, selection: &SelectionLimits) -> bool {
        let window = self.window;
        selection.window == [window.rows, window.flights, window.workers]
            && selection.cache.contains(&(window.cache as u64))
    }

    fn recheck(&mut self, options: &Options, stats: &mut Stats, origin: Instant,
               encoded: Option<&mut Vec<u8>>) -> Outcome<()> {
        self.observe(platform::snapshot(stats, options)?, options, stats, origin, encoded)
    }

    fn observe(&mut self, mut snapshot: resource_budget::Snapshot, options: &Options,
               stats: &mut Stats, origin: Instant, encoded: Option<&mut Vec<u8>>) -> Outcome<()> {
        let before = self.window;
        let w = &mut self.window;
        let reserved = stats.explicit_cache_growth.iter().take(w.workers).sum::<usize>();
        let fixed = self.fixed.saturating_add(reserved);
        let minimum = fixed.saturating_add(self.row_bytes) as u64;
        let decide = |sample: &resource_budget::Snapshot| resource_budget::decide(sample, options.memory, 0, minimum, 0);
        let mut decision = decide(&snapshot);
        if let Some(buffer) = encoded {
            // The prior serial buffer is already resident. If a full window would
            // contract, release it and measure again before changing the schedule.
            let cache = if options.cache_entries.is_none() { w.cache } else { 0 };
            let window = fixed.saturating_add(cache).saturating_add(w.rows * w.flights * self.row_bytes);
            if decision.reason != "measurement_unavailable" && decision.additional_bytes < window as u64 {
                *buffer = Vec::new();
                snapshot = platform::snapshot(stats, options)?;
                decision = decide(&snapshot);
            }
        }
        // One scheduling decision per window, even if releasing storage required a fresh sample.
        stats.add("resource_checks", 1);
        stats.failure_phase = "resource_recheck";
        if decision.reason != "admitted" {
            stats.observation_missing = decision.reason == "measurement_unavailable";
            return Err(format!("live selector memory budget rejected: {}", decision.json).into());
        }
        let room = decision.additional_bytes as usize - fixed;
        w.flights = w.flights.min((room / self.row_bytes / w.rows).max(1));
        w.rows = w.rows.min(room / self.row_bytes / w.flights);
        // Parked threads retain their stacks. Reducing the window limits work, not thread count.
        if options.mode != "require-device" { w.workers = w.workers.min(w.flights); }
        let spare = room - w.rows * w.flights * self.row_bytes;
        if options.cache_entries.is_none() && spare < w.cache {
            // Quantize contractions so small repeated drops cannot grow the receipt per row.
            w.cache = spare.checked_ilog2().map_or(0, |bits| 1usize << bits);
        }
        if let Some(selection) = &options.selection {
            if selection.window != [w.rows, w.flights, w.workers]
                || !selection.cache.contains(&(w.cache as u64))
                || !selection.live_host.contains(&decision.effective_bytes)
            {
                return Err("live selector resource snapshot is outside the selected calibration".into());
            }
        }
        if *w != before {
            let growth = snapshot.accounted.unwrap().saturating_sub(self.previous.accounted.unwrap());
            let granularity = snapshot.granularity.unwrap();
            let available_drop = self.previous.available.unwrap().saturating_sub(snapshot.available.unwrap());
            let limit_drop = snapshot.limits.iter().any(|(name, &(used, limit))| {
                !matches!(name.as_str(), "process_commit" | "process_address_space") &&
                self.previous.limits.get(name).is_none_or(|&(old_used, old_limit)| {
                    limit < old_limit || used.saturating_sub(old_used) > growth.saturating_add(granularity)
                })
            });
            let external = limit_drop || available_drop > growth.saturating_add(granularity);
            let reason = match (growth > 0, external) {
                (true, true) => "mixed_pressure",
                (true, false) => "process_growth",
                (false, _) => "external_pressure",
            };
            stats.adjustments.push(format!(
                r#"{{"at_ns":{},"after_rows":{},"reason":"{reason}","before":{},"after":{},"accounted_growth_bytes":{growth},"available_drop_bytes":{available_drop},"limit_pressure":{limit_drop},"observation":{}}}"#,
                origin.elapsed().as_nanos(), stats.get("written_rows"), before.json(), w.json(), decision.json));
        }
        self.previous = snapshot;
        Ok(())
    }
}

#[derive(Default)]
struct Block {
    first: usize,
    selectors: Vec<u64>,
    rows: Vec<Row>,
    encoded: Vec<u8>,
    stats: Stats,
    prepared: layout::Prepared,
    encoder: usize,
    fault: Option<String>,
    cache: usize,
    worker: usize,
    compute: [u64; 2],
    prepare: [u64; 2],
    device: [u64; 2],
    encode: [u64; 2],
}

fn interval(origin: Instant, start: Instant) -> [u64; 2] {
    [start.duration_since(origin).as_nanos() as u64, origin.elapsed().as_nanos() as u64]
}

impl Block {
    fn read(input: &mut BufReader<File>, first: usize, size: usize, cache: usize) -> Outcome<Self> {
        let mut block = Block { first, cache, selectors: Vec::with_capacity(size),
                                rows: Vec::with_capacity(size), ..Block::default() };
        for _ in 0..size {
            let mut raw = [0; 8];
            input.read_exact(&mut raw)?;
            block.selectors.push(u64::from_le_bytes(raw));
        }
        Ok(block)
    }

    fn attempt(&mut self, run: impl FnOnce(&mut Self) -> Outcome<()>) {
        if self.fault.is_some() { return; }
        self.fault = match catch_unwind(AssertUnwindSafe(|| run(self))) {
            Ok(Ok(())) => None,
            Ok(Err(problem)) => Some(problem.to_string()),
            Err(error) => Some(error.downcast_ref::<String>().map(String::as_str)
                .or_else(|| error.downcast_ref::<&str>().copied())
                .unwrap_or("numeric selector panicked").to_owned()),
        };
    }

    fn calculate(&mut self, scope: &Optimization, options: &Options, origin: Instant) {
        scope.throttle(self.cache);
        let start = Instant::now();
        self.attempt(|b| {
            b.stats.failure_phase = "calculation";
            options.check_cancel()?;
            Session::rows(scope, &b.selectors, b.first, &mut b.rows,
                         &mut b.stats, options.segment_cut())
        });
        if options.cache_entries.is_some() { self.cache = scope.cache_growth_bytes(); }
        self.compute = interval(origin, start);
        self.stats.time("calculation_ns", start);
        if options.segment_cut().is_none() && !options.variant.ends_with("bounded") {
            self.stats.add("processed_group_periods", self.rows.len() * PERIOD_GROUP_MEMBERS.unwrap_or(0));
        }
        self.stats.add("shards", 1);
    }

    fn prepare(&mut self, scope: &Optimization, options: &Options, origin: Instant, warp: usize, capacity: usize) {
        let start = Instant::now();
        scope.throttle(self.cache);
        self.attempt(|b| {
            b.stats.failure_phase = "calculation";
            options.check_cancel()?;
            b.prepared.prepare(scope, &b.selectors, b.first, &mut b.rows, &mut b.stats, options, warp, capacity)
        });
        if options.cache_entries.is_some() { self.cache = scope.cache_growth_bytes(); }
        self.prepare = interval(origin, start);
        self.stats.time("calculation_ns", start);
    }

    fn submit(&mut self, session: &mut Session, options: &Options, origin: Instant, capacity: usize) {
        let start = Instant::now();
        self.attempt(|b| {
            b.stats.kernel_epoch = Some(origin);
            b.prepared.submit(session, options, &b.selectors, b.first, capacity, &mut b.rows, &mut b.stats)
        });
        self.device = interval(origin, start);
        self.stats.time("calculation_ns", start);
    }

    fn encode(&mut self, origin: Instant) {
        let start = Instant::now();
        self.attempt(|b| {
            b.stats.failure_phase = "encoding";
            encode_rows(&b.rows, &mut b.encoded)
        });
        self.encode = interval(origin, start);
        self.stats.time("encode_ns", start);
    }
}

fn encode_rows(rows: &[Row], encoded: &mut impl Write) -> Outcome<()> {
    struct Lines<'a>(&'a [Row]);
    impl std::fmt::Debug for Lines<'_> {
        fn fmt(&self, f: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
            for row in self.0 {
                f.write_str("[")?;
                for (column, &value) in row.iter().enumerate() {
                    if column != 0 {
                        if value.to_bits() == 0 {
                            f.write_str(", 0.0")?;
                            continue;
                        }
                        f.write_str(", ")?;
                    }
                    // Exact i32 values use fixed decimal Debug notation. Compare
                    // bits so that negative zero still takes the float path.
                    let integer = value as i32;
                    if (integer as f64).to_bits() == value.to_bits() {
                        std::fmt::Display::fmt(&integer, f)?;
                        f.write_str(".0")?;
                    } else {
                        std::fmt::Debug::fmt(&value, f)?;
                    }
                }
                f.write_str("]\n")?;
            }
            Ok(())
        }
    }
    write!(encoded, "{:?}", Lines(rows))?;
    Ok(())
}

struct Writer<'a> {
    output: &'a mut BufWriter<File>,
    timeline: Option<BufWriter<File>>,
    options: &'a Options,
    origin: Instant,
}

impl Writer<'_> {
    fn emit(&mut self, b: Block, stats: &mut Stats) -> Outcome<Vec<u8>> {
        self.options.check_cancel()?;
        let size = b.selectors.len();
        if b.first != stats.get("written_rows") + 1 { return Err("noncontiguous selector block".into()); }
        stats.position = b.stats.position;
        stats.selector = b.stats.selector;
        if b.stats.device.is_some() { stats.device = b.stats.device; }
        for (key, value) in b.stats.values {
            match key {
                "device_live_effective_min_bytes" | "device_live_effective_max_bytes" => stats.record_live_device(value),
                "device_total_bytes" => stats.peak(key, value),
                _ if key.contains("_peak_") => stats.peak(key, value),
                _ => stats.add(key, value),
            }
        }
        if let Some(fault) = b.fault {
            stats.failure_phase = b.stats.failure_phase;
            return Err(fault.into());
        }
        stats.failure_phase = "validation";
        if b.rows.len() != size || b.encoded.is_empty() { return Err("incomplete encoded selector block".into()); }
        if self.options.mode == "require-device" { stats.prepared_rows += size; }
        else { stats.compute_rows[b.worker] += size; }
        // Each lane completes in order. At the next drained boundary we have the
        // latest growth report from every active cache, including the GPU preparer.
        if let Some(growth) = stats.explicit_cache_growth.get_mut(b.worker) { *growth = b.cache; }
        stats.encoded_rows[b.encoder] += size;
        stats.failure_phase = "publication";
        let used = stats.get("input_spool_bytes") + stats.get("output_bytes") + stats.get("timeline_bytes");
        if b.encoded.len() > self.options.temp_bytes - used {
            return Err("ordered result exceeds the temporary byte budget".into());
        }
        let start = Instant::now();
        self.output.write_all(&b.encoded)?;
        let write = interval(self.origin, start);
        stats.time("stage_write_ns", start);
        stats.add("output_bytes", b.encoded.len());
        let used = used + b.encoded.len();
        if let Some(timeline) = &mut self.timeline {
            let record = format!(
                r#"{{"first":{},"rows":{},"worker":{},"encoder":{},"compute":{:?},"prepare":{:?},"device":{:?},"encode":{:?},"write":{write:?},"cuda_launches":{:?}}}"#,
                b.first, size, b.worker, b.encoder, b.compute, b.prepare, b.device, b.encode, b.stats.launches);
            if record.len() + 1 > self.options.temp_bytes - used {
                return Err("timeline exceeds the temporary byte budget".into());
            }
            writeln!(timeline, "{record}")?;
            stats.add("timeline_bytes", record.len() + 1);
            stats.peak("temp_peak_bytes", used + record.len() + 1);
        } else {
            stats.peak("temp_peak_bytes", used);
        }
        stats.add("written_rows", size);
        Ok(b.encoded)
    }
}

// The sender never owns more than one admitted window. Per-worker queues preserve
// input order even when later chunks finish or report calculation errors first.
type Lane = (mpsc::Sender<Block>, mpsc::Receiver<Block>);

fn worker<'scope, 'env: 'scope>(
    threads: &'scope thread::Scope<'scope, 'env>, mut action: impl FnMut(&mut Block) + Send + 'scope,
) -> Outcome<Lane> {
    let (send, receive) = mpsc::channel();
    let (done, result) = mpsc::channel();
    // MinGW starts the main thread at extended x87 precision and Windows workers at double.
    #[cfg(all(windows, target_env = "gnu", any(target_arch = "x86", target_arch = "x86_64")))]
    let mut precision = 0_u16;
    #[cfg(all(windows, target_env = "gnu", any(target_arch = "x86", target_arch = "x86_64")))]
    unsafe { std::arch::asm!("fnstcw [{}]", in(reg) &mut precision); }
    thread::Builder::new().stack_size(STACK).spawn_scoped(threads, move || {
        #[cfg(all(windows, target_env = "gnu", any(target_arch = "x86", target_arch = "x86_64")))]
        unsafe { std::arch::asm!("fldcw [{}]", in(reg) &precision); }
        for mut block in receive {
            action(&mut block);
            if done.send(block).is_err() { break; }
        }
    })?;
    Ok((send, result))
}

const STACK: usize = 2 * 1024 * 1024;

fn run_cpu(session: &mut Session, options: &Options, writer: &mut Writer, stats: &mut Stats,
           scopes: &mut [Optimization], schedule: &mut Schedule, input: &mut BufReader<File>,
           count: usize, capacity: usize) -> Outcome<()> {
    let origin = writer.origin;
    let pipeline = options.pipeline && schedule.window.flights > 1 && session.device.is_none();
    let spawn = scopes.len() - usize::from(!pipeline);
    let (remote, local) = scopes.split_at_mut(spawn);
    thread::scope(|threads| {
        let mut lanes = Vec::new();
        for scope in remote {
            lanes.push(worker(threads, move |block| {
                block.calculate(scope, options, origin);
                if pipeline { block.encoder = block.worker; block.encode(origin); }
            })?);
        }
        // A Windows Toolhelp snapshot enumerates every thread on the machine.
        if options.sample_threads() { stats.active_threads = platform::resources(true).threads; }
        stats.peak("worker_threads_peak", spawn + 1);
        let mut start = 0;
        let mut encoded = Vec::new();
        while start < count {
            options.check_cancel()?;
            if start > 0 {
                schedule.recheck(options, stats, origin, (spawn == 0).then_some(&mut encoded))?;
            }
            let w = schedule.window;
            let jobs = w.flights.min((count - start).div_ceil(w.rows));
            let mut pending = Vec::with_capacity(jobs);
            for i in 0..jobs {
                let size = w.rows.min(count - start);
                let mut block = Block::read(input, start + 1, size, w.cache / (spawn + local.len()))?;
                block.worker = i % w.workers;
                start += size;
                if let Some((send, _)) = lanes.get(block.worker) {
                    send.send(block).map_err(|_| "selector worker disconnected")?;
                    pending.push(None);
                } else {
                    block.calculate(&local[0], options, origin);
                    pending.push(Some(block));
                }
            }
            stats.peak("peak_in_flight", jobs);
            let wait = Instant::now();
            for (i, slot) in pending.iter_mut().enumerate() {
                if slot.is_none() {
                    let tick = Instant::now();
                    *slot = Some(lanes[i % w.workers].1.recv()?);
                    stats.time("queue_wait_ns", tick);
                }
                if pipeline { writer.emit(slot.take().unwrap(), stats)?; }
            }
            if pipeline && start < count { stats.time("backpressure_ns", wait); }
            if !pipeline {
                for mut block in pending.into_iter().flatten() {
                    if spawn == 0 { block.encoded = std::mem::take(&mut encoded); }
                    block.encode(origin);
                    let bytes = writer.emit(block, stats)?;
                    if spawn == 0 {
                        encoded = bytes;
                        encoded.clear();
                    }
                }
            }
        }
        Ok(())
    })
}


fn run_gpu(session: &mut Session, options: &Options, writer: &mut Writer, stats: &mut Stats,
           scope: &mut Optimization, schedule: &mut Schedule, input: &mut BufReader<File>,
           count: usize, capacity: usize) -> Outcome<()> {
    let origin = writer.origin;
    let warp = session.device.as_ref().unwrap().warp;
    let mut start = 0;
    if schedule.window.workers == 1 {
        stats.active_threads = platform::resources(true).threads;
        stats.peak("worker_threads_peak", 1);
        let mut encoded = Vec::new();
        while start < count {
            if start > 0 { schedule.recheck(options, stats, origin, Some(&mut encoded))?; }
            let size = schedule.window.rows.min(count - start);
            let mut block = Block::read(input, start + 1, size, schedule.window.cache)?;
            start += size;
            stats.peak("peak_in_flight", 1);
            block.prepare(scope, options, origin, warp, capacity);
            block.submit(session, options, origin, capacity);
            block.encoded = encoded;
            block.encode(origin);
            encoded = writer.emit(block, stats)?;
            encoded.clear();
        }
        return Ok(());
    }
    // CUDA context, events and resident allocations never leave the submitting thread.
    thread::scope(|threads| {
        let (prepare, prepared) = worker(threads, move |b| b.prepare(scope, options, origin, warp, capacity))?;
        let (encoders, encoded): (Vec<_>, Vec<_>) = (0..schedule.window.workers - 3)
            .map(|index| worker(threads, move |b| { b.encoder = index; b.encode(origin); }))
            .collect::<Outcome<Vec<_>>>()?.into_iter().unzip();
        let (submit, queue) = mpsc::channel::<usize>();
        let (written, ack) = mpsc::channel();
        let (state, next) = mpsc::channel::<Stats>();
        thread::Builder::new().stack_size(STACK).spawn_scoped(threads, move || {
            for mut accumulated in next {
                let mut error = None;
                for index in &queue {
                    if index == usize::MAX { break; }
                    let Ok(block) = encoded[index].recv() else { return; };
                    if error.is_none() { error = writer.emit(block, &mut accumulated).err().map(|e| e.to_string()); }
                }
                if written.send((accumulated, error)).is_err() { return; }
            }
        })?;
        stats.active_threads = platform::resources(true).threads;
        stats.peak("worker_threads_peak", encoders.len() + 3);
        while start < count {
            options.check_cancel()?;
            if start > 0 { schedule.recheck(options, stats, origin, None)?; }
            let w = schedule.window;
            let jobs = w.flights.min((count - start).div_ceil(w.rows));
            stats.peak("peak_in_flight", jobs);
            for _ in 0..jobs {
                let size = w.rows.min(count - start);
                let block = Block::read(input, start + 1, size, w.cache)?;
                prepare.send(block).map_err(|_| "CUDA preparation disconnected")?;
                start += size;
            }
            state.send(std::mem::take(stats)).map_err(|_| "ordered writer disconnected")?;
            for i in 0..jobs {
                let tick = Instant::now();
                let mut block = prepared.recv()?;
                block.stats.time("queue_wait_ns", tick);
                block.submit(session, options, origin, capacity);
                let index = i % encoders.len();
                encoders[index].send(block).map_err(|_| "encoder disconnected")?;
                submit.send(index)?;
            }
            let wait = Instant::now();
            submit.send(usize::MAX)?;
            let (updated, error) = ack.recv()?;
            *stats = updated;
            stats.time("backpressure_ns", wait);
            if let Some(error) = error { return Err(error.into()); }
        }
        Ok(())
    })
}

// The largest finite binary64 Debug lexeme plus separators fits in 32 bytes.
const ENCODED_CELL_BYTES: usize = 32;

pub(super) fn temp_upper(options: &Options, count: usize, cpus: usize, budget_bytes: usize) -> (usize, usize) {
    // One selector, encoded row and at most one timeline record and launch per row.
    let per_row = 8 + 2 + ENCODED_CELL_BYTES * (std::mem::size_of::<Row>() / 8)
        + if options.trace_schedule() { 640 } else { 0 };
    // Rows, flights and workers only decrease. Cache contractions are quantized
    // to powers of two. Charge at most one resource adjustment at each drain.
    let adjustments = count.min(2 * TILE + 4 * cpus + usize::BITS as usize);
    let receipt = 64 * 1024 + adjustments.saturating_mul(1024 + 2 * budget_bytes);
    (count.saturating_mul(per_row).saturating_add(receipt), receipt)
}

pub(super) fn row_bytes(device: bool, image: Image) -> usize {
    // Includes a second vector allocation during growth and the longest f64 Debug representation.
    8 + 2 * std::mem::size_of::<Row>() + 2 * ENCODED_CELL_BYTES * std::mem::size_of::<Row>() / 8 + if device {
        128 + 2 * std::mem::size_of::<crate::Profile>() + 24 * (image.input + image.output)
    } else { 0 }
}

pub(super) struct Admission {
    pub budget: resource_budget::Budget,
    pub schedule: Option<Schedule>,
    cache_base: usize,
    workers: usize,
    limit: usize,
}

pub(super) fn admit(options: &Options, snapshot: resource_budget::Snapshot, device: bool, count: usize,
                    capacity: usize, workspace: usize, row_bytes: usize, cpus: usize) -> Admission {
    let requested = options.workers.unwrap_or(if options.pipeline { cpus } else { 1 });
    let cache_base = Optimization::required_cache_bytes(&options.variant, None);
    let explicit = Optimization::required_cache_bytes(&options.variant, options.cache_entries) - cache_base;
    let decision = resource_budget::decide(&snapshot, options.memory, 0,
        (workspace + row_bytes + cache_base + explicit) as u64, 0);
    if decision.reason != "admitted" {
        return Admission { budget: decision, schedule: None, cache_base, workers: 0, limit: 0 };
    }
    let room = decision.additional_bytes as usize - workspace - explicit;
    let mut limit = requested.min(cpus).min(count);
    limit = limit.min(1 + (room - cache_base - row_bytes) / (STACK + cache_base + row_bytes));
    let mut flights = options.in_flight.unwrap_or(usize::MAX).min(count)
        .min(if options.pipeline { 2 * limit } else { limit });
    if limit == 1 || device && (!options.pipeline || limit.min(flights) < 4) { flights = 1; }
    limit = limit.min(flights);
    let workers = if device { 1 } else if options.pipeline && limit > 1 { limit - 1 } else { limit };
    let fixed = workspace + (limit - 1) * STACK + workers * cache_base;
    let available = decision.additional_bytes as usize - fixed - explicit;
    flights = flights.min(available / row_bytes);
    let max_rows = if options.layout.is_some() { 2 * capacity } else { capacity };
    let rows = options.block.unwrap_or_else(|| max_rows.min(count.div_ceil(workers)))
        .min(max_rows).min(available / flights / row_bytes);
    let pending = fixed + rows * flights * row_bytes;
    let cache = if options.cache_entries.is_some() || cache_base == 0 { explicit } else {
        decision.additional_bytes as usize - pending
    };
    let schedule = Schedule {
        window: Window { rows, flights, workers: if device { limit } else { workers }, cache }, row_bytes, fixed: workspace,
        previous: snapshot,
    };

    Admission { budget: decision, schedule: Some(schedule), cache_base, workers, limit }
}

impl Admission {
    pub(super) fn scopes(&self, options: &Options, schedule: &mut Schedule) -> Outcome<Vec<Optimization>> {
        let mut scopes = Vec::with_capacity(self.workers);
        for i in 0..self.workers {
            let entries = options.cache_entries.map(|n| n / self.workers + usize::from(i < n % self.workers));
            let share = if entries.is_some() {
                Optimization::required_cache_bytes(&options.variant, entries) - self.cache_base
            } else { schedule.window.cache / self.workers };
            let other = self.budget.additional_bytes - (share + self.cache_base) as u64;
            scopes.push(Optimization::new(&options.variant, &schedule.previous, entries, options.memory, other)?);
        }
        if options.cache_entries.is_none() {
            schedule.window.cache = scopes.iter().map(Optimization::cache_growth_bytes).sum();
        }
        Ok(scopes)
    }
}

pub(super) fn process(session: &mut Session, options: &Options, staging: &Path, stats: &mut Stats,
                      input: &mut BufReader<File>, output: &mut BufWriter<File>, origin: Instant,
                      count: usize, capacity: usize, workspace: usize, row_bytes: usize) -> Outcome<()> {
    let device = session.device.is_some();
    let resources = platform::resources(false);
    let cpus = if resources.hidden_job { 1 } else { resources.parallelism.unwrap_or(1) };
    let snapshot = platform::snapshot(stats, options)?;
    let mut admission = admit(options, snapshot, device, count, capacity, workspace, row_bytes, cpus);
    let Some(mut schedule) = admission.schedule.take() else {
        stats.observation_missing = admission.budget.reason == "measurement_unavailable";
        return Err(format!("selector memory budget rejected after initialization: {}", admission.budget.json).into());
    };
    let mut scopes = admission.scopes(options, &mut schedule)?;
    let Admission { budget, workers, limit, .. } = admission;
    let actual_initial = budget.effective_bytes;
    stats.initial_budget = Some(budget.json);
    if let Some(selection) = &options.selection {
        if selection.capacity != capacity || !schedule.selected_window(selection)
            || !selection.initial_host.contains(&actual_initial)
            || !selection.live_host.contains(&actual_initial)
        {
            stats.failure_phase = "selection_preflight";
            return Err("initial selector resource snapshot is outside the selected calibration".into());
        }
    }
    let rows = schedule.window.rows;

    stats.add("worker_limit", limit);
    stats.add("resource_checks", 1);
    stats.add("block_rows", rows);
    if !device { stats.compute_rows.resize(workers, 0); }
    stats.encoded_rows.resize(if device { limit.saturating_sub(3).max(1) }
        else if options.pipeline { workers } else { 1 }, 0);
    if options.cache_entries.is_some() {
        stats.explicit_cache_growth = scopes.iter().map(Optimization::cache_growth_bytes).collect();
    }
    stats.initial = Some(schedule.window.json());
    let mut writer = Writer { output, options, origin, timeline: if options.trace_schedule() {
        Some(BufWriter::new(File::create(staging.join("timeline.jsonl"))?))
    } else { None } };
    let result = if device {
        run_gpu(session, options, &mut writer, stats, &mut scopes[0], &mut schedule, input, count, capacity)
    } else {
        run_cpu(session, options, &mut writer, stats, &mut scopes, &mut schedule, input, count, capacity)
    };
    for scope in &scopes { scope.record(stats); }
    result?;
    if let Some(log) = &mut writer.timeline {
        log.flush()?;
        log.get_ref().sync_all()?;
    }
    Ok(())
}


#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn decline_missing_measurements_and_contract_at_a_drained_boundary() {
        let options = Options::parse(["require-device", "full", "trial", "1", "100000", "requests"]
            .into_iter().map(OsString::from)).unwrap();
        let snapshot = |used, limit| resource_budget::Snapshot {
            accounting: "process_address_space", available: Some(10_000), accounted: Some(used),
            granularity: Some(10), background_drop: Some(0),
            limits: BTreeMap::from([("container_memory_0".into(), (used, limit))]),
            unknown: vec![],
        };
        let mut schedule = Schedule {
            window: Window { rows: 100, flights: 8, workers: 6, cache: 0 },
            previous: snapshot(100, 10_000), fixed: 100, row_bytes: 10,
        };
        let origin = Instant::now();
        let mut stats = Stats::default();
        schedule.observe(snapshot(100, 10_000), &options, &mut stats, origin, None).unwrap();
        assert!(stats.adjustments.is_empty());
        schedule.observe(snapshot(200, 1_000), &options, &mut stats, origin, None).unwrap();
        assert_eq!((schedule.window.flights, schedule.window.rows, schedule.window.workers), (1, 70, 6));
        assert!(stats.adjustments[0].contains("mixed_pressure"));
        // A constrained sample fits the rows but not the cache. Release the
        // spare buffer, then remeasure instead of reducing reuse on stale data.
        let mut serial = Schedule {
            window: Window { rows: 100, flights: 1, workers: 1, cache: 1000 },
            previous: snapshot(100, 10_000), fixed: 100, row_bytes: 10,
        };
        let mut encoded = Vec::with_capacity(128);
        let explicit = Options::parse(["require-device", "full", "trial", "1", "100000",
                                           "--memory-bytes", "4096", "requests"].into_iter().map(OsString::from)).unwrap();
        serial.observe(snapshot(100, 10_000), &explicit, &mut stats, origin, Some(&mut encoded)).unwrap();
        assert!(encoded.capacity() >= 128);
        // The actual test process cannot fit in 4096 bytes on the fresh sample.
        assert!(serial.observe(snapshot(100, 1500), &explicit, &mut stats, origin, Some(&mut encoded)).is_err());
        assert_eq!(encoded.capacity(), 0);

        let mut unknown = snapshot(200, 1_000);
        unknown.unknown.push("container_memory_limit");
        assert!(schedule.observe(unknown, &options, &mut stats, origin, None).is_err());
        assert!(stats.receipt(&options, Some("measurement_unavailable")).unwrap().contains("observation_missing"));
        let mut fields = String::new();
        platform::Resources::default().record(&mut fields, None, true);
        assert!(fields.contains("\"peak_rss_bytes\":null") && fields.contains("platform observation unavailable"));
    }

    #[test]
    fn selected_budget_rechecks_even_when_the_window_still_fits() {
        let options = Options::parse([
            "cpu", "full", "trial", "1", "100000", "requests",
            "--selection-limits", "8:1:1:8:0:0:9000:11000:9000:11000:9000:11000:0:0:0:0",
        ].into_iter().map(OsString::from)).unwrap();
        let snapshot = |available| resource_budget::Snapshot {
            accounting: "synthetic", available: Some(available), accounted: Some(100),
            granularity: Some(100), background_drop: Some(0), limits: BTreeMap::new(), unknown: vec![],
        };
        let mut schedule = Schedule {
            window: Window { rows: 8, flights: 1, workers: 1, cache: 0 },
            previous: snapshot(10_000), fixed: 100, row_bytes: 10,
        };
        let origin = Instant::now();
        let mut stats = Stats::default();
        schedule.observe(snapshot(9_900), &options, &mut stats, origin, None).unwrap();
        let error = schedule.observe(snapshot(8_900), &options, &mut stats, origin, None).unwrap_err();
        assert!(error.to_string().contains("outside the selected calibration"));
        assert_eq!(schedule.window.rows, 8);
        assert_eq!(stats.failure_phase, "resource_recheck");
    }

    #[test]
    fn encoded_rows_match_float_debug_bytes() {
        let values = [
            0.0, -0.0, 1.0, -7.0, i32::MIN as f64, i32::MAX as f64, i32::MIN as f64 - 1.0,
            i32::MAX as f64 + 1.0, 1.5, -1e-6, 1e16, f64::from_bits(1), f64::MAX,
        ];
        let rows: Vec<Row> = (0..values.len()).map(|i|
            std::array::from_fn(|j| values[(i + j) % values.len()])).collect();
        let (mut expected, mut actual) = (Vec::new(), Vec::new());
        for row in &rows { writeln!(expected, "{row:?}").unwrap(); }
        for chunk in rows.chunks(3) { encode_rows(chunk, &mut actual).unwrap(); }
        assert_eq!(actual, expected);
    }

    #[test]
    fn encoding_short_write_fails_the_block() {
        let mut bytes: &mut [u8] = &mut [];
        let mut block = Block::default();
        block.attempt(|_| encode_rows(&[[0.0; std::mem::size_of::<Row>() / 8]], &mut bytes));
        assert!(block.fault.is_some());
    }
}
