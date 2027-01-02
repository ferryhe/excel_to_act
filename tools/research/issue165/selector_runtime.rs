//! Standalone trial runner. A completed directory is one ordered, unqualified attempt.

#[path = "selector_platform.rs"]
mod platform;
#[path = "selector_pipeline.rs"]
mod pipeline;
#[path = "selector_layout.rs"]
mod layout;
use crate::selector_cuda::{Device, Image};
use crate::{
    calculate_cpu, calculate_segmented, resource_budget, Optimization, Row, CPU_VARIANTS, CUDA_VARIANTS,
    DEVICE_STEPS, FORMULA_STEPS, INPUT_WIDTH, KERNEL_ID, LOWER, MAPPING_ID, PERIOD_GROUP_MEMBERS, PLAN_ID,
    SEGMENT_ID, SEGMENT_KERNEL_ID, SEGMENT_PERIODS, SEGMENT_SLOTS,
    SOURCE_ID, TARGETS, TILE, UPPER,
};
use std::collections::BTreeMap;
use std::ffi::OsString;
use std::fs::{self, File};
use std::io::{self, BufRead, BufReader, BufWriter, Read, Seek, Write};
use std::panic::{catch_unwind, AssertUnwindSafe};
use std::path::{Path, PathBuf};
use std::process::ExitCode;
use std::time::Instant;

pub type Outcome<T> = Result<T, Box<dyn std::error::Error>>;

const PHASES: &[&str] = &[
    "preflight_ns", "initialization_ns", "compile_ns", "module_load_ns", "pack_ns",
    "layout_ns", "gather_ns", "scatter_ns", "writeback_ns", "host_to_device_ns", "device_to_host_ns", "kernel_sync_ns",
    "cuda_event_ns", "device_buffer_reset_ns", "allocation_ns", "calculation_ns",
    "queue_wait_ns", "backpressure_ns", "encode_ns", "stage_write_ns", "stage_sync_ns", "api_ns",
];
const COUNTS: &[&str] = &[
    "kernel_count", "synchronized_round_trips", "host_to_device_calls", "host_to_device_bytes",
    "device_to_host_calls", "device_to_host_bytes", "device_buffer_reset_bytes", "device_rows",
    "writeback_rows", "writeback_cells", "reserved_peak_bytes", "shards", "capacity", "padded_rows",
    "rows", "written_rows", "output_bytes", "input_spool_bytes", "temp_peak_bytes",
    "reordered_rows", "cross_shard_rows", "saved_warp_periods", "adjacent_same_policy",
    "device_workspace_bytes", "device_unscaled_bytes", "warp_width",
    "resource_checks", "worker_limit", "peak_in_flight", "worker_threads_peak", "timeline_bytes", "block_rows",
    "index_reads", "cache_entries", "cache_capacity", "cache_allocation_upper_bytes",
    "formula_preparations", "cache_hits", "processed_group_periods", "omitted_group_periods",
];
const SEGMENT_COUNTS: &[&str] = &[
    "processed_segment_periods", "omitted_segment_periods", "skipped_formula_instructions",
    "retained_formula_instructions", "device_dispatched_formula_instructions",
];

struct DeviceObservation {
    name: String,
    verification: Option<String>,
    budget: Option<String>,
}

#[derive(Default)]
pub struct Stats {
    values: BTreeMap<&'static str, usize>,
    pub formula_reuses: [usize; 4],
    device: Option<Box<DeviceObservation>>,
    pub kernel_epoch: Option<Instant>,
    pub launches: Vec<[u64; 3]>,
    budget: Option<String>,
    hard_limit: Option<u64>,
    compute_rows: Vec<usize>,
    explicit_cache_growth: Vec<usize>,
    encoded_rows: Vec<usize>,
    prepared_rows: usize,
    adjustments: Vec<String>,
    initial: Option<String>,
    initial_budget: Option<String>,
    observation_missing: bool,
    active_threads: Option<usize>,
    pub cache_budget: Option<String>,
    position: usize,
    selector: Option<u64>,
    pub failure_phase: &'static str,
}

impl Stats {
    pub fn record_device_budget(&mut self, free: usize, effective: usize, required: usize) {
        if let Some(device) = &mut self.device {
            device.budget = Some(device_budget_json(free, effective, required));
        }
    }

    pub fn record_live_device(&mut self, effective: usize) {
        let low = self.values.entry("device_live_effective_min_bytes").or_insert(effective);
        *low = (*low).min(effective);
        self.peak("device_live_effective_max_bytes", effective);
    }

    pub fn add(&mut self, name: &'static str, amount: usize) {
        *self.values.entry(name).or_default() += amount;
    }

    pub fn peak(&mut self, name: &'static str, amount: usize) {
        let value = self.values.entry(name).or_default();
        *value = (*value).max(amount);
    }

    pub fn cuda_event(&mut self, launch: Instant, synchronized: Instant, duration: u64) {
        self.add("cuda_event_ns", duration as usize);
        if let Some(epoch) = self.kernel_epoch {
            self.launches.push([launch.duration_since(epoch).as_nanos() as u64,
                                synchronized.duration_since(epoch).as_nanos() as u64, duration]);
        }
    }

    pub fn time(&mut self, name: &'static str, start: Instant) {
        self.add(name, start.elapsed().as_nanos() as usize);
    }

    fn get(&self, name: &str) -> usize {
        self.values.get(name).copied().unwrap_or(0)
    }

    fn segment_work(&mut self, rows: usize, periods: usize, slots: usize, device: bool) {
        self.add("processed_segment_periods", rows * SEGMENT_PERIODS - periods);
        self.add("omitted_segment_periods", periods);
        self.add("skipped_formula_instructions", slots);
        self.add("retained_formula_instructions", rows * FORMULA_STEPS - slots);
        if device {
            self.add("device_dispatched_formula_instructions", rows * DEVICE_STEPS - slots);
        }
    }

    fn receipt(&mut self, options: &Options, error: Option<&str>) -> Outcome<String> {
        let device_targets = if self.get("device_rows") > 0 { TARGETS } else { &[] };
        let actual = match (error, options.mode.as_str()) {
            (Some(_), _) => "failed",
            (None, "require-device") => "hybrid",
            (None, _) => "cpu",
        };
        let reason = match actual {
            "hybrid" => "parallel_numeric",
            "cpu" if options.mode == "auto" => "auto_requires_qualified_evidence",
            "cpu" => "forced_cpu",
            _ => "failed",
        };
        let mut fields = format!(
            r#"{{"schema_version":"step5.selector_native_attempt.v1","requested":"{}","actual":"{actual}","reason":"{reason}","variant":"{}","host_runtime":"rust","pid":{},"processes":1,"fallbacks":0,"failures":{},"device_targets":{device_targets:?},"formula_reuses_fixed_p_s_ps":{:?},"source_sha256":"{SOURCE_ID}","ordered_sha256":"{PLAN_ID}","mapping_sha256":"{MAPPING_ID}","kernel_sha256":"{KERNEL_ID}","request_encoding":"u64le","temp_limit_bytes":{}"#,
            options.mode, options.variant, std::process::id(), usize::from(error.is_some()),
            self.formula_reuses, options.temp_bytes,
        );
        for field in PHASES.iter().chain(COUNTS) {
            fields.push_str(&format!(",\"{field}\":{}", self.get(field)));
        }
        if let Some(cut) = options.segment_cut() {
            fields.push_str(&format!(",\"segment_sha256\":\"{SEGMENT_ID}\",\"segment_cut\":{cut}"));
            if options.mode == "require-device" {
                fields.push_str(&format!(",\"segment_kernel_sha256\":\"{SEGMENT_KERNEL_ID}\""));
            }
            for field in SEGMENT_COUNTS {
                fields.push_str(&format!(",\"{field}\":{}", self.get(field)));
            }
        }
        fields.push_str(&format!(",\"resource_budget\":{},\"cache_resource_budget\":{}",
            self.budget.as_deref().unwrap_or("null"), self.cache_budget.as_deref().unwrap_or("null")));
        fields.push_str(&format!(",\"native_contract_sha256\":\"{}\"", crate::NATIVE_CONTRACT));
        #[cfg(selector_math_build)]
        crate::selector_math::record(&mut fields);
        let limit = if cfg!(windows) { "job_commit_limit_bytes" } else { "address_space_limit_bytes" };
        let observations = platform::resources(false);
        #[cfg(windows)]
        if error.is_none() { observations.check_working_set(self, options)?; }
        let state = if self.observation_missing || observations.hidden_job || observations.parallelism.is_none() || observations.rss.is_none() { "observation_missing" } else if self.adjustments.is_empty() {
            "unchanged"
        } else { "adjusted" };
        fields.push_str(&format!(
            r#","{limit}":{},"compute_rows":{:?},"pipeline_requested":{},"initial_config":{},"adjustment_status":"{state}","adjustments":[{}]"#,
            optional_number(self.hard_limit), self.compute_rows, options.pipeline,
            self.initial.as_deref().unwrap_or("null"), self.adjustments.join(",")
        ));
        fields.push_str(&format!(",\"period_group_members_per_row\":{}",
                                 optional_number(PERIOD_GROUP_MEMBERS.map(|count| count as u64))));
        if options.mode == "require-device" {
            fields.push_str(&format!(
                r#","layout":{},"active_kernel_sha256":"{}","device_ordinal":{},"device_limit_bytes":{},"group_cut":{}"#,
                options.layout.as_deref().map_or("null".to_owned(), quoted), options.image().id,
                options.ordinal.unwrap_or(0), optional_number(options.device_bytes.map(|n| n as u64)), options.group_cut()));
            let observation = self.device.as_deref();
            fields.push_str(&format!(",\"device_budget\":{},\"device_verification\":{}",
                observation.and_then(|item| item.budget.as_deref()).unwrap_or("null"),
                observation.and_then(|item| item.verification.as_deref()).map_or("null".to_owned(), quoted)));
            if let Some(low) = self.values.get("device_live_effective_min_bytes") {
                let high = self.get("device_live_effective_max_bytes");
                fields.push_str(&format!(",\"device_live_effective_bytes\":[{low},{high}]"));
            }
            let adjusted = self.get("adjusted_launches");
            fields.push_str(&format!(
                r#","adjusted_launches":{adjusted},"adjusted_threads_per_block":{}"#,
                optional_number((adjusted > 0).then(|| self.get("tile_threads") as u64))));
            for name in ["device_sampled_peak_used_bytes", "device_total_bytes", "device_multiprocessors"] {
                fields.push_str(&format!(",\"{name}\":{}", optional_number(self.values.get(name).map(|v| *v as u64))));
            }
        }
        fields.push_str(&format!(r#","encode_rows":{:?},"prepare_rows":{}"#, self.encoded_rows, self.prepared_rows));
        fields.push_str(&format!(r#","initial_budget":{}"#, self.initial_budget.as_deref().unwrap_or("null")));
        observations.record(&mut fields, self.active_threads, options.sample_threads());
        fields.push_str(&format!(
            ",\"device\":{},\"position\":{},\"selector\":{},\"error\":{}}}",
            self.device.as_deref().map_or("null".to_owned(), |item| quoted(&item.name)),
            self.position, optional_number(self.selector),
            error.map_or("null".to_owned(), quoted),
        ));
        if error.is_some() {
            fields.pop();
            if let Some(observed) = self.values.get("observed_temp_bytes") {
                fields.push_str(&format!(",\"observed_temp_bytes\":{observed}"));
            }
            fields.push_str(&format!(",\"failure_phase\":{}}}", quoted(self.failure_phase)));
        }
        fields.push('\n');
        Ok(fields)
    }
}

fn quoted(value: &str) -> String {
    let mut result = String::from("\"");
    for character in value.chars() {
        match character {
            '"' => result.push_str("\\\""),
            '\\' => result.push_str("\\\\"),
            '\n' => result.push_str("\\n"),
            '\r' => result.push_str("\\r"),
            '\t' => result.push_str("\\t"),
            '\0'..='\u{001f}' => result.push_str(&format!("\\u{:04x}", character as u32)),
            _ => result.push(character),
        }
    }
    result.push('"');
    result
}

fn optional_number(value: Option<u64>) -> String {
    value.map_or("null".to_owned(), |number| number.to_string())
}

struct SelectionLimits {
    window: [usize; 3],
    capacity: usize,
    cache: std::ops::RangeInclusive<u64>,
    launch_host: std::ops::RangeInclusive<u64>,
    initial_host: std::ops::RangeInclusive<u64>,
    live_host: std::ops::RangeInclusive<u64>,
    device: std::ops::RangeInclusive<u64>,
    live_device: std::ops::RangeInclusive<u64>,
}

impl SelectionLimits {
    fn parse(value: &str) -> Outcome<Self> {
        let values: Vec<u64> = value.split(':').map(str::parse).collect::<Result<_, _>>()?;
        let [rows, flights, workers, capacity, cache_lo, cache_hi, launch_lo, launch_hi, initial_lo,
             initial_hi, live_lo, live_hi, device_lo, device_hi, live_device_lo, live_device_hi] = values[..]
            else { return Err("invalid selector calibration limits".into()); };
        if [rows, flights, workers, capacity].contains(&0)
            || cache_lo > cache_hi || launch_lo > launch_hi || initial_lo > initial_hi
            || live_lo > live_hi || device_lo > device_hi || live_device_lo > live_device_hi
        {
            return Err("invalid selector calibration limits".into());
        }
        Ok(Self {
            window: [rows.try_into()?, flights.try_into()?, workers.try_into()?],
            capacity: capacity.try_into()?, cache: cache_lo..=cache_hi, launch_host: launch_lo..=launch_hi,
            initial_host: initial_lo..=initial_hi, live_host: live_lo..=live_hi, device: device_lo..=device_hi,
            live_device: live_device_lo..=live_device_hi,
        })
    }
}

struct Options {
    mode: String,
    variant: String,
    root: PathBuf,
    repeats: usize,
    temp_bytes: usize,
    bounded_failure_receipt: bool,
    requests: Vec<PathBuf>,
    memory: Option<u64>,
    cache_entries: Option<usize>,
    workers: Option<usize>,
    block: Option<usize>,
    in_flight: Option<usize>,
    cancel: Option<PathBuf>,
    pipeline: bool,
    layout: Option<String>,
    device_bytes: Option<usize>,
    ordinal: Option<i32>,
    selection: Option<Box<SelectionLimits>>,
}

impl Options {
    fn parse(mut args: impl Iterator<Item = OsString>) -> Outcome<Self> {
        let usage = "selector cpu|auto|require-device full|reuse|bounded|reuse-bounded|segment-full|segmented RUN_DIR REPEATS TEMP_BYTES [--memory-bytes BYTES] [--cache-entries N] REQUESTS [REQUESTS...]";
        let string = |value: Option<OsString>| value.and_then(|arg| arg.into_string().ok()).ok_or(usage);
        let mode = string(args.next())?;
        let variant = string(args.next())?;
        let root = args.next().ok_or(usage)?.into();
        let repeats = string(args.next())?.parse()?;
        let temp_bytes = string(args.next())?.parse()?;
        let mut memory = None;
        let mut cache_entries = None;
        let (mut workers, mut block, mut in_flight, mut cancel) = (None, None, None, None);
        let mut pipeline = false;
        let mut bounded_failure_receipt = false;
        let mut selection = None;
        let (mut layout, mut ordinal, mut device_bytes) = (None, None, None);
        let mut requests = Vec::new();
        while let Some(argument) = args.next() {
            match argument.to_str() {
                Some("--memory-bytes") if memory.is_none() => memory = Some(string(args.next())?.parse()?),
                Some("--cache-entries") if cache_entries.is_none() => {
                    cache_entries = Some(string(args.next())?.parse()?);
                }
                Some("--workers") if workers.is_none() => workers = Some(string(args.next())?.parse()?),
                Some("--block-rows") if block.is_none() => block = Some(string(args.next())?.parse()?),
                Some("--in-flight") if in_flight.is_none() => in_flight = Some(string(args.next())?.parse()?),
                Some("--cancel-file") if cancel.is_none() => cancel = Some(args.next().ok_or(usage)?.into()),
                Some("--layout") if layout.is_none() => layout = Some(string(args.next())?),
                Some("--device-bytes") if device_bytes.is_none() => device_bytes = Some(string(args.next())?.parse()?),
                Some("--device-ordinal") if ordinal.is_none() => ordinal = Some(string(args.next())?.parse()?),
                Some("--pipeline") if !pipeline => pipeline = true,
                Some("--bounded-failure-receipt") if !bounded_failure_receipt => bounded_failure_receipt = true,
                Some("--selection-limits") if selection.is_none() => {
                    selection = Some(Box::new(SelectionLimits::parse(&string(args.next())?)?));
                }
                Some(arg) if arg.starts_with("--") => return Err(usage.into()),
                _ => requests.push(PathBuf::from(argument)),
            }
        }
        if !matches!(mode.as_str(), "cpu" | "auto" | "require-device")
            || !matches!(variant.as_str(), "full" | "reuse" | "bounded" | "reuse-bounded" | "segment-full" | "segmented" | "reuse-segmented")
            || [workers, block, in_flight].contains(&Some(0))
            || repeats == 0 || temp_bytes == 0 || requests.is_empty()
        {
            return Err(usage.into());
        }
        Ok(Self { mode, variant, root, repeats, temp_bytes, bounded_failure_receipt, requests, memory, cache_entries,
                  workers, block, in_flight, cancel, pipeline, layout, ordinal, device_bytes, selection })
    }

    fn trace_schedule(&self) -> bool {
        self.layout.is_some() || self.workers.is_some() || self.pipeline || self.in_flight.is_some() || self.block.is_some()
    }

    fn sample_threads(&self) -> bool {
        !cfg!(windows) || self.mode == "require-device" || self.trace_schedule()
    }

    fn check_cancel(&self) -> Outcome<()> {
        if let Some(path) = &self.cancel {
            if path.try_exists()? { return Err("selector run cancelled".into()); }
        }
        Ok(())
    }

    fn segment_cut(&self) -> Option<bool> {
        match self.variant.as_str() {
            "segment-full" => Some(false),
            "segmented" | "reuse-segmented" => Some(true),
            _ => None,
        }
    }

    fn image(&self) -> Image { Image::new(self.segment_cut().is_some(), self.layout.is_some()) }

    fn group_cut(&self) -> bool {
        self.segment_cut().is_none() &&
            matches!(self.layout.as_deref(), Some("bounded" | "sorted-bounded" | "combined"))
    }

    fn validate_variant(&self) -> Outcome<()> {
        let device = self.mode == "require-device";
        if !device && (self.layout.is_some() || self.ordinal.is_some() || self.device_bytes.is_some())
            || self.layout.as_deref().is_some_and(|name| !crate::LAYOUTS.contains(&name))
            || self.ordinal.is_some_and(|index| index < 0) {
            return Err("CUDA layout or device option not available for this mode or plan".into());
        }
        if device && TARGETS.is_empty() {
            return Err("selector requires CUDA: no_device_targets".into());
        }
        let variants = if device { CUDA_VARIANTS } else { CPU_VARIANTS };
        if !variants.contains(&self.variant.as_str()) || self.mode == "auto" && self.segment_cut().is_some() {
            return Err("selector variant is not available for the requested execution mode".into());
        }
        Ok(())
    }
}

fn preflight(requests: &Path, spool: &mut File, stats: &mut Stats, budget: usize) -> Outcome<usize> {
    let tick = Instant::now();
    let mut input = BufReader::new(File::open(requests)?);
    let mut line = Vec::with_capacity(64);
    let mut count = 0;
    let mut output = BufWriter::new(&mut *spool);
    loop {
        line.clear();
        if input.by_ref().take(65).read_until(b'\n', &mut line)? == 0 {
            break;
        }
        stats.position = count + 1;
        let selector = if line.len() > 64 {
            None
        } else {
            std::str::from_utf8(&line).ok().and_then(|line| line.trim().parse::<u64>().ok())
        };
        stats.selector = selector;
        let selector = selector.filter(|value| (LOWER..=UPPER).contains(value))
            .ok_or("invalid integer selector or out of the bound range")?;
        count += 1;
        if count > budget / 8 {
            return Err("request spool exceeds the temporary byte budget".into());
        }
        output.write_all(&selector.to_le_bytes())?;
        stats.add("input_spool_bytes", 8);
        stats.peak("temp_peak_bytes", stats.get("input_spool_bytes"));
    }
    output.flush()?;
    drop(output);
    spool.rewind()?;
    stats.add("rows", count);
    stats.time("preflight_ns", tick);
    if count == 0 {
        return Err("empty selector batch".into());
    }
    stats.position = 0;
    stats.selector = None;
    Ok(count)
}

#[derive(Default)]
struct Session {
    device: Option<Device>,
    generation: u64,
    packed: Vec<f64>,
    hard_limit: Option<u64>,
}

fn locate(stats: &mut Stats, first: usize, i: usize, selector: u64) {
    stats.position = first + i;
    stats.selector = Some(selector);
}

fn collect<const N: usize>(
    rows: &mut [[f64; N]], selectors: &[u64], targets: &[usize], first: usize, capacity: usize,
    generation: u64, result: (u64, &[f64]), stats: &mut Stats, cut: Option<bool>, diagnose: impl Fn(u64),
) -> Outcome<()> {
    let (received, data) = result;
    let width = targets.len() + 1 + if cut.is_some() { 2 } else { 0 };
    if received != generation || data.len() != capacity * width || rows.len() != selectors.len()
        || rows.len() > capacity
    {
        return Err("incomplete or stale CUDA execution".into());
    }
    let (mut periods, mut slots) = (0, 0);
    for (i, (row, &selector)) in rows.iter_mut().zip(selectors).enumerate() {
        locate(stats, first, i, selector);
        let lane = &data[i * width..(i + 1) * width];
        let flag = lane[targets.len()];
        if !flag.is_finite() {
            return Err("missing or stale CUDA lane status".into());
        }
        if flag != 0.0 {
            diagnose(selector);
            return Err("CUDA selector calculation failed".into());
        }
        for (&target, &value) in targets.iter().zip(lane) {
            row[target] = value;
        }
        finite(row)?;
        if let Some(enabled) = cut {
            let omitted = lane[targets.len() + 1];
            let skipped = lane[targets.len() + 2];
            if !(0.0..=SEGMENT_PERIODS as f64).contains(&omitted) || omitted.fract() != 0.0
                || !(2.0 * omitted..=SEGMENT_SLOTS as f64).contains(&skipped) || skipped.fract() != 0.0
                || (omitted == 0.0 && skipped != 0.0) || (!enabled && omitted != 0.0)
            {
                return Err("invalid CUDA segment work counters".into());
            }
            periods += omitted as usize;
            slots += skipped as usize;
        }
    }
    if cut.is_some() {
        stats.segment_work(rows.len(), periods, slots, true);
    }
    Ok(())
}

fn finite<const N: usize>(row: &[f64; N]) -> Outcome<()> {
    if row.iter().any(|value| !value.is_finite()) {
        return Err("non-finite or unwritten selector output".into());
    }
    Ok(())
}

impl Session {
    fn rows(optimization: &Optimization, selectors: &[u64], first: usize,
            rows: &mut Vec<Row>, stats: &mut Stats, cut: Option<bool>) -> Outcome<()> {
        let (mut periods, mut slots) = (0, 0);
        for (i, &selector) in selectors.iter().enumerate() {
            locate(stats, first, i, selector);
            let row = if let Some(enabled) = cut {
                let (row, omitted, skipped) = calculate_segmented(selector, enabled, Some(optimization));
                periods += omitted;
                slots += skipped;
                row
            } else { optimization.cpu(selector) };
            finite(&row)?;
            rows.push(row);
        }
        if cut.is_some() { stats.segment_work(rows.len(), periods, slots, false); }
        Ok(())
    }
}

#[cfg(windows)]
fn refresh_publication_limit(stats: &mut Stats, options: &Options) -> Outcome<bool> {
    if options.memory.is_none() { return Ok(false); }
    let Some(previous) = stats.hard_limit else {
        stats.observation_missing = true;
        return Err("missing windows_job_hard_limit at publication".into());
    };
    // Reuse the window's Job and working set checks, without admitting another window.
    let sample = platform::snapshot(stats, options)?;
    let decision = resource_budget::decide(&sample, options.memory, 0, 0, 0);
    if decision.reason != "admitted" {
        stats.observation_missing = decision.reason == "measurement_unavailable";
        return Err(format!("selector memory budget rejected at publication: {}", decision.json).into());
    }
    Ok(stats.hard_limit != Some(previous))
}

struct WorkingSet {
    workspace: usize,
    row_bytes: usize,
    capacity_limit: usize,
    budget: resource_budget::Budget,
}

impl WorkingSet {
    fn admit(options: &Options, snapshot: &resource_budget::Snapshot) -> Self {
        let device = options.mode == "require-device";
        let image = options.image();
        let workspace = 64 * 1024 + if device { image.fixed() * 2 } else { 0 };
        let row_bytes = pipeline::row_bytes(device, image);
        let cache = Optimization::required_cache_bytes(&options.variant, options.cache_entries);
        let fixed = workspace.saturating_add(cache);
        let budget = resource_budget::decide(snapshot, options.memory, 0, fixed.saturating_add(row_bytes) as u64, 0);
        let capacity_limit = (budget.additional_bytes.saturating_sub(fixed as u64) / row_bytes as u64)
            .min(TILE as u64) as usize;
        Self { workspace, row_bytes, capacity_limit, budget }
    }

    fn capacity(limit: usize, count: usize, device: bool) -> usize {
        let limited = count.min(limit);
        if device {
            let rounded = limited.next_power_of_two();
            if rounded > limit { rounded / 2 } else { rounded }
        } else { limited }
    }
}

pub fn device_budget_json(free: usize, effective: usize, required: usize) -> String {
    format!(r#"{{"available_bytes":{free},"effective_bytes":{effective},"required_bytes":{required}}}"#)
}

fn selection_preflight(options: Options, count: usize) -> Outcome<()> {
    options.validate_variant()?;
    if count == 0 { return Err("empty selector batch".into()); }
    let mut stats = Stats::default();
    let snapshot = platform::snapshot(&mut stats, &options)?;
    let working = WorkingSet::admit(&options, &snapshot);
    let resources = platform::resources(false);
    let cpus = if resources.hidden_job { 1 } else { resources.parallelism.unwrap_or(1) };
    let mut status = working.budget.reason;
    let (mut device, mut device_budget, mut initial, mut schedule_budget, mut config, mut error) =
        ("null".to_owned(), "null".to_owned(), "null".to_owned(), "null".to_owned(),
         "null".to_owned(), "null".to_owned());
    let mut capacity = 0;
    let mut device_verification = "null".to_owned();
    if status == "admitted" {
        let wants_device = options.mode == "require-device";
        capacity = WorkingSet::capacity(working.capacity_limit, count, wants_device);
        if wants_device {
            match Device::open(options.image(), options.ordinal.unwrap_or(0)) {
                Ok(opened) => {
                    device = quoted(opened.identity());
                    device_verification = opened.verification_identity().as_deref()
                        .map_or("null".to_owned(), quoted);
                    let (selected, free, effective, required) =
                        opened.admit(capacity, options.device_bytes, &mut stats)?;
                    capacity = selected;
                    device_budget = device_budget_json(free, effective, required);
                    if capacity == 0 { status = "device_budget"; }
                }
                Err(problem) => {
                    status = "device_unavailable";
                    error = quoted(&problem.to_string());
                }
            }
        }
        if status == "admitted" {
            let mut admission = pipeline::admit(&options, snapshot, wants_device, count, capacity,
                                                 working.workspace, working.row_bytes, cpus);
            if let Some(mut schedule) = admission.schedule.take() {
                admission.scopes(&options, &mut schedule)?;
                initial = schedule.window_json();
                config = quoted(&schedule.config(capacity));
            }
            status = admission.budget.reason;
            schedule_budget = admission.budget.json;
        }
    }
    let (temp_upper, receipt_upper) = pipeline::temp_upper(&options, count, cpus, working.budget.json.len());
    println!(
        concat!(r#"{{"schema_version":"step5.selector_preflight.v1","native_contract_sha256":"{}","#,
                r#""reason":"{}","resource_budget":{},"initial_budget":{},"initial_config":{},"config":{},"#,
                r#""capacity":{},"device":{},"device_budget":{},"temp_upper_bytes":{},"receipt_upper_bytes":{},"effective_cpus":{},"#,
                r#""cpu_affinity":{},"device_verification":{},"active_kernel_sha256":{},"error":{}}}"#),
        crate::NATIVE_CONTRACT, status, working.budget.json, schedule_budget, initial, config, capacity,
        device, device_budget, temp_upper, receipt_upper, cpus,
        resources.affinity.as_deref().map_or("null".to_owned(), quoted), device_verification,
        if options.mode == "require-device" { quoted(options.image().id) } else { "null".to_owned() }, error);
    Ok(())
}

fn run_attempt(
    session: &mut Session, options: &Options, request: &Path, attempt: &Path, stats: &mut Stats,
) -> Outcome<()> {
    let started = Instant::now();
    stats.failure_phase = "preflight";
    options.validate_variant()?;
    #[cfg(selector_math_build)]
    crate::selector_math::start(&options.mode)?;
    options.check_cancel()?;
    let requires_device = options.mode == "require-device";
    let image = options.image();
    stats.hard_limit = session.hard_limit;
    let snapshot = platform::snapshot(stats, options)?;
    let working = WorkingSet::admit(options, &snapshot);
    stats.budget = Some(working.budget.json);
    if working.budget.reason != "admitted" {
        stats.observation_missing = working.budget.reason == "measurement_unavailable";
        return Err(format!("selector memory budget rejected native working set: {}", working.budget.reason).into());
    }
    if let Some(selection) = &options.selection {
        if !selection.launch_host.contains(&working.budget.effective_bytes) {
            stats.failure_phase = "selection_preflight";
            return Err("selector launch resource snapshot is outside the selected calibration".into());
        }
    }
    if let Some(memory) = options.memory {
        if session.hard_limit.is_none() {
            #[cfg(windows)]
            platform::check_working_set(stats, options)?;
            session.hard_limit = Some(platform::enforce(memory, &snapshot)
                .map_err(|error| format!("could not enforce selector memory budget: {error}"))?);
            stats.hard_limit = session.hard_limit;
            #[cfg(windows)]
            platform::check_working_set(stats, options)?;
        }
    }
    let staging = attempt.join("unverified");
    fs::create_dir(&staging)?;
    let spool_path = staging.join("requests.bin");
    let mut spool = File::options().read(true).write(true).create_new(true).open(&spool_path)?;
    let count = preflight(request, &mut spool, stats, options.temp_bytes)?;
    let capacity = WorkingSet::capacity(working.capacity_limit, count, requires_device);

    let mut output = BufWriter::new(File::create(staging.join("rows.jsonl"))?);
    stats.failure_phase = "device_setup";
    if requires_device && session.device.is_none() {
        let tick = Instant::now();
        let device = Device::open(image, options.ordinal.unwrap_or(0));
        stats.time("initialization_ns", tick);
        session.device = Some(device?);
    }
    let capacity = if let Some(device) = &mut session.device {
        stats.device = Some(Box::new(DeviceObservation {
            name: device.identity().to_owned(), verification: device.verification_identity(), budget: None,
        }));
        let serial_full = options.variant == "full" && !options.trace_schedule() && count >= TILE;
        let limits = options.selection.as_ref().map(|s| (s.device.clone(), s.live_device.clone()));
        device.configure(capacity, options.device_bytes, serial_full, limits, stats)?
    } else { capacity };
    stats.add("capacity", capacity);
    let mut input = BufReader::new(spool);
    stats.failure_phase = "preflight";
    pipeline::process(session, options, &staging, stats, &mut input, &mut output, started,
                      count, capacity, working.workspace, working.row_bytes)?;
    stats.failure_phase = "validation";
    options.check_cancel()?;
    if stats.get("written_rows") != count || (options.mode == "require-device" &&
        (stats.get("device_rows") != count || stats.get("synchronized_round_trips") != stats.get("shards")))
    {
        return Err("incomplete ordered selector result or missing CUDA contribution".into());
    }
    stats.failure_phase = "publication";
    let tick = Instant::now();
    output.flush()?;
    output.get_ref().sync_all()?;
    if output.get_ref().metadata()?.len() != stats.get("output_bytes") as u64 ||
       input.get_ref().metadata()?.len() != stats.get("input_spool_bytes") as u64 {
        return Err("incomplete ordered selector files".into());
    }
    drop(output);
    input.get_ref().sync_all()?;
    drop(input);
    stats.time("stage_sync_ns", tick);
    stats.position = 0;
    stats.selector = None;
    stats.time("api_ns", started);
    #[cfg(windows)]
    refresh_publication_limit(stats, options)?;
    let write_receipt = |stats: &mut Stats| -> Outcome<()> {
        let receipt = stats.receipt(options, None)?;
        // Leave room for the updated peak and OS counters sampled again at publication.
        let staged = stats.get("input_spool_bytes") + stats.get("output_bytes") + stats.get("timeline_bytes");
        let receipt_upper = receipt.len() + 128;
        if receipt_upper > options.temp_bytes - staged {
            return Err("attempt receipt exceeds the temporary byte budget".into());
        }
        stats.peak("temp_peak_bytes", staged + receipt_upper);
        let mut file = File::create(staging.join("stats.json"))?;
        let receipt = stats.receipt(options, None)?;
        if receipt.len() > receipt_upper { return Err("attempt receipt changed size".into()); }
        file.write_all(receipt.as_bytes())?;
        file.sync_all()?;
        drop(file);
        options.check_cancel()
    };
    write_receipt(stats)?;
    #[cfg(windows)]
    if refresh_publication_limit(stats, options)? {
        // The caller changed a still-valid Job while the receipt was on disk.
        // Replace it once. An unstable limit must not publish stale evidence.
        write_receipt(stats)?;
        if refresh_publication_limit(stats, options)? {
            return Err("Windows Job limit changed again during receipt publication".into());
        }
    }
    #[cfg(windows)]
    platform::check_working_set(stats, options)?;
    if let Some(selection) = &options.selection {
        let snapshot = platform::snapshot(stats, options)?;
        let latest = resource_budget::decide(&snapshot, options.memory, 0, 0, 0);
        if latest.reason != "admitted" || !selection.live_host.contains(&latest.effective_bytes) {
            return Err("selector resources left the selected calibration before publication".into());
        }
        if let Some(device) = &session.device {
            device.check_live_resources(stats)?;
        }
    }
    fs::rename(staging, attempt.join("complete"))?;
    Ok(())
}

fn staged_failure_bytes(attempt: &Path) -> io::Result<usize> {
    let staged = attempt.join("unverified");
    let mut files = match fs::read_dir(staged) {
        Ok(files) => files,
        Err(error) if error.kind() == io::ErrorKind::NotFound => return Ok(0),
        Err(error) => return Err(error),
    };
    files.try_fold(0usize, |total, file| {
        let bytes = usize::try_from(file?.metadata()?.len()).map_err(io::Error::other)?;
        Ok(total.saturating_add(bytes))
    })
}

fn experiment(options: Options) -> Outcome<()> {
    fs::create_dir(&options.root)?;
    let mut session = Session::default();
    for (index, request) in options.requests.iter().cycle()
        .take(options.repeats.checked_mul(options.requests.len()).ok_or("too many attempts")?)
        .enumerate()
    {
        let attempt = options.root.join((index + 1).to_string());
        fs::create_dir(&attempt)?;
        let mut stats = Stats::default();
        let started = Instant::now();
        let error = match catch_unwind(AssertUnwindSafe(|| {
            run_attempt(&mut session, &options, request, &attempt, &mut stats)
        })) {
            Ok(Ok(())) => continue,
            Ok(Err(error)) => error.to_string(),
            Err(error) => error.downcast_ref::<String>().map(String::as_str)
                .or_else(|| error.downcast_ref::<&str>().copied()).unwrap_or("numeric selector panicked").to_owned(),
        };
        if options.bounded_failure_receipt {
            if let Ok(observed) = staged_failure_bytes(&attempt) {
                stats.peak("observed_temp_bytes", observed);
            }
        }
        let _ = fs::remove_file(attempt.join("unverified/stats.json"));
        stats.values.insert("api_ns", started.elapsed().as_nanos() as usize);
        let receipt = stats.receipt(&options, Some(&error))?;
        if options.bounded_failure_receipt && staged_failure_bytes(&attempt)
            .map_or(true, |staged| receipt.len() > options.temp_bytes.saturating_sub(staged))
        {
            print!("{receipt}");
        } else {
            fs::write(attempt.join("failure.json"), receipt)?;
        }
        return Err(error.into());
    }
    Ok(())
}

pub fn main() -> ExitCode {
    fn run(mut args: std::iter::Peekable<impl Iterator<Item = OsString>>) -> Outcome<()> {
        if args.peek().is_some_and(|arg| arg == "--selection-preflight") {
            args.next();
            let count = args.next().and_then(|arg| arg.to_str()?.parse().ok())
                .ok_or("selection preflight requires the validated request count")?;
            return selection_preflight(Options::parse(args)?, count);
        }
        experiment(Options::parse(args)?)
    }
    match run(std::env::args_os().skip(1).peekable()) {
        Ok(()) => ExitCode::SUCCESS,
        Err(error) => {
            eprintln!("selector: {error}");
            ExitCode::FAILURE
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn collect_checks_transport_and_valid_lanes() {
        for (ticket, data, message) in [
            (1, vec![1.0], "incomplete or stale"),
            (0, vec![1.0, 0.0, 0.0, 0.0], "incomplete or stale"),
            (1, vec![1.0, f64::NAN, 0.0, 0.0], "missing or stale"),
            (1, vec![f64::NAN, 0.0, 0.0, 0.0], "non-finite"),
        ] {
            let error = collect(&mut [[0.0; 2]], &[1], &[1], 7, 2, 1,
                                (ticket, &data), &mut Stats::default(), None, |_| ()).unwrap_err();
            assert!(error.to_string().contains(message));
        }
        let mut rows = [[0.0; 2]];
        let result = (1, [7.0, 0.0, f64::NAN, f64::NAN]);
        collect(&mut rows, &[1], &[1], 7, 2, 1, (result.0, &result.1), &mut Stats::default(), None, |_| ())
            .unwrap();
        assert_eq!(rows[0][1], 7.0);
        let error = collect(&mut rows, &[1], &[1], 7, 1, 1, (1, &[7.0, 1.0]), &mut Stats::default(), None, |_| ())
            .unwrap_err();
        assert!(error.to_string().contains("CUDA selector calculation failed"));
    }
}
