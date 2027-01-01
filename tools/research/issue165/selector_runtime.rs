//! Standalone trial runner. A completed directory is one ordered, unqualified attempt.

use crate::selector_cuda::Device;
use crate::{
    calculate_cpu, calculate_segmented, resource_budget, Optimization, Row, CONSTANTS, CPU_VARIANTS, CUDA_VARIANTS,
    DEVICE_STEPS, FORMULA_STEPS, INPUT_WIDTH, KERNEL_ID, LOWER, MAPPING_ID, PERIOD_GROUP_MEMBERS, PLAN_ID,
    SEGMENT_CONSTANTS, SEGMENT_ID, SEGMENT_KERNEL_ID, SEGMENT_PERIODS, SEGMENT_SLOTS, SEGMENT_WORKSPACE_BYTES,
    SOURCE_ID, TARGETS, TILE, UPPER, WORKSPACE_BYTES,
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
    "writeback_ns", "host_to_device_ns", "device_to_host_ns", "kernel_sync_ns",
    "cuda_event_ns", "device_buffer_reset_ns", "allocation_ns", "calculation_ns",
    "encode_ns", "stage_write_ns", "stage_sync_ns", "api_ns",
];
const COUNTS: &[&str] = &[
    "kernel_count", "synchronized_round_trips", "host_to_device_calls", "host_to_device_bytes",
    "device_to_host_calls", "device_to_host_bytes", "device_buffer_reset_bytes", "device_rows",
    "writeback_rows", "writeback_cells", "reserved_peak_bytes", "shards", "capacity", "padded_rows",
    "rows", "written_rows", "output_bytes", "input_spool_bytes", "temp_peak_bytes",
    "index_reads", "cache_entries", "cache_capacity", "cache_allocation_upper_bytes",
    "formula_preparations", "cache_hits", "processed_group_periods", "omitted_group_periods",
];
const SEGMENT_COUNTS: &[&str] = &[
    "processed_segment_periods", "omitted_segment_periods", "skipped_formula_instructions",
    "retained_formula_instructions", "device_dispatched_formula_instructions",
];

#[derive(Default)]
pub struct Stats {
    values: BTreeMap<&'static str, usize>,
    pub formula_reuses: [usize; 4],
    pub device: Option<String>,
    budget: Option<String>,
    address_space_limit: Option<u64>,
    pub cache_budget: Option<String>,
    position: usize,
    selector: Option<u64>,
}

impl Stats {
    pub fn add(&mut self, name: &'static str, amount: usize) {
        *self.values.entry(name).or_default() += amount;
    }

    pub fn peak(&mut self, name: &'static str, amount: usize) {
        let value = self.values.entry(name).or_default();
        *value = (*value).max(amount);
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

    fn receipt(&self, options: &Options, error: Option<&str>) -> String {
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
        fields.push_str(&format!(",\"address_space_limit_bytes\":{}", optional_number(self.address_space_limit)));
        fields.push_str(&format!(",\"period_group_members_per_row\":{}",
                                 optional_number(PERIOD_GROUP_MEMBERS.map(|count| count as u64))));
        let status = fs::read_to_string("/proc/self/status").unwrap_or_default();
        for (name, field, factor) in [("Threads", "threads", 1_u64), ("VmHWM", "peak_rss_bytes", 1024),
            ("VmPeak", "peak_address_space_bytes", 1024)] {
            let value = status_value(&status, name).and_then(|value| value.split_whitespace().next())
                .and_then(|value| value.parse::<u64>().ok()).map(|value| value * factor);
            fields.push_str(&format!(",\"{field}\":{}", optional_number(value)));
        }
        fields.push_str(&format!(
            ",\"cpu_affinity\":{},\"device\":{},\"position\":{},\"selector\":{},\"error\":{}}}\n",
            status_value(&status, "Cpus_allowed_list").map_or("null".to_owned(), quoted),
            self.device.as_deref().map_or("null".to_owned(), quoted),
            self.position, optional_number(self.selector),
            error.map_or("null".to_owned(), quoted),
        ));
        fields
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

fn status_value<'a>(status: &'a str, name: &str) -> Option<&'a str> {
    status.lines().filter_map(|line| line.split_once(':'))
        .find_map(|(key, value)| (key == name).then(|| value.trim()))
}

fn optional_number(value: Option<u64>) -> String {
    value.map_or("null".to_owned(), |number| number.to_string())
}

struct Options {
    mode: String,
    variant: String,
    root: PathBuf,
    repeats: usize,
    temp_bytes: usize,
    requests: Vec<PathBuf>,
    memory: Option<u64>,
    cache_entries: Option<usize>,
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
        let mut requests = Vec::new();
        while let Some(argument) = args.next() {
            match argument.to_str() {
                Some("--memory-bytes") if memory.is_none() => memory = Some(string(args.next())?.parse()?),
                Some("--cache-entries") if cache_entries.is_none() => {
                    cache_entries = Some(string(args.next())?.parse()?);
                }
                Some(arg) if arg.starts_with("--") => return Err(usage.into()),
                _ => requests.push(PathBuf::from(argument)),
            }
        }
        if !matches!(mode.as_str(), "cpu" | "auto" | "require-device")
            || !matches!(variant.as_str(), "full" | "reuse" | "bounded" | "reuse-bounded" | "segment-full" | "segmented")
            || repeats == 0 || temp_bytes == 0 || requests.is_empty()
        {
            return Err(usage.into());
        }
        Ok(Self { mode, variant, root, repeats, temp_bytes, requests, memory, cache_entries })
    }

    fn segment_cut(&self) -> Option<bool> {
        match self.variant.as_str() {
            "segment-full" => Some(false),
            "segmented" => Some(true),
            _ => None,
        }
    }

    fn validate_variant(&self) -> Outcome<()> {
        let device = self.mode == "require-device";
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

struct Session {
    device: Option<Device>,
    generation: u64,
    packed: Vec<f64>,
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
    fn rows(
        &mut self, optimization: &Optimization, selectors: &[u64], first: usize, capacity: usize,
        rows: &mut Vec<Row>, stats: &mut Stats, cut: Option<bool>,
    ) -> Outcome<()> {
        rows.clear();
        let Some(device) = &mut self.device else {
            let (mut periods, mut slots) = (0, 0);
            for (i, &selector) in selectors.iter().enumerate() {
                locate(stats, first, i, selector);
                let row = if let Some(enabled) = cut {
                    let (row, omitted, skipped) = calculate_segmented(selector, enabled);
                    periods += omitted;
                    slots += skipped;
                    row
                } else {
                    optimization.cpu(selector)
                };
                finite(&row)?;
                rows.push(row);
            }
            if cut.is_some() {
                stats.segment_work(rows.len(), periods, slots, false);
            }
            return Ok(());
        };
        let diagnose = |selector| {
            if cut.is_some() { calculate_segmented(selector, false).0 } else { calculate_cpu(selector) }
        };
        stats.device = Some(device.identity().to_owned());
        let tick = Instant::now();
        let inputs = &mut self.packed;
        inputs.clear();
        inputs.extend_from_slice(if cut.is_some() { SEGMENT_CONSTANTS } else { CONSTANTS });
        inputs.push(selectors.len() as f64);
        if let Some(enabled) = cut {
            inputs.push(if enabled { 1.0 } else { 0.0 });
        }
        let prefix = inputs.len();
        let routed = catch_unwind(AssertUnwindSafe(|| {
            for (i, &selector) in selectors.iter().enumerate() {
                locate(stats, first, i, selector);
                let (row, values) = optimization.route(selector);
                if values.iter().any(|value| !value.is_finite()) {
                    return Err("non-finite CUDA route input");
                }
                rows.push(row);
                inputs.extend(values);
            }
            Ok(())
        }));
        if !matches!(routed, Ok(Ok(()))) {
            // Replay the prefix in CPU order to retain the first active formula error.
            for (i, &selector) in selectors.iter().enumerate().take(rows.len() + 1) {
                locate(stats, first, i, selector);
                finite(&diagnose(selector))?;
            }
            match routed {
                Ok(result) => result?,
                Err(error) => std::panic::resume_unwind(error),
            }
        }
        inputs.resize(prefix + capacity * INPUT_WIDTH, 0.0);
        stats.time("pack_ns", tick);
        locate(stats, first, 0, selectors[0]);
        self.generation = self.generation.checked_add(1).ok_or("CUDA generation overflow")?;
        let result = device.execute(
            inputs, capacity, selectors.len(), self.generation, stats,
        )?;
        let tick = Instant::now();
        collect(rows, selectors, TARGETS, first, capacity, self.generation, result, stats, cut,
                |selector| { let _ = diagnose(selector); })?;
        stats.time("writeback_ns", tick);
        stats.add("device_rows", selectors.len());
        stats.add("writeback_rows", selectors.len());
        stats.add("writeback_cells", selectors.len() * TARGETS.len());
        stats.add("padded_rows", capacity - selectors.len());
        Ok(())
    }
}

fn run_attempt(
    session: &mut Session, options: &Options, request: &Path, attempt: &Path, stats: &mut Stats,
) -> Outcome<()> {
    let started = Instant::now();
    options.validate_variant()?;
    let requires_device = options.mode == "require-device";
    let cut = options.segment_cut();
    let device_workspace = if cut.is_some() {
        SEGMENT_WORKSPACE_BYTES + 8 * (SEGMENT_CONSTANTS.len() + 2)
    } else {
        WORKSPACE_BYTES
    };
    let workspace = 64 * 1024 + if requires_device { device_workspace } else { 0 };
    // Include simultaneous request, row, formatting and upload/download host buffers.
    let row_bytes = 8 + 2 * std::mem::size_of::<Row>() + 64 * std::mem::size_of::<Row>() / 8
        + if requires_device { 16 * (INPUT_WIDTH + TARGETS.len() + 1 + if cut.is_some() { 2 } else { 0 }) }
          else { 0 };
    let snapshot = resource_budget::snapshot();
    let cache_required = Optimization::required_cache_bytes(&options.variant, options.cache_entries);
    let fixed = workspace.saturating_add(cache_required);
    let budget = resource_budget::decide(&snapshot, options.memory, 0, fixed.saturating_add(row_bytes) as u64, 0);
    stats.budget = Some(budget.json);
    if budget.reason != "admitted" {
        return Err(format!("selector memory budget rejected native working set: {}", budget.reason).into());
    }
    if let Some(memory) = options.memory {
        stats.address_space_limit = Some(resource_budget::enforce_address_space(memory)
            .map_err(|error| format!("could not enforce selector memory budget: {error}"))?);
    }
    let capacity_limit = ((budget.additional_bytes - fixed as u64) / row_bytes as u64).min(TILE as u64) as usize;
    let staging = attempt.join("unverified");
    fs::create_dir(&staging)?;
    let spool_path = staging.join("requests.bin");
    let mut spool = File::options().read(true).write(true).create_new(true).open(&spool_path)?;
    let count = preflight(request, &mut spool, stats, options.temp_bytes)?;
    let capacity = if requires_device {
        let rounded = count.min(capacity_limit).next_power_of_two();
        if rounded > capacity_limit { rounded / 2 } else { rounded }
    } else {
        count.min(capacity_limit)
    };
    stats.add("capacity", capacity);
    let pending = (workspace + capacity * row_bytes) as u64;
    let optimized = Optimization::new(&options.variant, &snapshot, options.cache_entries, options.memory, pending)?;
    let mut output = BufWriter::new(File::create(staging.join("rows.jsonl"))?);
    if requires_device && session.device.is_none() {
        let tick = Instant::now();
        let device = Device::open(cut.is_some());
        stats.time("initialization_ns", tick);
        session.device = Some(device?);
    }
    let full_periods = PERIOD_GROUP_MEMBERS.filter(|_| cut.is_none() && !options.variant.ends_with("bounded"));
    let mut input = BufReader::new(spool);
    let mut selectors = Vec::with_capacity(capacity);
    let mut rows = Vec::with_capacity(capacity);
    let mut encoded = Vec::new();
    for start in (0..count).step_by(capacity) {
        selectors.clear();
        let size = capacity.min(count - start);
        for _ in 0..size {
            let mut raw = [0; 8];
            input.read_exact(&mut raw)?;
            selectors.push(u64::from_le_bytes(raw));
        }
        let tick = Instant::now();
        session.rows(&optimized, &selectors, start + 1, capacity, &mut rows, stats, cut)?;
        stats.time("calculation_ns", tick);
        if let Some(periods) = full_periods {
            stats.add("processed_group_periods", rows.len() * periods);
        }
        stats.add("shards", 1);
        let tick = Instant::now();
        encoded.clear();
        for row in &rows {
            writeln!(encoded, "{row:?}")?;
        }
        stats.time("encode_ns", tick);
        let used = stats.get("input_spool_bytes") + stats.get("output_bytes");
        if encoded.len() > options.temp_bytes - used {
            return Err("ordered result exceeds the temporary byte budget".into());
        }
        let tick = Instant::now();
        output.write_all(&encoded)?;
        stats.time("stage_write_ns", tick);
        stats.add("output_bytes", encoded.len());
        stats.peak("temp_peak_bytes", used + encoded.len());
        stats.add("written_rows", rows.len());
    }
    if stats.get("written_rows") != count || (options.mode == "require-device" &&
        (stats.get("device_rows") != count || stats.get("synchronized_round_trips") != stats.get("shards")))
    {
        return Err("incomplete ordered selector result or missing CUDA contribution".into());
    }
    let tick = Instant::now();
    output.flush()?;
    output.get_ref().sync_all()?;
    drop(output);
    input.get_ref().sync_all()?;
    drop(input);
    stats.time("stage_sync_ns", tick);
    optimized.record(stats);
    stats.position = 0;
    stats.selector = None;
    stats.time("api_ns", started);
    let receipt = stats.receipt(options, None);
    // Reserve ten extra decimal digits for the updated peak in the receipt.
    let staged = stats.get("input_spool_bytes") + stats.get("output_bytes");
    let receipt_upper = receipt.len() + 10;
    if receipt_upper > options.temp_bytes - staged {
        return Err("attempt receipt exceeds the temporary byte budget".into());
    }
    stats.peak("temp_peak_bytes", staged + receipt_upper);
    let mut file = File::create(staging.join("stats.json"))?;
    file.write_all(stats.receipt(options, None).as_bytes())?;
    file.sync_all()?;
    drop(file);
    fs::rename(staging, attempt.join("complete"))?;
    Ok(())
}

fn experiment(options: Options) -> Outcome<()> {
    fs::create_dir(&options.root)?;
    let mut session = Session { device: None, generation: 0, packed: Vec::new() };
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
        stats.values.insert("api_ns", started.elapsed().as_nanos() as usize);
        fs::write(attempt.join("failure.json"), stats.receipt(&options, Some(&error)))?;
        return Err(error.into());
    }
    Ok(())
}

pub fn main() -> ExitCode {
    match Options::parse(std::env::args_os().skip(1)).and_then(experiment) {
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
