use serde_json::{json, Value as JsonValue};
use std::io::{self, BufRead, Write};
use std::sync::mpsc;
use std::time::Instant;

#[cfg(windows)]
fn working_set_bytes() -> io::Result<usize> {
    #[repr(C)]
    #[derive(Default)]
    struct Counters {
        size: u32,
        page_faults: u32,
        peak_working_set: usize,
        working_set: usize,
        pool_quotas: [usize; 4],
        pagefile_usage: [usize; 2],
    }
    #[link(name = "kernel32")]
    extern "system" {
        fn GetCurrentProcess() -> isize;
        fn K32GetProcessMemoryInfo(process: isize, counters: *mut Counters, size: u32) -> i32;
    }
    let size = std::mem::size_of::<Counters>() as u32;
    let mut counters = Counters { size, ..Default::default() };
    // A current-process pseudo-handle and a correctly sized Windows counter struct need no cleanup.
    let ok = unsafe { K32GetProcessMemoryInfo(GetCurrentProcess(), &mut counters, size) };
    if ok == 0 { return Err(io::Error::last_os_error()); }
    Ok(counters.working_set)
}

#[cfg(target_os = "linux")]
fn working_set_bytes() -> io::Result<usize> {
    std::fs::read_to_string("/proc/self/status")?.lines()
        .find_map(|line| line.strip_prefix("VmRSS:"))
        .and_then(|field| field.split_whitespace().next())
        .and_then(|kilobytes| kilobytes.parse::<usize>().ok()).map(|kb| kb * 1024)
        .ok_or_else(|| io::Error::other("Process resident size is unavailable"))
}

fn numeric(value: &JsonValue) -> Result<Value, String> {
    value.as_f64().map(Number).ok_or_else(|| "Expected a finite numeric input".into())
}

fn bind(row: &JsonValue) -> Result<Vec<Value>, String> {
    let inputs = &row["inputs"];
    let mut raw = Vec::with_capacity(5 + 3 * PERIODS);
    for (index, key) in INPUTS.iter().enumerate() {
        let values = &inputs[key]["values"];
        if index < 5 {
            raw.push(numeric(values)?);
        } else {
            let rates = values.as_array().filter(|values| values.len() == PERIODS)
                .ok_or_else(|| format!("{key} must have {PERIODS} rates"))?;
            for rate in rates { raw.push(numeric(rate)?); }
        }
    }
    Ok(raw)
}

struct Chunk {
    rows: Vec<JsonValue>,
    compute: f64,
    bind: f64,
    elapsed: f64,
    worker: String,
}

fn chunk(requests: &[JsonValue]) -> Result<Chunk, String> {
    let start = Instant::now();
    let mut rows = Vec::with_capacity(requests.len());
    let (mut binding, mut compute) = (0.0, 0.0);
    for request in requests {
        let case = request["case_id"].as_str().ok_or("Missing case ID")?;
        let timer = Instant::now();
        let raw = bind(request)?;
        binding += timer.elapsed().as_secs_f64();
        let timer = Instant::now();
        let result = evaluate(&raw);
        compute += timer.elapsed().as_secs_f64();
        let targets: Vec<_> = TARGETS.iter().zip(result).map(|(key, val)| (key, match val {
            Blank => JsonValue::Null,
            Boolean(value) => json!(value),
            Number(value) => json!(value),
            Error(code) => json!({"excel_error": code}),
        })).collect();
        rows.push(json!({"case_id": case, "targets": targets}));
    }
    Ok(Chunk { rows, compute, bind: binding, elapsed: start.elapsed().as_secs_f64(),
               worker: format!("{:?}", std::thread::current().id()) })
}

fn batch(requests: &[JsonValue], workers: usize, workload: &str, input_load: f64,
         cold_wire_rss: bool) -> Result<(), String> {
    let process_start = Instant::now();
    let count = workers.min(requests.len());
    if count == 0 { return Err("At least one request and worker are required".into()); }
    let partitions: Vec<_> = (0..count).map(|i| {
        &requests[i * requests.len() / count..(i + 1) * requests.len() / count]
    }).collect();
    let stdin = io::stdin();
    let mut stdout = io::stdout().lock();
    let mut commands = stdin.lock().lines();
    std::thread::scope(|scope| {
        let start = Instant::now();
        let channels: Vec<_> = partitions.iter().filter(|_| count > 1).map(|part| {
            let (go, work) = mpsc::sync_channel(0);
            let (reply, done) = mpsc::channel();
            scope.spawn(move || {
                while work.recv().is_ok() && reply.send(chunk(part)).is_ok() {}
            });
            (go, done)
        }).collect();
        let worker_setup = start.elapsed().as_secs_f64();
        let mut index = 0;
        loop {
            let start = Instant::now();
            let chunks = if count == 1 {
                vec![chunk(partitions[0])?]
            } else {
                for (go, _) in &channels { go.send(()).map_err(|e| e.to_string())?; }
                channels.iter().map(|(_, done)| done.recv().map_err(|e| e.to_string())?)
                    .collect::<Result<Vec<_>, _>>()?
            };
            let times: Vec<_> = chunks.iter().map(|part| json!({"worker": part.worker,
                "compute_seconds": part.compute, "bind_seconds": part.bind,
                "chunk_seconds": part.elapsed})).collect();
            let probe = Instant::now();
            let rss = working_set_bytes().map_err(|e| e.to_string())?;
            let probe_seconds = probe.elapsed().as_secs_f64();
            let rows: Vec<_> = chunks.into_iter().flat_map(|part| part.rows).collect();
            let api = start.elapsed().as_secs_f64();
            let record = json!({"backend": "rust", "sample": index, "api_seconds": api,
                "workload_sha256": workload, "rows": rows, "fallback": false,
                "host_memory_sample": {"pid": std::process::id(), "bytes": rss,
                    "offset_seconds": probe.duration_since(start).as_secs_f64(), "seconds": probe_seconds},
                "work": {"cases": requests.len(), "periods": requests.len() * PERIODS,
                    "formula_values": requests.len() * FORMULAS, "request_reuses": 0,
                    "formula_reuses": 0, "worker_pids": [std::process::id()],
                    "workers_used": count, "partitions": partitions.iter().map(|p| p.len()).collect::<Vec<_>>(),
                    "chunks": times, "init_seconds": if index == 0 { Some(worker_setup) } else { None },
                    "input_load_seconds": if index == 0 { Some(input_load) } else { None },
                    "process_compute_ready_seconds": if index == 0 { Some(process_start.elapsed().as_secs_f64()) } else { None }}});
            let mut payload = serde_json::to_vec(&record).map_err(|e| e.to_string())?;
            if cold_wire_rss {
                // Leave the line open so the observer cannot receive the full result before this probe.
                let prefix = payload.strip_suffix(b"}").ok_or("Expected a JSON result object")?;
                stdout.write_all(prefix).and_then(|_| stdout.flush()).map_err(|e| e.to_string())?;
                let probe = Instant::now();
                let rss = working_set_bytes().map_err(|e| e.to_string())?;
                let sample = json!({"stage": "result_wire", "pid": std::process::id(), "bytes": rss,
                    "offset_seconds": probe.duration_since(start).as_secs_f64(),
                    "seconds": probe.elapsed().as_secs_f64()});
                writeln!(stdout, ",\"cold_wire_memory_sample\":{sample}}}")
                    .and_then(|_| stdout.flush()).map_err(|e| e.to_string())?;
            } else {
                payload.push(b'\n');
                stdout.write_all(&payload).and_then(|_| stdout.flush()).map_err(|e| e.to_string())?;
            }
            match commands.next().transpose().map_err(|e| e.to_string())?.as_deref() {
                Some("run") if !cold_wire_rss => index += 1,
                Some(_) => return Err("Expected EOF for cold observation or the next retained batch command".into()),
                None => return Ok(()),
            }
        }
    })
}

fn execute() -> Result<(), String> {
    let args: Vec<_> = std::env::args_os().skip(1).collect();
    let cold_wire_rss = args.len() == 4 && args[3] == "--cold-wire-rss";
    if args.len() != 3 && !cold_wire_rss {
        return Err("Usage: excel-to-act-model REQUESTS WORKERS REQUEST_SHA256 [--cold-wire-rss]".into());
    }
    let path = &args[0];
    let workers = args[1].to_str().and_then(|count| count.parse().ok()).ok_or("Invalid worker count")?;
    let workload = args[2].to_str().ok_or("Invalid request fingerprint")?;
    let load_start = Instant::now();
    let contents = std::fs::read(path).map_err(|e| e.to_string())?;
    let document: JsonValue = serde_json::from_slice(&contents).map_err(|e| e.to_string())?;
    let requests = document["requests"].as_array().ok_or("Expected the frozen request array")?;
    batch(requests, workers, workload, load_start.elapsed().as_secs_f64(), cold_wire_rss)
}

fn main() -> std::process::ExitCode {
    match execute() {
        Ok(()) => std::process::ExitCode::SUCCESS,
        Err(error) => { eprintln!("{error}"); std::process::ExitCode::FAILURE }
    }
}
