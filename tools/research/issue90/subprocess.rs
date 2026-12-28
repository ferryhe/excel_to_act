use serde_json::{json, Value as JsonValue};
use std::io::{self, BufRead, Write};
use std::sync::mpsc;
use std::time::Instant;

fn numeric(value: &JsonValue) -> Result<Value, String> {
    value.as_f64().map(Number).ok_or_else(|| "Expected a finite numeric input".into())
}

fn bind(request: &JsonValue, table: &[JsonValue]) -> Result<Vec<Value>, String> {
    let scalars = request[1].as_array().filter(|values| values.len() == 5).ok_or("Missing scalars")?;
    let index = request[2].as_u64().ok_or("Missing index into rate table")?;
    let vectors = table.get(index as usize).and_then(JsonValue::as_array)
        .filter(|vectors| vectors.len() == 3).ok_or("Missing three rate vectors")?;
    let mut raw = Vec::with_capacity(5 + 3 * PERIODS);
    for scalar in scalars {
        raw.push(numeric(scalar)?);
    }
    for vector in vectors {
        let rates = vector.as_array().filter(|values| values.len() == PERIODS)
            .ok_or("Rate vector differs from the period count")?;
        for rate in rates {
            raw.push(numeric(rate)?);
        }
    }
    Ok(raw)
}

struct Chunk {
    rows: Vec<JsonValue>,
    measurement: WorkerMeasurement,
}

struct WorkerMeasurement {
    cases: usize,
    worker: String,
    bind_seconds: f64,
    compute_seconds: f64,
    result_pack_seconds: f64,
    chunk_seconds: f64,
}

// As in #88, each worker binds, evaluates and packs its own rows in request order.
fn chunk(requests: &[JsonValue], table: &[JsonValue]) -> Result<Chunk, String> {
    let start = Instant::now();
    let mut rows = Vec::with_capacity(requests.len());
    let (mut binding, mut compute, mut packing) = (0.0, 0.0, 0.0);
    for request in requests {
        let case = request[0].as_str().ok_or("Missing case ID")?;
        let timer = Instant::now();
        let raw = bind(request, table)?;
        binding += timer.elapsed().as_secs_f64();
        let timer = Instant::now();
        let result = evaluate(&raw);
        compute += timer.elapsed().as_secs_f64();
        let timer = Instant::now();
        let targets: Vec<_> = TARGETS.iter().zip(result).map(|(key, val)| (key, match val {
            Blank => JsonValue::Null,
            Boolean(value) => json!(value),
            Number(value) => json!(value),
            Error(code) => json!({"excel_error": code}),
        })).collect();
        rows.push(json!({"case_id": case, "targets": targets}));
        packing += timer.elapsed().as_secs_f64();
    }
    Ok(Chunk { rows, measurement: WorkerMeasurement {
        cases: requests.len(), worker: format!("{:?}", std::thread::current().id()),
        bind_seconds: binding, compute_seconds: compute, result_pack_seconds: packing,
        chunk_seconds: start.elapsed().as_secs_f64(),
    } })
}

fn encode(value: &JsonValue) -> Result<Vec<u8>, String> {
    let mut payload = serde_json::to_vec(value).map_err(|e| e.to_string())?;
    payload.push(b'\n');
    Ok(payload)
}

fn send(output: &mut impl Write, payload: &[u8]) -> Result<(), String> {
    output.write_all(payload).and_then(|_| output.flush()).map_err(|e| e.to_string())
}

struct Measurement {
    count: usize,
    chunks: Vec<WorkerMeasurement>,
    parallel_seconds: f64,
    result_merge_seconds: f64,
    result_encode_seconds: f64,
    result_wire_seconds: f64,
}

impl Measurement {
    fn json(self) -> JsonValue {
        let partitions: Vec<_> = self.chunks.iter().map(|part| part.cases).collect();
        let bind_seconds = self.chunks.iter().map(|part| part.bind_seconds).fold(0.0, f64::max);
        let result_pack_seconds = self.chunks.iter().map(|part| part.result_pack_seconds).fold(0.0, f64::max);
        let chunks: Vec<_> = self.chunks.into_iter().map(|part| json!({
            "worker": part.worker, "cases": part.cases, "bind_seconds": part.bind_seconds,
            "compute_seconds": part.compute_seconds, "result_pack_seconds": part.result_pack_seconds,
            "chunk_seconds": part.chunk_seconds,
        })).collect();
        json!({"cases": self.count, "periods": self.count * PERIODS, "formula_values": self.count * FORMULAS,
            "request_reuses": 0, "formula_reuses": 0, "worker_pids": [std::process::id()],
            "workers_used": partitions.len(), "partitions": partitions, "chunks": chunks,
            "bind_seconds": bind_seconds, "parallel_seconds": self.parallel_seconds,
            "result_pack_seconds": result_pack_seconds, "result_merge_seconds": self.result_merge_seconds,
            "result_encode_seconds": self.result_encode_seconds, "result_wire_seconds": self.result_wire_seconds})
    }
}

fn batch(requests: &[JsonValue], table: &[JsonValue], workers: usize,
         file_read_seconds: f64, file_parse_seconds: f64) -> Result<(), String> {
    if !(1..=2).contains(&workers) {
        return Err("This benchmark supports one or two workers".into());
    }
    let stdin = io::stdin();
    let stdout = io::stdout();
    let commands = stdin.lock().lines();
    let mut output = stdout.lock();
    std::thread::scope(|scope| {
        let setup = Instant::now();
        let channels: Vec<_> = (0..workers).filter(|_| workers > 1).map(|_| {
            let (go, work) = mpsc::sync_channel::<&[JsonValue]>(0);
            let (reply, done) = mpsc::channel();
            scope.spawn(move || {
                while let Ok(part) = work.recv() {
                    if reply.send(chunk(part, table)).is_err() {
                        break;
                    }
                }
            });
            (go, done)
        }).collect();
        send(&mut output, &encode(&json!({"ready": true, "requests": requests.len(), "rates": table.len(),
            "input_load_seconds": file_read_seconds + file_parse_seconds,
            "file_read_seconds": file_read_seconds, "file_parse_seconds": file_parse_seconds,
            "worker_setup_seconds": setup.elapsed().as_secs_f64()}))?)?;
        let mut offset = 0;
        let mut measures = Vec::new();
        for line in commands {
            let command = line.map_err(|e| e.to_string())?;
            if command == "metrics" {
                let records = std::mem::take(&mut measures).into_iter().map(Measurement::json).collect();
                send(&mut output, &encode(&JsonValue::Array(records))?)?;
                continue;
            }
            let count: usize = command.strip_prefix("run ").and_then(|value| value.parse().ok())
                .filter(|count| *count > 0 && *count <= requests.len() - offset)
                .ok_or("Expected an in-bounds chunk size or metrics")?;
            let parallel_started = Instant::now();
            let part = &requests[offset..offset + count];
            offset = (offset + count) % requests.len();
            let active = workers.min(count);
            let chunks = if active == 1 {
                vec![chunk(part, table)?]
            } else {
                for (i, (go, _)) in channels.iter().enumerate() {
                    go.send(&part[i * count / active..(i + 1) * count / active]).map_err(|e| e.to_string())?;
                }
                channels.iter().map(|(_, done)| done.recv().map_err(|e| e.to_string())?)
                    .collect::<Result<Vec<_>, _>>()?
            };
            let parallel_seconds = parallel_started.elapsed().as_secs_f64();
            let merge_started = Instant::now();
            let mut rows = Vec::with_capacity(count);
            let mut work = Vec::with_capacity(active);
            for part in chunks {
                rows.extend(part.rows);
                work.push(part.measurement);
            }
            let result_merge_seconds = merge_started.elapsed().as_secs_f64();
            let encode_started = Instant::now();
            let payload = encode(&json!({"rows": rows}))?;
            let result_encode_seconds = encode_started.elapsed().as_secs_f64();
            let write_started = Instant::now();
            send(&mut output, &payload)?;
            let result_wire_seconds = write_started.elapsed().as_secs_f64();
            measures.push(Measurement { count, chunks: work, parallel_seconds, result_merge_seconds,
                                        result_encode_seconds, result_wire_seconds });
        }
        Ok(())
    })
}

fn run() -> Result<(), String> {
    let mut args = std::env::args_os().skip(1);
    let path = args.next().ok_or("Expected the compact preload path")?;
    let workers = args.next().and_then(|value| value.to_str().and_then(|value| value.parse().ok()))
        .ok_or("Invalid worker count")?;
    if args.next().is_some() {
        return Err("Unexpected command argument".into());
    }
    let started = Instant::now();
    let contents = std::fs::read(path).map_err(|e| e.to_string())?;
    let file_read_seconds = started.elapsed().as_secs_f64();
    let started = Instant::now();
    let document: JsonValue = serde_json::from_slice(&contents).map_err(|e| e.to_string())?;
    let file_parse_seconds = started.elapsed().as_secs_f64();
    let requests = document["requests"].as_array().filter(|rows| !rows.is_empty()).ok_or("Expected requests")?;
    let table = document["rates"].as_array().filter(|rates| !rates.is_empty()).ok_or("Expected rate table")?;
    batch(requests, table, workers, file_read_seconds, file_parse_seconds)
}

fn main() -> std::process::ExitCode {
    match run() {
        Ok(()) => std::process::ExitCode::SUCCESS,
        Err(error) => {
            eprintln!("{error}");
            std::process::ExitCode::FAILURE
        }
    }
}
