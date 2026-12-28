use std::sync::mpsc;
use std::thread::{self, JoinHandle};
use std::time::Instant;

type Job = (String, Vec<Value>);
type ResultRow = (String, [Value; 6]);

struct Chunk {
    rows: Vec<ResultRow>,
    worker: String,
    compute_seconds: f64,
    chunk_seconds: f64,
}

fn calculate(jobs: Vec<Job>) -> Chunk {
    let started = Instant::now();
    let mut compute_seconds = 0.0;
    let mut rows = Vec::with_capacity(jobs.len());
    for (case, raw) in jobs {
        let clock = Instant::now();
        let result = evaluate(&raw);
        compute_seconds += clock.elapsed().as_secs_f64();
        rows.push((case, result));
    }
    Chunk {
        rows,
        worker: format!("{:?}", thread::current().id()),
        compute_seconds,
        chunk_seconds: started.elapsed().as_secs_f64(),
    }
}

struct Worker {
    work: Option<mpsc::SyncSender<Vec<Job>>>,
    done: mpsc::Receiver<Chunk>,
    thread: Option<JoinHandle<()>>,
}

struct Pool {
    workers: Vec<Worker>,
}

impl Pool {
    fn new(count: usize) -> Result<Self, String> {
        if !(1..=2).contains(&count) {
            return Err("This benchmark supports one or two workers".into());
        }
        let mut workers = Vec::with_capacity(count);
        if count > 1 {
            for _ in 0..count {
                let (send, receive) = mpsc::sync_channel(0);
                let (reply, done) = mpsc::channel();
                let thread = thread::Builder::new().spawn(move || {
                    while let Ok(jobs) = receive.recv() {
                        if reply.send(calculate(jobs)).is_err() {
                            break;
                        }
                    }
                }).map_err(|error| error.to_string())?;
                workers.push(Worker { work: Some(send), done, thread: Some(thread) });
            }
        }
        Ok(Self { workers })
    }

    fn run(&mut self, jobs: Vec<Job>) -> Result<Vec<Chunk>, String> {
        if jobs.is_empty() {
            return Err("At least one request is required".into());
        }
        if self.workers.is_empty() || jobs.len() == 1 {
            return Ok(vec![calculate(jobs)]);
        }
        let count = self.workers.len();
        let length = jobs.len();
        let mut jobs = jobs.into_iter();
        for (i, worker) in self.workers.iter().enumerate() {
            let part = (i + 1) * length / count - i * length / count;
            let sender = worker.work.as_ref().ok_or("A retained worker is closed")?;
            sender.send(jobs.by_ref().take(part).collect()).map_err(|e| e.to_string())?;
        }
        self.workers.iter().map(|worker| worker.done.recv().map_err(|e| e.to_string())).collect()
    }
}

impl Drop for Worker {
    fn drop(&mut self) {
        self.work.take();
        if let Some(thread) = self.thread.take() {
            let _ = thread.join();
        }
    }
}
