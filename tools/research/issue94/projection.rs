use pyo3::exceptions::PyValueError;
use pyo3::prelude::*;
use pyo3::types::PyBytes;
use std::{thread, time::Instant};

const WIDTH: usize = 26;
const INPUT: usize = 7;
const MONTHS: usize = 240;
const MORTALITY: usize = 80 * 6;
const LAPSE: usize = 21;

fn f64s(data: &[u8]) -> Vec<f64> {
    data.chunks_exact(8)
        .map(|value| f64::from_le_bytes(value.try_into().unwrap()))
        .collect()
}

struct Assumptions<'a> {
    mortality: &'a [f64],
    lapse: &'a [f64],
    factors: &'a [f64],
    cases: usize,
}

fn project(points: &[f64], output: &mut [f64], a: &Assumptions<'_>) {
    for (point, outputs) in points.chunks_exact(INPUT).zip(output.chunks_exact_mut(a.cases * WIDTH)) {
        let age = point[1] as usize;
        let end = point[2] as usize * 12;
        let count = point[3];
        let insured = point[4];
        let elapsed = point[5] as usize;
        let premium_pp = point[6];
        for (s, values) in outputs.chunks_exact_mut(WIDTH).enumerate() {
            values[0] = point[0];
            let mut in_force = count;
            for month in 0..end.saturating_sub(elapsed).min(MONTHS) {
                let duration = elapsed + month;
                let year = duration / 12;
                let death = in_force * a.mortality[s * MORTALITY + (age + year) * 6 + year.min(5)];
                let lapse = (in_force - death) * a.lapse[s * LAPSE + year];
                let premium = in_force * premium_pp;
                let claim = death * insured;
                let expense = if duration == 0 { count * 300.0 } else { 0.0 }
                    + in_force * a.factors[month];
                let commission = if year == 0 { premium } else { 0.0 };
                let discount = a.factors[MONTHS + month];
                values[1 + month / 12] += premium - claim - expense - commission;
                values[21] += premium * discount;
                values[22] += claim * discount;
                values[23] += expense * discount;
                values[24] += commission * discount;
                in_force = in_force - lapse - death;
            }
            values[25] = values[21] - values[22] - values[23] - values[24];
        }
    }
}

#[pyfunction]
fn build_profile() -> &'static str {
    if cfg!(debug_assertions) { "debug" } else { "release" }
}

type RunResult = (Py<PyBytes>, f64, f64, f64, f64, Vec<String>, u32);

#[pyfunction]
fn run(
    py: Python<'_>,
    points: &[u8],
    mortality: &[u8],
    lapse: &[u8],
    factors: &[u8],
    workers: usize,
    chunk: usize,
) -> PyResult<RunResult> {
    let start = Instant::now();
    let cases = mortality.len() / (MORTALITY * 8);
    let n = points.len() / (INPUT * 8);
    if !(1..=2).contains(&workers) || chunk == 0 || n == 0 || cases == 0
        || points.len() != n * INPUT * 8 || mortality.len() != cases * MORTALITY * 8
        || lapse.len() != cases * LAPSE * 8 || factors.len() != 2 * MONTHS * 8
        || (workers == 2 && n <= chunk)
    {
        return Err(PyValueError::new_err("Invalid cluster buffer or worker dimensions"));
    }
    let points = f64s(points);
    let mortality = f64s(mortality);
    let lapse = f64s(lapse);
    let factors = f64s(factors);
    if points.chunks_exact(INPUT).any(|p| !(20.0..=59.0).contains(&p[1])
        || !(0.0..=20.0).contains(&p[2]) || !(0.0..=240.0).contains(&p[5]))
    {
        return Err(PyValueError::new_err("Invalid cluster point domain"));
    }
    let decode = start.elapsed().as_secs_f64();
    let a = Assumptions { mortality: &mortality, lapse: &lapse, factors: &factors, cases };
    let (output, compute, schedule, ids) = py.allow_threads(|| {
        let start = Instant::now();
        let mut output = vec![0.0; n * cases * WIDTH];
        let mut groups = [Vec::new(), Vec::new()];
        let inputs = points.chunks(chunk * INPUT);
        let outputs = output.chunks_mut(chunk * cases * WIDTH);
        for (i, pair) in inputs.zip(outputs).enumerate() {
            groups[i % workers].push(pair);
        }
        let task = |pieces: Vec<(&[f64], &mut [f64])>| {
            let started = Instant::now();
            for (input, output) in pieces {
                project(input, output, &a);
            }
            (started.elapsed().as_secs_f64(), format!("{:?}", thread::current().id()))
        };
        let [first, second] = groups;
        let mut times = vec![0.0; workers];
        let mut ids = Vec::with_capacity(workers);
        if workers == 2 {
            let (one, two) = thread::scope(|scope| {
                let one = scope.spawn(|| task(first));
                let two = scope.spawn(|| task(second));
                (one.join().unwrap(), two.join().unwrap())
            });
            times[0] = one.0;
            times[1] = two.0;
            ids.extend([one.1, two.1]);
        } else {
            let (duration, id) = task(first);
            times[0] = duration;
            ids.push(id);
        }
        let compute = times.into_iter().fold(0.0, f64::max);
        (output, compute, start.elapsed().as_secs_f64() - compute, ids)
    });
    let start = Instant::now();
    let bytes = PyBytes::new_with(py, output.len() * 8, |bytes| {
        for (dst, value) in bytes.chunks_exact_mut(8).zip(output) {
            dst.copy_from_slice(&value.to_le_bytes());
        }
        Ok(())
    })?;
    Ok((bytes.unbind(), decode, compute, schedule, start.elapsed().as_secs_f64(), ids, std::process::id()))
}

#[pymodule]
fn _issue94_rust(module: &Bound<'_, PyModule>) -> PyResult<()> {
    module.add_function(wrap_pyfunction!(build_profile, module)?)?;
    module.add_function(wrap_pyfunction!(run, module)?)?;
    Ok(())
}
