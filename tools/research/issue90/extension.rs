include!("parallel.rs");

use pyo3::exceptions::PyValueError;
use pyo3::prelude::*;
use pyo3::types::{PyDict, PyFloat, PyInt, PyList};
use std::collections::HashSet;

fn required<'py>(mapping: &Bound<'py, PyDict>, key: &str) -> PyResult<Bound<'py, PyAny>> {
    mapping.get_item(key)?.ok_or_else(|| PyValueError::new_err(format!("Missing {key}")))
}

fn number_input(value: &Bound<'_, PyAny>, name: &str) -> PyResult<f64> {
    if !value.is_exact_instance_of::<PyFloat>() && !value.is_exact_instance_of::<PyInt>() {
        return Err(PyValueError::new_err(format!("{name} must be numeric")));
    }
    if (name == "age" || name == "term") && !value.is_exact_instance_of::<PyInt>() {
        return Err(PyValueError::new_err(format!("{name} must be an integer")));
    }
    let value: f64 = value.extract().map_err(|_| PyValueError::new_err(format!("{name} is out of range")))?;
    if !value.is_finite() {
        return Err(PyValueError::new_err(format!("{name} must be finite")));
    }
    if name == "term" && !(1.0..=PERIODS as f64).contains(&value) {
        return Err(PyValueError::new_err("term must be a whole number from 1 through 120"));
    }
    Ok(value)
}

fn bind(requests: &Bound<'_, PyList>) -> PyResult<Vec<Job>> {
    let mut ids = HashSet::new();
    // Frozen rate sets share axes. Check each live axis object once within this call.
    let mut checked_axes = HashSet::new();
    let mut jobs = Vec::with_capacity(requests.len());
    let invalid = || PyValueError::new_err("Expected a #71 request with case_id, inputs and empty external_data");
    for request in requests {
        let row = request.downcast_exact::<PyDict>().map_err(|_| invalid())?;
        let case = required(row, "case_id")?.extract::<String>().map_err(|_| invalid())?;
        let inputs = required(row, "inputs")?;
        let inputs = inputs.downcast_exact::<PyDict>().map_err(|_| invalid())?;
        let external = required(row, "external_data")?;
        let external = external.downcast_exact::<PyDict>().map_err(|_| invalid())?;
        if row.len() != 3 || inputs.len() != INPUTS.len() || !external.is_empty() ||
                case.trim().is_empty() || !ids.insert(case.clone()) {
            return Err(invalid());
        }
        let mut raw = Vec::with_capacity(5 + 3 * PERIODS);
        for (index, name) in INPUTS.iter().enumerate() {
            let invalid_input = || PyValueError::new_err(format!("Invalid values or axes for {name}"));
            let item = required(inputs, name)?;
            let item = item.downcast_exact::<PyDict>().map_err(|_| invalid_input())?;
            let axes = required(item, "axes")?;
            let axes = axes.downcast_exact::<PyList>().map_err(|_| invalid_input())?;
            let values = required(item, "values")?;
            if item.len() != 2 || axes.len() != usize::from(index >= 5) {
                return Err(invalid_input());
            }
            if index < 5 {
                raw.push(Number(number_input(&values, name)?));
            } else {
                if checked_axes.insert(axes.as_ptr() as usize) {
                    let axis = axes.get_item(0)?;
                    let axis = axis.downcast_exact::<PyDict>().map_err(|_| invalid_input())?;
                    let keys = required(axis, "keys")?;
                    let keys = keys.downcast_exact::<PyList>().map_err(|_| invalid_input())?;
                    if axis.len() != 2 || required(axis, "axis_id")?.extract::<String>()? != "period"
                            || keys.len() != PERIODS
                            || keys.iter().enumerate().any(|(i, key)| {
                                !key.is_exact_instance_of::<PyInt>() || key.extract::<usize>().ok() != Some(i + 1)
                            }) {
                        return Err(invalid_input());
                    }
                }
                let rates = values.downcast_exact::<PyList>().map_err(|_| invalid_input())?;
                if rates.len() != PERIODS {
                    return Err(invalid_input());
                }
                for value in rates {
                    raw.push(Number(number_input(&value, name)?));
                }
            }
        }
        jobs.push((case, raw));
    }
    Ok(jobs)
}

#[pyclass(unsendable)]
struct Batch {
    pool: Pool,
}

#[pymethods]
impl Batch {
    #[new]
    fn new(workers: usize) -> PyResult<Self> {
        Ok(Self { pool: Pool::new(workers).map_err(PyValueError::new_err)? })
    }

    fn run_batch<'py>(
        &mut self, py: Python<'py>, requests: &Bound<'py, PyList>,
    ) -> PyResult<(Bound<'py, PyList>, Bound<'py, PyDict>)> {
        let started = Instant::now();
        let jobs = bind(requests)?;
        let bind_seconds = started.elapsed().as_secs_f64();
        let count = jobs.len();
        let parallel_started = Instant::now();
        let parts = py.allow_threads(|| self.pool.run(jobs)).map_err(PyValueError::new_err)?;
        let parallel_seconds = parallel_started.elapsed().as_secs_f64();
        let packing = Instant::now();
        let work = PyDict::new(py);
        let rows = PyList::empty(py);
        let chunks = PyList::empty(py);
        let partitions: Vec<_> = parts.iter().map(|part| part.rows.len()).collect();
        for part in parts {
            let timing = PyDict::new(py);
            timing.set_item("worker", part.worker)?;
            timing.set_item("compute_seconds", part.compute_seconds)?;
            timing.set_item("chunk_seconds", part.chunk_seconds)?;
            timing.set_item("cases", part.rows.len())?;
            chunks.append(timing)?;
            for (id, values) in part.rows {
                let targets = PyList::empty(py);
                for (name, value) in TARGETS.iter().zip(values) {
                    let bound = match value {
                        Number(value) => value.into_pyobject(py)?.into_any(),
                        Boolean(value) => value.into_pyobject(py)?.to_owned().into_any(),
                        Blank => py.None().into_bound(py),
                        Error(code) => {
                            let mapping = PyDict::new(py);
                            mapping.set_item("excel_error", code)?;
                            mapping.into_any()
                        }
                    };
                    targets.append((*name, bound))?;
                }
                let row = PyDict::new(py);
                row.set_item("case_id", id)?;
                row.set_item("targets", targets)?;
                rows.append(row)?;
            }
        }
        let result_pack_seconds = packing.elapsed().as_secs_f64();
        work.set_item("cases", count)?;
        work.set_item("periods", count * PERIODS)?;
        work.set_item("formula_values", count * FORMULAS)?;
        work.set_item("formula_reuses", 0)?;
        work.set_item("request_reuses", 0)?;
        work.set_item("worker_pids", [std::process::id()])?;
        work.set_item("workers_used", partitions.len())?;
        work.set_item("partitions", partitions)?;
        work.set_item("chunks", chunks)?;
        work.set_item("bind_seconds", bind_seconds)?;
        work.set_item("parallel_seconds", parallel_seconds)?;
        work.set_item("result_pack_seconds", result_pack_seconds)?;
        Ok((rows, work))
    }
}

#[pymodule]
fn _issue90_rust(module: &Bound<'_, PyModule>) -> PyResult<()> {
    module.add_class::<Batch>()?;
    module.add("release", !cfg!(debug_assertions))?;
    Ok(())
}
