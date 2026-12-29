struct Matrix {
    shape: (usize, usize),
    values: Vec<Value>,
}

impl Matrix {
    fn new(shape: (usize, usize), values: Vec<Value>) -> Self {
        Self { shape, values }
    }

    fn broadcast(&self, row: usize, col: usize) -> Value {
        let (height, width) = self.shape;
        let row = if height == 1 { 0 } else { row };
        let col = if width == 1 { 0 } else { col };
        if row >= height || col >= width { return Error("#N/A"); }
        slot_value!(self.values[row * width + col])
    }
}

fn array_binary(operator: &str, left: Matrix, right: Matrix) -> Matrix {
    fn operand(value: Value) -> Value {
        #[cfg(/* text */ any())]
        if let Text(text) = &value {
            return grouped_decimal_text(text).map_or(Error("#VALUE!"), Number);
        }
        value
    }
    let height = left.shape.0.max(right.shape.0);
    let width = left.shape.1.max(right.shape.1);
    let compare = matches!(operator, "=" | "<>" | "<" | "<=" | ">" | ">=");
    let mut values = Vec::with_capacity(height * width);
    for row in 0..height {
        for col in 0..width {
            if (left.shape.0 != 1 && row >= left.shape.0) || (left.shape.1 != 1 && col >= left.shape.1)
                || (right.shape.0 != 1 && row >= right.shape.0) || (right.shape.1 != 1 && col >= right.shape.1) {
                values.push(Error("#N/A"));
            } else {
                let (a, b) = (left.broadcast(row, col), right.broadcast(row, col));
                values.push(if compare { comparison(operator, a, b) }
                            else { binary(operator, operand(a), operand(b)) });
            }
        }
    }
    Matrix::new((height, width), values)
}

fn spill(matrix: Matrix, shape: (usize, usize)) -> Vec<Value> {
    let (height, width) = shape;
    let mut values = Vec::with_capacity(height * width);
    for row in 0..height {
        for col in 0..width {
            values.push(materialize_scalar(matrix.broadcast(row, col)));
        }
    }
    values
}

fn array_error_handler(mut matrix: Matrix, fallback: impl FnOnce() -> Result<Matrix, String>, only_na: bool)
    -> Result<Matrix, String> {
    let catches = |value: &Value| matches!(value, Error(code) if !only_na || *code == "#N/A");
    if !matrix.values.iter().any(catches) {
        return Ok(matrix);
    }
    let replacement = fallback()?;
    if matrix.shape == (1, 1) {
        return Ok(replacement);
    }
    if replacement.shape != (1, 1) {
        return Err("CSE OFFSET error replacement must be a scalar".into());
    }
    for value in &mut matrix.values {
        if catches(value) {
            *value = slot_value!(replacement.values[0]);
        }
    }
    Ok(matrix)
}

fn maximum(values: &[Value]) -> Value {
    let mut largest: Option<f64> = None;
    for value in values {
        match value {
            Number(value) => largest = Some(largest.map_or(*value, |prior| prior.max(*value))),
            Error(code) => return Error(code),
            _ => (),
        }
    }
    Number(largest.unwrap_or(0.0))
}

fn index_window(
    shape: (usize, usize),
    selectors: &[Value],
) -> Result<(std::ops::Range<usize>, std::ops::Range<usize>), Value> {
    fn position(value: Value) -> Result<usize, Value> {
        #[cfg(/* text */ any())]
        let value = match &value {
            Text(text) => decimal_text(text).map_or(Error("#VALUE!"), Number),
            _ => value,
        };
        let value = number(value)?;
        if value < -2.0_f64.powi(-23) { return Err(Error("#VALUE!")); }
        Ok((value + 2.3853e-7) as usize)
    }
    let (height, width) = shape;
    let row = position(slot_value!(selectors[0]));
    let col = selectors.get(1).map(|value| position(slot_value!(*value)));
    let (row, col) = match (row, col) {
        (Err(error), _) | (_, Some(Err(error))) => return Err(error),
        (Ok(row), Some(Ok(col))) => (row, col),
        (Ok(col), None) if height == 1 && width > 1 => (1, col),
        (Ok(row), None) => (row, 0),
    };
    if row > height || col > width { return Err(Error("#REF!")); }
    let axis = |index, size| if index == 0 { 0..size } else { index - 1..index };
    Ok((axis(row, height), axis(col, width)))
}

fn index_scalar(matrix: Matrix, selectors: &[Value]) -> Value {
    match index_window(matrix.shape, selectors) {
        Ok((rows, cols)) => materialize_scalar(slot_value!(matrix.values[rows.start * matrix.shape.1 + cols.start])),
        Err(error) => error,
    }
}

fn index_array(matrix: Matrix, selectors: &[Value]) -> Matrix {
    let (rows, cols) = match index_window(matrix.shape, selectors) {
        Ok(window) => window,
        Err(error) => return Matrix::new((1, 1), vec![error]),
    };
    let shape = (rows.len(), cols.len());
    let mut values = Vec::with_capacity(shape.0 * shape.1);
    for row in rows {
        values.extend(cols.clone().map(|col| slot_value!(matrix.values[row * matrix.shape.1 + col])));
    }
    Matrix::new(shape, values)
}
