type Coordinate = (usize, usize, usize); // sheet, column, row

#[derive(Clone, Copy)]
struct Rect {
    start: Coordinate,
    shape: (usize, usize),
}

fn rect(start: Coordinate, shape: (usize, usize)) -> Rect {
    Rect { start, shape }
}

fn offset(base: Rect, args: &[Option<Value>]) -> Result<Rect, Value> {
    let (sheet, col, row) = base.start;
    let dimension = |index: usize, default: f64| {
        args.get(index).and_then(Option::as_ref).map_or(Ok(default), |value| {
            #[cfg(/* text */ any())]
            if let Text(text) = value {
                return decimal_text(text).map(f64::trunc).ok_or(Error("#VALUE!"));
            }
            number(slot_value!(*value)).map(f64::trunc)
        })
    };
    let row = row as f64 + dimension(0, 0.0)?;
    let col = col as f64 + dimension(1, 0.0)?;
    let height = dimension(2, base.shape.0 as f64)?;
    let width = dimension(3, base.shape.1 as f64)?;
    if row < 1.0 || col < 1.0 || height < 1.0 || width < 1.0
        || row + height > 1_048_577.0 || col + width > 16_385.0 {
        return Err(Error("#REF!"));
    }
    Ok(rect((sheet, col as usize, row as usize), (height as usize, width as usize)))
}

fn between(left: Result<Rect, Value>, right: Result<Rect, Value>) -> Result<Rect, Value> {
    let (left, right) = (left?, right?);
    let (sheet, col, row) = left.start;
    let (right_sheet, right_col, right_row) = right.start;
    if sheet != right_sheet { return Err(Error("#REF!")); }
    let start_row = row.min(right_row);
    let start_col = col.min(right_col);
    let height = (row + left.shape.0).max(right_row + right.shape.0) - start_row;
    let width = (col + left.shape.1).max(right_col + right.shape.1) - start_col;
    Ok(rect((sheet, start_col, start_row), (height, width)))
}

fn window(reference: Result<Rect, Value>, available: usize, load: impl Fn(Coordinate) -> Result<Value, String>)
    -> Result<Matrix, String> {
    let reference = match reference {
        Ok(reference) => reference,
        Err(error) => return Ok(Matrix::new((1, 1), vec![error])),
    };
    let (sheet, start_col, start_row) = reference.start;
    if reference.shape.0 as u64 * reference.shape.1 as u64 > available as u64 {
        return Err("The OFFSET window exceeds the worksheet coordinates bound in the frozen case.".into());
    }
    let mut values = Vec::new();
    for row in start_row..start_row + reference.shape.0 {
        for col in start_col..start_col + reference.shape.1 {
            values.push(load((sheet, col, row))?);
        }
    }
    Ok(Matrix::new(reference.shape, values))
}

fn dynamic_scalar(reference: Result<Rect, Value>, load: impl FnOnce(Coordinate) -> Result<Value, String>)
    -> Result<Value, String> {
    match reference {
        Ok(reference) if reference.shape == (1, 1) => load(reference.start).map(materialize_scalar),
        Ok(_) => Ok(Error("#VALUE!")),
        Err(error) => Ok(error),
    }
}
