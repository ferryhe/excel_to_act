#[inline(never)]
fn vlookup(key: Value, invalid_table: Option<Value>, column: (Value, bool), mode: Value, shape: (usize, usize),
           cell: &dyn Fn(usize) -> Result<Value, String>, owner: &str) -> Result<Value, String> {
    let (column, _column_reference) = column;
    for value in [&key, invalid_table.as_ref().unwrap_or(&Blank), &column, &mode] {
        if matches!(value, Error(_)) { return Ok(slot_value!(*value)); }
    }
    let approximate = match mode {
        Blank | Boolean(false) => false,
        Boolean(true) => true,
        Number(flag) => flag != 0.0,
        #[cfg(/* text */ any())]
        Text(flag) if flag.eq_ignore_ascii_case("FALSE") => false,
        #[cfg(/* text */ any())]
        Text(flag) if flag.eq_ignore_ascii_case("TRUE") => true,
        _ => return Ok(Error("#VALUE!")),
    };
    if approximate { return Err(format!("Rust VLOOKUP requires exact mode at {owner}.")); }
    let column = match &column {
        Blank => Some(0),
        #[cfg(/* text */ any())]
        Text(text) if _column_reference && text.is_empty() => None,
        _ => match argument_number(&column) {
            Some(value) => Some(value as usize),
            None => return Ok(Error("#VALUE!")),
        },
    };
    if let Some(table) = invalid_table {
        return Ok(Error(if matches!(table, Blank) || argument_number(&table).is_some() { "#N/A" } else { "#VALUE!" }));
    }
    let (height, width) = shape;
    let matches = lookup_matcher(key);
    for row in 0..height {
        if matches(&cell(row * width)?) {
            let Some(column) = column else { return Ok(Error("#REF!")); };
            if column < 1 { return Ok(Error("#VALUE!")); }
            if column > width { return Ok(Error("#REF!")); }
            return Ok(materialize_scalar(cell(row * width + column - 1)?));
        }
    }
    Ok(Error("#N/A"))
}
