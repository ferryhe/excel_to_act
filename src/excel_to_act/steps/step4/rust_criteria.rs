#[cfg(/* text */ any())]
fn criterion_number(text: &str) -> Option<f64> {
    let mut body = text.trim_matches(' ');
    let outer_currency = body.strip_prefix('$')
        .is_some_and(|rest| rest.trim_start_matches(' ').starts_with('('));
    if outer_currency { body = body[1..].trim_start_matches(' '); }
    let accounting = body.starts_with('(') && body.ends_with(')');
    if accounting { body = body[1..body.len() - 1].trim_matches(' '); }
    let mut sign = body.starts_with(['+', '-']).then(|| body.as_bytes()[0]);
    if sign.is_some() { body = body[1..].trim_start_matches(' '); }
    let currency = body.starts_with('$');
    if currency { body = body[1..].trim_start_matches(' '); }
    if currency && sign.is_none() && body.starts_with(['+', '-']) {
        sign = Some(body.as_bytes()[0]);
        body = body[1..].trim_start_matches(' ');
    }
    let percent = body.ends_with('%');
    if percent { body = body[..body.len() - 1].trim_end_matches(' '); }
    if accounting && sign.is_some() || outer_currency && currency || percent && (currency || outer_currency)
        || body.starts_with(['+', '-']) || body.contains('%') || body.contains(char::is_whitespace) {
        return None;
    }
    let unsigned = grouped_decimal_text(body)?;
    let number = if percent { unsigned / 100.0 } else { unsigned };
    Some(if accounting || sign == Some(b'-') { -number } else { number })
}

fn count_if(mut criterion: Value, values: &[Value], missing: usize) -> Result<Value, String> {
    const ERRORS: &[&str] = &["#NULL!", "#DIV/0!", "#VALUE!", "#REF!", "#NAME?", "#NUM!", "#N/A", "#GETTING_DATA"];
    #[cfg(not(/* text */ any()))]
    let operator = "=";
    #[cfg(/* text */ any())]
    let mut operator = "=";
    #[cfg(/* text */ any())]
    let _original = criterion.clone();
    #[cfg(/* text */ any())]
    if let Text(text) = &_original {
        let prefix = ["<=", ">=", "<>", "<", ">", "="].into_iter()
            .find(|operator| text.starts_with(operator));
        operator = prefix.unwrap_or("=");
        let operand = &text[prefix.map_or(0, str::len)..];
        if operand.is_empty() {
            let count = values.iter().filter(|value| match prefix {
                None => matches!(value, Blank) || matches!(value, Text(text) if text.is_empty()),
                Some("=") => matches!(value, Blank),
                Some("<>") => !matches!(value, Blank),
                _ => false,
            }).count();
            return Ok(Number((count + if operator == "=" { missing } else { 0 }) as f64));
        }
        criterion = if let Some(number) = criterion_number(operand) { Number(number) }
        else if operand.eq_ignore_ascii_case("TRUE") { Boolean(true) }
        else if operand.eq_ignore_ascii_case("FALSE") { Boolean(false) }
        else if let Some(code) = ERRORS.iter().find(|code| operand.eq_ignore_ascii_case(code)) { Error(code) }
        else {
            // shortcut: plain ASCII text equality, extend with Excel wildcard and collation rules
            if !operand.is_ascii() || operand.contains(['*', '?', '~']) || !matches!(operator, "=" | "<>") {
                return Err("Rust COUNTIF requires a plain ASCII equality criterion or a numeric comparison.".into());
            }
            Text(Rc::from(operand))
        };
    }
    if matches!(criterion, Blank) { criterion = Number(0.0); }
    let mut count = if operator == "<>" { missing } else { 0 };
    for value in values {
        let order = match (&criterion, value) {
            (Number(key), Number(value)) => value.partial_cmp(key),
            (Boolean(key), Boolean(value)) => Some(value.cmp(key)),
            (Error(key), Error(value)) if matches!(operator, "=" | "<>") => Some(value.cmp(key)),
            (Error(key), Error(value)) => ERRORS.iter().position(|code| code == value)
                .zip(ERRORS.iter().position(|code| code == key)).map(|(a, b)| a.cmp(&b)),
            #[cfg(/* text */ any())]
            (Number(key), Text(value)) if operator == "=" => criterion_number(value).and_then(|x| x.partial_cmp(key)),
            #[cfg(/* text */ any())]
            (Text(key), Text(value)) => {
                if !value.is_ascii() {
                    return Err("Rust COUNTIF text criteria require plain ASCII text in the worksheet range.".into());
                }
                Some(if value.eq_ignore_ascii_case(key) { Ordering::Equal } else { Ordering::Less })
            }
            _ => None,
        };
        count += usize::from(match operator {
            "=" => order.is_some_and(Ordering::is_eq),
            "<>" => !order.is_some_and(Ordering::is_eq),
            "<" => order.is_some_and(Ordering::is_lt),
            ">" => order.is_some_and(Ordering::is_gt),
            "<=" => order.is_some_and(Ordering::is_le),
            ">=" => order.is_some_and(Ordering::is_ge),
            _ => unreachable!(),
        });
    }
    Ok(Number(count as f64))
}
