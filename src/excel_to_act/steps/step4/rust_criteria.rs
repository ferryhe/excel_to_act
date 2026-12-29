#[cfg_attr(/* text */ any(), inline(never))]
fn count_if(mut criterion: Value, values: &[Value], missing: usize) -> Value {
    #[cfg(not(/* text */ any()))]
    let operator = "=";
    #[cfg(/* text */ any())]
    let mut operator = "=";
    #[cfg(/* text */ any())]
    let _original = criterion.clone();
    #[cfg(/* text */ any())]
    let mut pattern = None;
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
            return Number((count + if operator == "=" { missing } else { 0 }) as f64);
        }
        let typed = operand.to_uppercase();
        criterion = if let Some(number) = criterion_number(operand) { Number(number) }
        else if typed == "TRUE" { Boolean(true) }
        else if typed == "FALSE" { Boolean(false) }
        else if let Some(code) = CRITERION_ERRORS.iter().find(|&&code| typed == code) { Error(code) }
        else {
            if matches!(operator, "=" | "<>") && operand.contains(['*', '?']) {
                pattern = Some(wildcard_pattern(&folded(operand, false)));
            }
            Text(Rc::from(operand))
        };
    }
    if matches!(criterion, Blank) { criterion = Number(0.0); }
    if let Error(key) = criterion {
        if !matches!(operator, "=" | "<>") && !CRITERION_ERRORS.contains(&key) {
            return Number(values.iter().filter(|value| matches!(value, Error(code) if *code == key)).count() as f64);
        }
    }
    let mut count = if operator == "<>" { missing } else { 0 };
    for value in values {
        let order = match (&criterion, value) {
            (Number(key), Number(value)) => value.partial_cmp(key),
            (Boolean(key), Boolean(value)) => Some(value.cmp(key)),
            (Error(key), Error(value)) if matches!(operator, "=" | "<>") => Some(value.cmp(key)),
            (Error(key), Error(value)) => CRITERION_ERRORS.iter().position(|code| code == value)
                .zip(CRITERION_ERRORS.iter().position(|code| code == key)).map(|(a, b)| a.cmp(&b)),
            #[cfg(/* text */ any())]
            (Number(key), Text(value)) if operator == "=" => criterion_number(value).and_then(|x| x.partial_cmp(key)),
            #[cfg(/* text */ any())]
            (Text(key), Text(value)) => {
                Some(if let Some(pattern) = &pattern {
                    let units = folded(value, false).encode_utf16().collect::<Vec<_>>();
                    if wildcard_match(pattern, &units, true) { Ordering::Equal } else { Ordering::Less }
                } else {
                    compare_text(operator, value, key)
                })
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
    Number(count as f64)
}
