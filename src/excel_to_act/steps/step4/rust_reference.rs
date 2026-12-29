fn count_references(values: &[Value]) -> usize {
    values.iter().filter(|value| matches!(value, Number(_))).count()
}

fn count_value(value: Value) -> usize {
    usize::from(match value {
        Number(_) | Boolean(_) => true,
        #[cfg(/* text */ any())]
        Text(text) => decimal_text(&text).is_some(),
        Blank | Error(_) => false,
    })
}

fn exact_match(needle: Value, values: &[Value]) -> Result<Value, String> {
    #[cfg(/* text */ any())]
    if let Text(text) = &needle {
        // shortcut: plain ASCII lookup text, extend when Excel Unicode and wildcard rules are available
        if !text.is_ascii() || text.contains(['*', '?', '~']) {
            return Err("Exact text MATCH requires plain ASCII lookup text.".into());
        }
    }
    for (index, value) in values.iter().enumerate() {
        let matched = match (&needle, value) {
            (Blank, Number(number)) => *number == 0.0,
            (Number(a), Number(b)) => a == b,
            (Boolean(a), Boolean(b)) => a == b,
            #[cfg(/* text */ any())]
            (Text(a), Text(b)) => {
                if !b.is_ascii() {
                    return Err("Exact text MATCH requires plain ASCII text in the lookup range.".into());
                }
                a.eq_ignore_ascii_case(b)
            }
            _ => false,
        };
        if matched { return Ok(Number((index + 1) as f64)); }
    }
    Ok(Error("#N/A"))
}
