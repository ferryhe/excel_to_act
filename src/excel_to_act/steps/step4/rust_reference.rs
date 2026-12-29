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

fn lookup_matcher(needle: Value) -> impl Fn(&Value) -> bool {
    #[cfg(/* text */ any())]
    let text_key = if let Text(text) = &needle { Some(folded(text, false)) } else { None };
    #[cfg(/* text */ any())]
    let pattern = text_key.as_ref().filter(|key| key.contains(['*', '?', '~']))
        .map(|key| wildcard_pattern(key));
    move |value| match (&needle, value) {
        (Blank, Number(number)) => *number == 0.0,
        (Number(a), Number(b)) => a == b,
        (Boolean(a), Boolean(b)) => a == b,
        #[cfg(/* text */ any())]
        (Text(_), Text(text)) => {
            let key = text_key.as_ref().unwrap();
            if let Some(pattern) = &pattern {
                let units = folded(text, false).encode_utf16().collect::<Vec<_>>();
                wildcard_match(pattern, &units, true)
            } else if key.is_ascii() && text.is_ascii() {
                key.eq_ignore_ascii_case(text)
            } else {
                folded(text, false) == *key
            }
        }
        _ => false,
    }
}

fn exact_match(needle: Value, values: &[Value]) -> Value {
    let matches = lookup_matcher(needle);
    values.iter().position(matches).map_or(Error("#N/A"), |i| Number((i + 1) as f64))
}
