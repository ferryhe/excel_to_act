#[cfg(/* text */ any())]
fn decimal_text(text: &str) -> Option<f64> {
    // shortcut: decimal and percentage text, extend when locale-aware coercion is supported
    let text = text.trim();
    let body = text.strip_suffix('%').unwrap_or(text);
    let number = body.parse::<f64>().ok().filter(|number| number.is_finite())?;
    Some(if body.len() == text.len() { number } else { number / 100.0 })
}

#[cfg(/* text */ any())]
fn grouped_decimal_text(text: &str) -> Option<f64> {
    let text = text.trim();
    if !text.contains(',') { return decimal_text(text); }
    let body = text.strip_prefix(['+', '-']).unwrap_or(text);
    let end = body.find(['.', 'e', 'E', '%']).unwrap_or(body.len());
    let mut groups = body[..end].split(',');
    let first = groups.next()?;
    if !(1..=3).contains(&first.len()) || !first.bytes().all(|c| c.is_ascii_digit())
        || groups.any(|group| group.len() != 3 || !group.bytes().all(|c| c.is_ascii_digit()))
        || body[end..].contains(',') {
        return None;
    }
    decimal_text(&text.replace(',', ""))
}

#[cfg(/* text */ any())]
fn criterion_whitespace(c: char) -> bool {
    c.is_whitespace() || ('\u{1c}'..='\u{1f}').contains(&c)
}

#[cfg(/* text */ any())]
fn criterion_number(text: &str) -> Option<f64> {
    let stripped = text.trim_matches(criterion_whitespace);
    if !stripped.contains(char::is_whitespace) {
        if let Some(value) = grouped_decimal_text(stripped) { return Some(value); }
    }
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

fn argument_number(value: &Value) -> Option<f64> {
    match value {
        Boolean(value) => Some(u8::from(*value) as f64),
        Number(value) => Some(*value),
        #[cfg(/* text */ any())]
        Text(text) if text.is_ascii() && text.trim_matches(' ') == text.trim_matches(criterion_whitespace) => criterion_number(text),
        _ => None,
    }
}
