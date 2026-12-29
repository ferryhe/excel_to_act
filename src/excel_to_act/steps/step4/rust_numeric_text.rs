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
