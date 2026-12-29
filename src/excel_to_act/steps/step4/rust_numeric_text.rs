#[cfg(/* text */ any())]
fn decimal_text(text: &str) -> Option<f64> {
    // shortcut: decimal and percentage text, extend when locale-aware coercion is supported
    let text = text.trim();
    let body = text.strip_suffix('%').unwrap_or(text);
    let number = body.parse::<f64>().ok().filter(|number| number.is_finite())?;
    Some(if body.len() == text.len() { number } else { number / 100.0 })
}
