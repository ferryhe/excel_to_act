#[inline(never)]
fn text_function(name: &str, values: &[Value], version: &str, owner: &str) -> Result<Value, String> {
    if let Some(error) = values.iter().find(|value| matches!(value, Error(_))) {
        return Ok(slot_value!(*error));
    }
    let first = excel_text(&values[0]);
    if name == "EXACT" { return Ok(Boolean(first == excel_text(&values[1]))); }
    if matches!(name, "UPPER" | "LOWER") {
        let upper = name == "UPPER";
        let table = if upper { UPPER } else { LOWER };
        let mut output = String::with_capacity(first.len());
        for char in first.chars() {
            let original = if upper { char.to_ascii_uppercase() } else { char.to_ascii_lowercase() };
            match mapped(table, char).unwrap_or(Some(original)) {
                Some(result) => output.push(result),
                None => return Err(format!("{name} has no verified portable casing for U+{:04X} at {owner}", char as u32)),
            }
        }
        return Ok(Text(Rc::from(output)));
    }
    let characters = !name.ends_with('B') && version == "2";
    if !name.ends_with('B') && !matches!(version, "1" | "2") {
        return Err(format!("{name} does not support workbook compatibility version {version} at {owner}"));
    }
    if matches!(name, "LEN" | "LENB") {
        return Ok(Number(if characters { first.chars().count() } else { first.encode_utf16().count() } as f64));
    }
    let start = if let Some(value) = values.get(2) { argument_number(value) } else { Some(1.0) };
    let Some(start) = start.filter(|start| *start >= 1.0) else { return Ok(Error("#VALUE!")); };
    let start = (start as usize) - 1;
    let text = folded(&excel_text(&values[1]), false);
    let units = text.encode_utf16().collect::<Vec<_>>();
    let start = if characters {
        if start >= text.chars().count() { return Ok(Error("#VALUE!")); }
        text.chars().take(start).map(char::len_utf16).sum()
    } else {
        if start >= units.len() { return Ok(Error("#VALUE!")); }
        start
    };
    let needle = folded(&first, false);
    let pattern = wildcard_pattern(&needle);
    let position = (start..=units.len()).find(|&index| {
        let inside_pair = characters && index > 0 && units.get(index).is_some_and(|c| (0xdc00..=0xdfff).contains(c));
        !inside_pair && wildcard_match(&pattern, &units[index..], false)
    });
    Ok(position.map_or(Error("#VALUE!"), |position| {
        let pairs = if characters { units[..position].iter().filter(|&&c| (0xdc00..=0xdfff).contains(&c)).count() } else { 0 };
        Number((position - pairs + 1) as f64)
    }))
}
