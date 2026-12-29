use std::rc::Rc;

fn mapped<T: Copy>(table: &[(char, T)], char: char) -> Option<T> {
    table.binary_search_by_key(&char, |entry| entry.0).ok().map(|index| table[index].1)
}

fn combining_class(char: char) -> u8 {
    mapped(COMBINING, char).unwrap_or(0)
}

fn folded(text: &str, wide: bool) -> String {
    if text.is_ascii() { return text.to_ascii_lowercase(); }
    let mut result = Vec::with_capacity(text.len());
    for char in text.chars() {
        if wide {
            if let Some(expanded) = mapped(WIDE, char) {
                result.extend(expanded.chars());
                continue;
            }
        } else if let Some(narrow) = mapped(NARROW, char) {
            result.push(narrow);
            continue;
        }
        result.push(char.to_ascii_lowercase());
    }
    let mut marks = 0;
    for i in 0..result.len() {
        if combining_class(result[i]) == 0 {
            if i - marks > 1 { result[marks..i].sort_by_key(|&char| combining_class(char)); }
            marks = i + 1;
        }
    }
    result[marks..].sort_by_key(|&char| combining_class(char));
    result.into_iter().collect()
}

fn text_order(text: &str) -> (Vec<i32>, Vec<Vec<u32>>, Vec<(usize, char)>) {
    let (mut primary, mut accents, mut punctuation) = (Vec::new(), Vec::<Vec<u32>>::new(), Vec::new());
    for (index, char) in folded(text, true).chars().enumerate() {
        if matches!(char, '\'' | '-') {
            punctuation.push((index, char));
        } else if combining_class(char) != 0 && !accents.is_empty() {
            let rank = match char { '\u{301}' => 1, '\u{300}' => 2, '\u{302}' => 3, _ => char as u32 };
            accents.last_mut().unwrap().push(rank);
        } else {
            let digit = match char { '¹' => '1', '²' => '2', '³' => '3', _ => char };
            let rank = TEXT_RANK.find(digit).map_or_else(
                || if char < ' ' { char as i32 - 32 } else { 100 + char as i32 }, |index| index as i32);
            primary.push(rank);
            accents.push(if digit == char { Vec::new() } else { vec![char as u32] });
        }
    }
    (primary, accents, punctuation)
}

#[inline(never)]
fn compare_text(op: &str, left: &str, right: &str) -> Ordering {
    if matches!(op, "=" | "<>") {
        if left.is_ascii() && right.is_ascii() {
            return if left.eq_ignore_ascii_case(right) { Ordering::Equal } else { Ordering::Less };
        }
        folded(left, true).cmp(&folded(right, true))
    } else {
        text_order(left).cmp(&text_order(right))
    }
}

#[derive(Clone, Copy)]
enum Wildcard { One, Star, Literal(u16) }

fn wildcard_pattern(text: &str) -> Vec<Wildcard> {
    let mut units = text.encode_utf16();
    let mut pattern = Vec::new();
    while let Some(unit) = units.next() {
        match unit {
            42 => pattern.push(Wildcard::Star),
            63 => pattern.push(Wildcard::One),
            126 => pattern.extend(units.next().map(Wildcard::Literal)),
            _ => pattern.push(Wildcard::Literal(unit)),
        }
    }
    pattern
}

fn wildcard_match(mut pattern: &[Wildcard], mut units: &[u16], whole: bool) -> bool {
    let mut backtrack = None;
    loop {
        match (pattern.first(), units.first()) {
            (None, _) if !whole || units.is_empty() => return true,
            (Some(Wildcard::Star), _) => {
                pattern = &pattern[1..];
                backtrack = Some((pattern, units));
            }
            (Some(Wildcard::One), Some(_)) => {
                pattern = &pattern[1..];
                units = &units[1..];
            }
            (Some(Wildcard::Literal(expected)), Some(actual)) if expected == actual => {
                pattern = &pattern[1..];
                units = &units[1..];
            }
            _ => {
                let Some((rest, previous)) = backtrack else { return false; };
                if previous.is_empty() { return false; }
                (pattern, units) = (rest, &previous[1..]);
                backtrack = Some((pattern, units));
            }
        }
    }
}

fn excel_text(value: &Value) -> String {
    match value {
        Blank => String::new(),
        Boolean(true) => "TRUE".into(),
        Boolean(false) => "FALSE".into(),
        Text(value) => value.to_string(),
        Number(value) if *value == 0.0 => "0".into(),
        Number(value) => {
            // Match the Python runtime's 15-significant-digit decimal conversion.
            let scientific = format!("{:.14e}", value.abs());
            let (coefficient, exponent) = scientific.split_once('e').unwrap();
            let exponent: i32 = exponent.parse().unwrap();
            let sign = if value.is_sign_negative() { "-" } else { "" };
            let coefficient = coefficient.trim_end_matches('0').trim_end_matches('.');
            let digits = coefficient.replace('.', "");
            let point = exponent + 1;
            let length = digits.len() as i32;
            let decimal_length = if point <= 0 { 2 - point + length }
                                 else if point < length { length + 1 } else { point };
            if decimal_length > 20 {
                format!("{sign}{coefficient}E{exponent:+03}")
            } else if point <= 0 {
                format!("{sign}0.{}{digits}", "0".repeat((-point) as usize))
            } else if point < length {
                let (whole, fractional) = digits.split_at(point as usize);
                format!("{sign}{whole}.{fractional}")
            } else {
                format!("{sign}{digits}{}", "0".repeat((point - length) as usize))
            }
        }
        Error(_) => unreachable!(),
    }
}

fn concatenate(left: Value, right: Value) -> Value {
    if matches!(left, Error(_)) { return left; }
    if matches!(right, Error(_)) { return right; }
    Text(Rc::from(excel_text(&left) + &excel_text(&right)))
}
