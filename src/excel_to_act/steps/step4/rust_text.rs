use std::rc::Rc;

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
