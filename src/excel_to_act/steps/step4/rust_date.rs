fn ordinal(year: i32, month: i32) -> i32 {
    const MONTH_START: [i32; 12] = [0, 31, 59, 90, 120, 151, 181, 212, 243, 273, 304, 334];
    let completed = year - 1;
    let leap = year % 4 == 0 && (year % 100 != 0 || year % 400 == 0);
    completed * 365 + completed / 4 - completed / 100 + completed / 400
        + MONTH_START[month as usize - 1] + i32::from(leap && month > 2)
}

fn date_number(value: Value) -> Result<f64, Value> {
    #[cfg(/* text */ any())]
    if let Text(text) = &value {
        return decimal_text(text).ok_or(Error("#VALUE!"));
    }
    number(value)
}

fn excel_date(op: &str, mac: bool, arguments: &[Value]) -> Value {
    let first_year = if mac { 1904 } else { 1900 };
    let epoch = ordinal(first_year, 1) - if mac { 0 } else { 2 };
    let last_serial = ordinal(10000, 1) - epoch - 1;
    let mut numbers = [0.0; 3];
    for (index, value) in arguments.iter().enumerate() {
        numbers[index] = match date_number(slot_value!(*value)) {
            Ok(number) => number,
            Err(error) => return error,
        };
    }
    let [first, month, day] = numbers;
    if op == "DATE" {
        let (month, day) = (month.floor(), day.floor());
        if !(0.0..10_000.0).contains(&first) || !(-32_767.0..32_767.0).contains(&month) {
            return Error("#NUM!");
        }
        let mut year = first as i32;
        if year < 1900 { year += 1900; }
        let month = month as i32 - 1;
        year += month.div_euclid(12);
        if !(first_year..=9999).contains(&year) { return Error("#NUM!"); }
        let month = month.rem_euclid(12) + 1;
        let day = if (-32_768.0..=32_767.0).contains(&day) { day as i32 } else { 32_767 };
        let phantom_adjustment = i32::from(!mac && year == 1900 && month < 3);
        let serial = ordinal(year, month) - epoch - phantom_adjustment + day - 1;
        return if (0..=last_serial).contains(&serial) { Number(serial as f64) } else { Error("#NUM!") };
    }
    if !(0.0..last_serial as f64 + 1.0).contains(&first) { return Error("#NUM!"); }
    // Excel rounds to seconds for date extraction and retains the phantom leap day.
    let serial = (first + 0.5 / 86_400.0) as i32;
    if serial > last_serial { return Error("#NUM!"); }
    if !mac && (serial == 0 || serial == 60) {
        return Number(if op == "YEAR" { 1900.0 } else if serial == 60 { 29.0 } else { 0.0 });
    }
    let instant = epoch + serial + i32::from(!mac && serial < 60);
    let (mut lo, mut hi) = (first_year, 10_000);
    while lo + 1 < hi {
        let year = (lo + hi) / 2;
        if ordinal(year, 1) <= instant { lo = year; } else { hi = year; }
    }
    if op == "YEAR" { return Number(lo as f64); }
    let month = (1..=12).rev().find(|month| ordinal(lo, *month) <= instant).unwrap();
    Number((instant - ordinal(lo, month) + 1) as f64)
}
