#![allow(dead_code)]

use serde_json::value::RawValue as Json;
use std::collections::BTreeMap;

#[derive(Clone, Copy)]
enum Value {
    Blank,
    Boolean(bool),
    Number(f64),
    Error(&'static str),
}

use Value::*;

fn missing(address: &str) -> Result<Value, String> {
    Err(format!("The active formula tried to read {address}, which is unavailable in the approved case schedule."))
}

fn read(values: &[Value], index: usize, address: &str) -> Result<Value, String> {
    values.get(index).copied().map_or_else(|| missing(address), Ok)
}

fn number(value: Value) -> Result<f64, Value> {
    match value {
        Blank => Ok(0.0),
        Boolean(value) => Ok(u8::from(value) as f64),
        Number(value) => Ok(value),
        Error(_) => Err(value),
    }
}

fn truth(value: Value) -> Result<bool, Value> {
    number(value).map(|value| value != 0.0)
}

fn finite(value: f64) -> Value {
    if value.is_finite() { Number(value) } else { Error("#NUM!") }
}

fn unary(op: &str, value: Value) -> Value {
    let value = match number(value) { Ok(value) => value, Err(error) => return error };
    match op {
        "+" => Number(value),
        "-" => Number(-value),
        "%" => Number(value / 100.0),
        _ => unreachable!(),
    }
}

fn binary(op: &str, left: Value, right: Value) -> Value {
    let left = match number(left) { Ok(value) => value, Err(error) => return error };
    let right = match number(right) { Ok(value) => value, Err(error) => return error };
    match op {
        "+" => finite(left + right),
        "-" => finite(left - right),
        "*" => finite(left * right),
        "/" | "MOD" if right == 0.0 => Error("#DIV/0!"),
        "MOD" => finite(excel_mod(left, right)),
        "/" => finite(left / right),
        "=" => Boolean(left == right),
        "<>" => Boolean(left != right),
        "<" => Boolean(left < right),
        "<=" => Boolean(left <= right),
        ">" => Boolean(left > right),
        ">=" => Boolean(left >= right),
        _ => unreachable!(),
    }
}

fn sum(values: &[Value]) -> Value {
    let mut total = 0.0;
    for value in values {
        match value {
            Number(value) => total += value,
            Error(_) => return *value,
            Blank | Boolean(_) => (),
        }
    }
    finite(total)
}

fn json_string(value: &str) -> String {
    let mut result = String::from("\"");
    for c in value.chars() {
        match c {
            '"' | '\\' => { result.push('\\'); result.push(c); }
            '\u{0}'..='\u{1f}' => result.push_str(&format!("\\u{:04x}", c as u32)),
            _ => result.push(c),
        }
    }
    result.push('"');
    result
}

fn json_value(value: Value) -> String {
    match value {
        Blank => "null".into(),
        Boolean(value) => value.to_string(),
        Number(value) => format!("{value:?}"),
        Error(code) => format!("{{\"excel_error\":{}}}", json_string(code)),
    }
}

fn parse_request(bytes: &[u8]) -> Result<&Json, String> {
    serde_json::from_slice(bytes).map_err(|error| format!("Invalid request JSON: {error}"))
}

fn same_request(left: &Json, right: &Json) -> Result<bool, serde_json::Error> {
    let (a, b) = (left.get(), right.get());
    if a == b { return Ok(true); }
    match (a.as_bytes()[0], b.as_bytes()[0]) {
        (b'{', b'{') => {
            let (a, b) = (serde_json::from_str::<BTreeMap<String, &Json>>(a)?, serde_json::from_str::<BTreeMap<String, &Json>>(b)?);
            if a.len() != b.len() { return Ok(false); }
            for ((key_a, value_a), (key_b, value_b)) in a.into_iter().zip(b) {
                if key_a != key_b || !same_request(value_a, value_b)? { return Ok(false); }
            }
            Ok(true)
        }
        (b'[', b'[') => {
            let (a, b) = (serde_json::from_str::<Vec<&Json>>(a)?, serde_json::from_str::<Vec<&Json>>(b)?);
            if a.len() != b.len() { return Ok(false); }
            for (a, b) in a.into_iter().zip(b) {
                if !same_request(a, b)? { return Ok(false); }
            }
            Ok(true)
        }
        (b'"', b'"') => Ok(serde_json::from_str::<String>(a)? == serde_json::from_str::<String>(b)?),
        (b'-' | b'0'..=b'9', b'-' | b'0'..=b'9') => {
            // Python hashes integers separately from floats and preserves the sign of floating zero.
            let is_float = |value: &str| value.contains(['.', 'e', 'E']);
            if is_float(a) && is_float(b) {
                return Ok(a.parse::<f64>().ok().zip(b.parse::<f64>().ok())
                    .is_some_and(|(x, y)| x.is_finite() && x.to_bits() == y.to_bits()));
            }
            Ok(matches!((a, b), ("0", "-0") | ("-0", "0")))
        }
        _ => Ok(false),
    }
}

fn execute() -> Result<(), String> {
    let mut args = std::env::args_os().skip(1);
    let path = args.next().filter(|_| args.next().is_none())
        .ok_or("Usage: excel-to-act-model FROZEN_REQUEST.json")?;
    let request = std::fs::read(path).map_err(|error| format!("Cannot read frozen request: {error}"))?;
    let (case_id, results) = approved(parse_request(&request)?)?;
    let targets = TARGETS.iter().zip(results).map(|(selector, value)|
        format!("{}:{}", json_string(selector), json_value(value))).collect::<Vec<_>>().join(",");
    println!("{{\"schema_version\":\"excel_to_act.rust_result.v1\",\"case_id\":{},\"targets\":{{{targets}}}}}",
             json_string(case_id));
    Ok(())
}

fn main() -> std::process::ExitCode {
    match execute() {
        Ok(()) => std::process::ExitCode::SUCCESS,
        Err(error) => { eprintln!("{error}"); std::process::ExitCode::FAILURE }
    }
}
