fn reference_sumproduct(pairs: Option<usize>, left: &[Value], right: &[Value]) -> Value {
    for values in [left, right] {
        match values {
            [Blank] => return Error("#VALUE!"),
            [Error(code)] => return Error(code),
            _ => (),
        }
    }
    if let Some(error) = left.iter().chain(right).find(|value| matches!(value, Error(_))) {
        return error.clone();
    }
    if pairs != Some(left.len()) || pairs != Some(right.len()) {
        return Error("#VALUE!");
    }
    let mut total = 0.0;
    for (a, b) in left.iter().zip(right) {
        if let (Number(a), Number(b)) = (a, b) {
            total += a * b;
        }
    }
    finite(total)
}
