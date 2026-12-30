fn reference_sumproduct(size: Option<usize>, ranges: &[&[Value]]) -> Value {
    for &values in ranges {
        match values {
            [Blank] => return Error("#VALUE!"),
            [Error(code)] => return Error(code),
            _ => (),
        }
    }
    if let Some(error) = ranges.iter().flat_map(|values| values.iter()).find(|value| matches!(value, Error(_))) {
        return error.clone();
    }
    let Some(size) = size else {
        return Error("#VALUE!");
    };
    let mut total = 0.0;
    for index in 0..size {
        let mut product = 1.0;
        for values in ranges {
            product *= match values[index] {
                Number(value) => value,
                _ => 0.0,
            };
        }
        total += product;
    }
    finite(total)
}
