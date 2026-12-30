fn reference_sumproduct(size: Option<usize>, ranges: &[&[Value]]) -> Value {
    // @PRODUCT_ERRORS@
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
