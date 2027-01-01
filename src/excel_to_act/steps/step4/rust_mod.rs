fn excel_mod(left: f64, right: f64) -> f64 {
    assert!(right != 0.0, "#DIV/0!");
    let rem = __REMAINDER__;
    if rem == 0.0 { 0.0 }
    else if rem.is_sign_negative() != right.is_sign_negative() { rem + right }
    else { rem }
}
