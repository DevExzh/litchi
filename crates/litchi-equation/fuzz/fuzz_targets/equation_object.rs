#![no_main]

use libfuzzer_sys::fuzz_target;

use litchi_equation::{
    Limits, MtefTarget, equation_object, equation_object_native, latex_to_equation_native,
};

fuzz_target!(|data: &[u8]| {
    let Some((&choice, terms)) = data.split_first() else {
        return;
    };
    if terms.is_empty() || terms.len() > 16 {
        return;
    }
    let target = if choice & 1 == 0 {
        MtefTarget::MathType
    } else {
        MtefTarget::EquationEditor3
    };
    let latex = terms
        .iter()
        .map(u8::to_string)
        .collect::<Vec<_>>()
        .join("+");
    let native = latex_to_equation_native(&latex, &target, &Limits::DEFAULT).unwrap();
    let object = equation_object(&target, native.bytes()).unwrap();
    assert_eq!(equation_object_native(&object).unwrap(), native.bytes());
});
