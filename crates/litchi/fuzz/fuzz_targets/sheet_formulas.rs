#![no_main]

use libfuzzer_sys::fuzz_target;

use litchi::{
    FileFormat, Key,
    calc::{Options, Value},
    create, open_bytes, props,
};

fuzz_target!(|data: &[u8]| {
    let [choice, left, right, ..] = *data else {
        return;
    };
    let formats = [FileFormat::Xls, FileFormat::Xlsb, FileFormat::Xlsx];
    let book = create(formats[usize::from(choice) % formats.len()]).unwrap();
    let book = book
        .set(
            "/sheet[1]/A1",
            props! { Key::wire("value") => i32::from(left) },
        )
        .unwrap();
    let (formula, expected) = match choice % 4 {
        0 => (format!("A1+{right}"), f64::from(left) + f64::from(right)),
        1 => (format!("A1-{right}"), f64::from(left) - f64::from(right)),
        2 => (format!("A1*{right}"), f64::from(left) * f64::from(right)),
        _ => (
            format!("SUM(A1,{right})"),
            f64::from(left) + f64::from(right),
        ),
    };
    let book = book
        .set("/sheet[1]/B1", props! { Key::wire("formula") => formula })
        .unwrap();
    let reopened = open_bytes(book.to_bytes().unwrap()).unwrap();
    let options = Options::new().recalculate(true).max_cells(32).max_depth(4);
    assert_eq!(
        reopened.evaluate("/sheet[1]/B1", &options).unwrap().value(),
        &Value::Number(expected)
    );
});
