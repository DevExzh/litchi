//! Scatter and bubble charts over a worksheet table.
use super::{NewNode, ok, prop, reopen, workbook};
use litchi_ops::{Key, props};

#[test]
fn every_series_takes_its_x_values_from_the_first_column() {
    check(workbook());
    check(ok(litchi_ops::create(litchi_core::FileFormat::Xlsb)));
}

fn check(mut file: litchi_ops::File) {
    for (row, cells) in ["Size,East,West,North", "10,1,4,7", "20,2,5,8", "30,3,6,9"]
        .iter()
        .enumerate()
    {
        for (column, value) in cells.split(',').enumerate() {
            let cell = format!("/Sheet1/{}{}", char::from(b'A' + column as u8), row + 1);
            file = ok(file.set(cell.as_str(), props! { Key::wire("value") => value }));
        }
    }
    for kind in ["scatter", "bubble"] {
        let added = ok(file.add(
            "/Sheet1",
            NewNode::wire("chart")
                .prop(Key::wire("chartType"), kind)
                .prop(Key::wire("dataRange"), "A1:D4"),
        ));
        let read = reopen(&added.file, false);
        for (index, (name, column, values)) in [
            ("East", "B", "1,2,3"),
            ("West", "C", "4,5,6"),
            ("North", "D", "7,8,9"),
        ]
        .into_iter()
        .enumerate()
        {
            let path = format!("/Sheet1/chart[1]/series[{}]", index + 1);
            let is = |key: &str, value: &str| {
                assert_eq!(
                    prop(&read, &path, key).as_deref(),
                    Some(value),
                    "{kind} {key}"
                );
            };
            let cells = format!("Sheet1!${column}$2:${column}$4");
            is("name", name);
            is("categoriesRef", "Sheet1!$A$2:$A$4");
            is("valuesRef", &cells);
            is("values", values);
            if kind == "bubble" {
                is("bubbleSizeRef", &cells);
            }
        }
    }
}
