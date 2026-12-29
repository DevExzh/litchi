//! The declaration and the cell in an Excel totals row.
use super::{File, FileFormat, Key, NewNode, create, prop, props, set, unchanged};

const TABLE: &str = "/Sheet1/table[1]";

fn sales() -> File {
    create(FileFormat::Xlsx)
        .unwrap()
        .add(
            "/Sheet1",
            NewNode::wire("table")
                .prop(Key::wire("name"), "Sales")
                .prop(Key::wire("ref"), "A1:D5")
                .prop(Key::wire("columns"), "Region,Amount [€],#Items,Bob's")
                .prop(Key::wire("totalRow"), true)
                .prop(Key::wire("totalLabel"), "Total")
                .prop(Key::wire("totalFunction"), "none,sum,sum,sum"),
        )
        .unwrap()
        .file
}

#[test]
fn structured_totals_keep_escaped_headings() {
    let mut file = sales();
    for (path, heading) in [
        ("/Sheet1/B6", "Amount '[€']"),
        ("/Sheet1/C6", "'#Items"),
        ("/Sheet1/D6", "Bob''s"),
    ] {
        let formula = format!("SUBTOTAL(109,Sales[{heading}])");
        file = file
            .set(path, props! {Key::wire("formula")=>formula})
            .unwrap();
    }
    unchanged(&file, &set(TABLE, &[("totalFunction", "none,sum,sum,sum")]));
    let edited = file
        .apply(set(TABLE, &[("totalFunction", "none,sum,sum,max")]))
        .unwrap()
        .into_file();
    for path in ["/Sheet1/B6", "/Sheet1/C6"] {
        assert_eq!(prop(&file, path, "formula"), prop(&edited, path, "formula"));
    }
    assert!(
        prop(&edited, "/Sheet1/D6", "formula")
            .unwrap()
            .contains("104,D2:D5")
    );
}
