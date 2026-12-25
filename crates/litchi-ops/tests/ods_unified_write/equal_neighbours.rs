//! Equal neighbouring rows and cells around an edit.

use super::{BatchItem, BatchMode, Must, content_xml, props, styled_inputs, text};
use litchi_ops::{Key, PropValue, Props, open_bytes};

fn change<const N: usize>(
    path: &'static str,
    props: [(Key<'static>, PropValue<'static>); N],
) -> BatchItem<'static> {
    let mut item = BatchItem::new("set");
    item.path = Some(path.into());
    item.props = Some(props.into_iter().collect::<Props<'static>>());
    item
}

const FORMULA: &str = r#"<table:table-row><table:table-cell office:value-type="float" office:value="2" table:formula="of:=[.$A$1]*2"><text:p>2</text:p></table:table-cell></table:table-row>"#;
const PLAIN: &str = r#"<table:table-row><table:table-cell office:value-type="float" office:value="7"><text:p>7</text:p></table:table-cell></table:table-row>"#;

fn rows(repeated: &str) -> [Vec<u8>; 2] {
    let first = r#"<table:table-row><table:table-cell office:value-type="float" office:value="1"><text:p>1</text:p></table:table-cell></table:table-row>"#;
    styled_inputs("", &format!("{first}{repeated}{repeated}"))
}

#[test]
fn equal_rows_with_formulas_stay_separate() {
    for bytes in rows(FORMULA) {
        let file = open_bytes(bytes).must();
        let single = file.set("/S/D1", props! { Key::wire("value") => 5 }).must();
        let batch = file
            .batch(
                vec![
                    change("/S/D1", props! { Key::wire("value") => 5 }),
                    change("/S/E1", props! { Key::wire("value") => 6 }),
                ],
                BatchMode::Atomic,
            )
            .must();
        for edited in [&single, batch.file()] {
            let xml = content_xml(edited);
            assert!(!xml.contains("number-rows-repeated"), "{xml}");
            assert_eq!(xml.matches("table:formula=").count(), 2, "{xml}");
            assert_eq!(text(edited, "/S/A3"), "2");
        }
    }
}

#[test]
fn new_equal_formulas_stay_separate() {
    for bytes in rows(PLAIN) {
        let file = open_bytes(bytes).must();
        let edited = file
            .batch(
                vec![
                    change("/S/A2", props! { Key::wire("formula") => "=$A$1*2" }),
                    change("/S/A3", props! { Key::wire("formula") => "=$A$1*2" }),
                ],
                BatchMode::Atomic,
            )
            .must();
        let xml = content_xml(edited.file());
        assert!(!xml.contains("number-rows-repeated"), "{xml}");
        assert_eq!(xml.matches("table:formula=").count(), 2, "{xml}");
    }
}

#[test]
fn equal_cells_with_formulas_stay_separate() {
    let cell = r#"<table:table-cell office:value-type="float" office:value="2" table:formula="of:=[.$A$1]*2"><text:p>2</text:p></table:table-cell>"#;
    for bytes in rows(&format!("<table:table-row>{cell}{cell}</table:table-row>")) {
        let file = open_bytes(bytes).must();
        let edited = file.set("/S/C2", props! { Key::wire("value") => 5 }).must();
        let xml = content_xml(&edited);
        assert!(!xml.contains("number-columns-repeated"), "{xml}");
        assert_eq!(xml.matches("table:formula=").count(), 4, "{xml}");
        assert_eq!(text(&edited, "/S/C2"), "5");
    }
}

#[test]
fn new_equal_formulas_in_a_row_stay_separate() {
    for bytes in rows(PLAIN) {
        let change = |path| change(path, props! { Key::wire("formula") => "=$A$1*2" });
        let edited = open_bytes(bytes)
            .must()
            .batch(vec![change("/S/B2"), change("/S/C2")], BatchMode::Atomic)
            .must();
        let xml = content_xml(edited.file());
        assert!(!xml.contains("number-columns-repeated"), "{xml}");
        assert_eq!(xml.matches("table:formula=").count(), 2, "{xml}");
    }
}

#[test]
fn equal_rows_without_formulas_are_joined() {
    for bytes in rows(PLAIN) {
        let edited = open_bytes(bytes)
            .must()
            .set("/S/D1", props! { Key::wire("value") => 5 })
            .must();
        let xml = content_xml(&edited);
        assert!(xml.contains(r#"table:number-rows-repeated="2""#), "{xml}");
    }
}
