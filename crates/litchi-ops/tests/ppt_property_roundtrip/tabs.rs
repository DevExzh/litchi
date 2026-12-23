use super::{RECT, SHAPES, open, props, same, set};
use litchi_ops::{Code, props::wire_entries};

const PARA: &str = "/slide[1]/shape[3]/paragraph[1]";

#[test]
fn tab_stops_share_the_ruler_and_preserve_offsets() {
    let original = open(SHAPES);
    let mut args = [
        "tabs=720:center,1in:r,2in:decimal",
        "marginLeft=18pt",
        "indent=-6pt",
    ];
    let edit = original
        .edit(|tx| tx.set(PARA, wire_entries(&args[..])))
        .unwrap();
    let out = litchi_ops::open_bytes(edit.file().to_bytes().unwrap()).unwrap();
    let after = props(&out, PARA);
    assert_eq!(after["tabs"], "720:center, 1440:right, 2880:decimal");
    assert_eq!(after["marginLeft"], "18pt");
    assert_eq!(after["indent"], "-6pt");
    args.reverse();
    same(&out, PARA, &args);
    same(&out, PARA, &[&format!("tabs={}", after["tabs"])]);
    let changed = set(&out, PARA, &["marginLeft=9pt"]);
    assert_eq!(props(&changed, PARA)["tabs"], after["tabs"]);
    assert!(
        edit.patch()
            .inverse()
            .apply(&out)
            .unwrap()
            .to_bytes()
            .unwrap()
            == original.to_bytes().unwrap()
    );
}

#[test]
fn shared_rulers_and_invalid_tab_stops_are_not_written() {
    let one = open(SHAPES);
    let many = set(&one, RECT, &["text=First\rSecond"]);
    for (file, field, code) in [
        (&many, "TaBs=720:center", Code::UnsupportedProperty),
        (&one, "TaBs=720:nonsense", Code::InvalidValue),
        (&one, "TaBs=720,720:right", Code::InvalidValue),
    ] {
        let error = file
            .set(PARA, wire_entries(&["bold=true", field][..]))
            .unwrap_err();
        assert_eq!(error.code(), code);
        assert_eq!(error.property_wire(), Some("TaBs"));
    }
}
