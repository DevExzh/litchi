use super::*;
#[test]
fn replay_limit_warning_names_only_skipped_fields() {
    let props = props! {
        Key::wire("title") => "t".repeat(600_000),
        Key::wire("subject") => "s".repeat(500_000),
        Key::wire("custom.X") => "private",
    };
    let file = create(Docx).unwrap().set("/metadata", props).unwrap();
    let dump = file.dump().unwrap();
    let warning = dump
        .warnings()
        .iter()
        .find(|e| e.property_wire() == Some("metadata"))
        .unwrap();
    assert!(
        warning.message().contains("title") && warning.message().contains("subject"),
        "{warning}"
    );
    assert!(warning.message().contains("custom.X"));
    assert!(!warning.message().contains("private"));
    assert!(!warning.message().contains("author"));
}
