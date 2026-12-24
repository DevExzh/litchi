//! Numeric edits and subsequent formatting on an older XLS conversion.

use super::{arg, expect, fixture};

#[test]
fn number_import_and_json_number_preserve_the_next_edit() {
    let dir = tempfile::tempdir().unwrap();
    let book = dir.path().join("book.xls");
    let csv = dir.path().join("numbers.csv");
    let batch = dir.path().join("items.json");
    std::fs::copy(fixture("workbook-display/formatted-sheets.xls"), &book).unwrap();
    std::fs::write(&csv, "5,6\n").unwrap();
    std::fs::write(
        &batch,
        r#"[{"command":"set","path":"/Summary/C4","props":{"value":77}}]"#,
    )
    .unwrap();
    let file = arg(&book);
    let cell = |path| expect(0, ["get", file, path, "--json"]).json();
    let report = expect(
        0,
        [
            "import",
            file,
            "/Summary",
            arg(&csv),
            "--start-cell",
            "B4",
            "--json",
        ],
    );
    assert_eq!(report.json()["numbers"], 2);
    assert_eq!(cell("/Summary/C4")["text"], "6");
    expect(0, ["batch", file, "--input", arg(&batch)]);
    let before = std::fs::read(&book).unwrap();
    expect(0, ["batch", file, "--input", arg(&batch)]);
    assert_eq!(std::fs::read(&book).unwrap(), before);
    expect(
        0,
        ["set", file, "/Summary/B3", "--prop", "font.italic=true"],
    );
    assert_eq!(cell("/Summary/B3")["format"]["font.italic"], true);
    assert_eq!(cell("/Summary/C4")["text"], "77");
}
