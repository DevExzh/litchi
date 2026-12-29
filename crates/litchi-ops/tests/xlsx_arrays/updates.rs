//! Array ownership and cache consistency across cell edit paths.
use super::*;
use litchi_ops::{BatchItem, Props, import::Options};

#[test]
fn delimited_import_checks_even_equal_followers_before_formatting() {
    let book = inputs()
        .set("/Sheet1/A2", props! { Key::wire("value") => 22646 })
        .unwrap()
        .set(
            "/Sheet1/B1:B2",
            props! { Key::wire("arrayformula") => "A1:A2*2" },
        )
        .unwrap();
    let before = book.to_bytes().unwrap();
    for (options, separator) in [(Options::csv(), ","), (Options::tsv(), "\t")] {
        for field in ["2024-01-01", "2024-01-01T00:00:00", "45292", "12"] {
            let data = format!("99{separator}{field}\n");
            let err = book
                .import("/Sheet1/A2", data.as_bytes(), &options)
                .err()
                .expect("partial array");
            assert!(
                err.message().contains("range-scoped formula"),
                "{}",
                err.message()
            );
            assert_eq!(book.to_bytes().unwrap(), before);
        }
    }
}
fn set(at: &'static str, key: &'static str, value: &'static str) -> BatchItem<'static> {
    let mut item = BatchItem::new("set");
    item.path = Some(at.into());
    item.props = Some(Props::new().with(Key::wire(key), value));
    item
}

#[test]
fn automatic_cell_placement_skips_unstored_followers() {
    for expression in ["2+2", "TRANSPOSE(A2:A4)"] {
        let first = set("/Sheet1/A1:C1", "arrayformula", expression);
        let mut add = BatchItem::new("add");
        add.kind = Some("cell".into());
        add.parent = Some("/Sheet1".into());
        for key in ["bold", "value"] {
            add.props = Some(if key == "bold" {
                Props::new().with(Key::wire(key), true)
            } else {
                Props::new().with(Key::wire(key), "tail")
            });
            for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
                let copy = create(FileFormat::Xlsx)
                    .unwrap()
                    .batch([first.clone(), add.clone()], mode)
                    .unwrap();
                let target = copy.file().get("/Sheet1/D1").unwrap();
                if key == "bold" {
                    assert!(
                        target
                            .view()
                            .format()
                            .unwrap()
                            .any(|f| f.key() == "font.bold" && f.value().to_string() == "true")
                    );
                } else {
                    assert_eq!(target.view().text().unwrap().as_deref(), Some("tail"));
                }
            }
        }
    }
}
