//! Rich text belongs to the physical cell, even inside a transformed group.
use super::{open, props, same, set, text};
use litchi_ops::{BatchItem, BatchMode, Props};

const DECK: &str = "ole/ppt/scaled-tables.ppt";

#[test]
fn a_cell_run_keeps_its_neighbours_and_paragraphs() {
    let file = open(DECK);
    let cell = "/slide[5]/table[1]/tr[1]/tc[1]";
    let paragraph = format!("{cell}/paragraph[2]");
    let first = format!("{paragraph}/run[1]");
    let second = format!("{paragraph}/run[2]");
    assert_eq!(text(&file, &paragraph), "second mixed");
    assert_eq!(text(&file, &first), "second");
    let neighbour = props(&file, &second);
    let edit = ["text=🐝 & tea", "bold=true", "size=17pt"];
    let next = set(&file, &first, &edit);
    assert_eq!(text(&next, cell), "bul one\r🐝 & tea mixed");
    assert_eq!(props(&next, &second), neighbour);
    assert_eq!(props(&next, &first)["bold"], "true");
    same(&next, &first, &edit);
    same(&next, &first, &["size=17pt", "bold=true", "text=🐝 & tea"]);
}

#[test]
fn a_grouped_run_has_the_same_address_in_queries_and_batches() {
    let file = open(DECK);
    for slide in [1, 6] {
        let table = format!("/slide[{slide}]/group[1]/table[1]");
        let cell = format!("{table}/tr[1]/tc[1]");
        let path = format!("{cell}/paragraph[1]/run[1]");
        let paths = file
            .query(format!("{cell} > paragraph > run").as_str())
            .unwrap()
            .map(|n| n.unwrap().path().to_string())
            .collect::<Vec<_>>();
        assert_eq!(paths, [path.as_str()]);
        let item = |value, size| {
            let mut item = BatchItem::new("set");
            item.path = Some(path.clone().into());
            item.props = Some(Props::from_wire([("text", value), ("size", size)]));
            item
        };
        let change = item("NEW", "19pt");
        let undo = item("r1c1", "14pt");
        let single = file.apply(&change).unwrap();
        assert_eq!(text(single.file(), &cell), "NEW");
        assert_eq!(props(single.file(), &path)["size"], "19pt");
        same(single.file(), &path, &["size=19pt", "text=NEW"]);
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let batch = file.batch([&change], mode).unwrap();
            assert!(batch.file().to_bytes().unwrap() == single.file().to_bytes().unwrap());
            assert!(
                batch
                    .patch()
                    .inverse()
                    .apply(batch.file())
                    .unwrap()
                    .to_bytes()
                    .unwrap()
                    == file.to_bytes().unwrap()
            );
            let restored = file.batch([&change, &undo], mode).unwrap();
            assert_eq!(text(restored.file(), &cell), "r1c1");
            assert_eq!(props(restored.file(), &path)["size"], "14pt");
        }
    }
}

#[test]
fn cell_run_warnings_name_only_the_unsupported_assignment() {
    use litchi_ops::{
        Code, ItemResult,
        batch::{Options, Unsupported},
    };
    let file = open(DECK);
    let path = "/slide[1]/group[1]/table[1]/tr[1]/tc[1]/paragraph[1]/run[1]";
    let warn = Options::new().unsupported(Unsupported::Warn);
    for (key, value) in [
        ("LiNk", "https://example.org"),
        ("UnderLine", "double"),
        ("CoLor", "#00112244"),
        ("SiZe", "10.5pt"),
        ("FoNt", "a typeface name longer than 31 characters"),
    ] {
        let mut item = BatchItem::new("set");
        item.path = Some(path.into());
        item.props = Some(Props::from_wire([(key, value), ("text", "Kept")]));
        let err = file.apply(&item).unwrap_err();
        assert_eq!(err.code(), Code::UnsupportedProperty, "{key}: {err}");
        assert_eq!(err.property_wire(), Some(key));
        let single = file.apply_with(&item, &warn).unwrap();
        assert_eq!(single.value().warnings[0].property_wire(), Some(key));
        assert_eq!(text(single.file(), path), "Kept");
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let commit = file.batch_with([&item], &warn.mode(mode)).unwrap();
            assert!(
                matches!(commit.value(), [ItemResult::Applied(c)] if c.warnings[0].property_wire() == Some(key))
            );
            assert_eq!(text(commit.file(), path), "Kept");
        }
    }
    for key in ["text=a\nb", "size=0pt", "color=garbage"] {
        let error = file
            .set(path, super::wire_entries([key, "italic=true"]))
            .unwrap_err();
        assert_eq!(error.code(), Code::InvalidValue, "{key}: {error}");
    }
}
