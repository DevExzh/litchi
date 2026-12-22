//! Literal replacement through immutable and transactional iWork handles.
#![cfg(any(feature = "pages", feature = "numbers", feature = "keynote"))]

use litchi_ops::{BatchItem, Code, File, open_bytes, wire_props};

fn read(path: &str) -> File {
    let path = std::path::Path::new(env!("CARGO_MANIFEST_DIR"))
        .join("../../test-data/iwork")
        .join(path);
    open_bytes(std::fs::read(path).unwrap()).unwrap()
}

fn text(file: &File, path: &str) -> String {
    file.get(path)
        .unwrap()
        .view()
        .text()
        .unwrap()
        .unwrap()
        .into_owned()
}

fn replace(file: &File, target: &str, count: usize) -> File {
    let before = file.to_bytes().unwrap();
    let mut item = BatchItem::new("set");
    item.path = Some(target.into());
    item.props = Some(litchi_ops::Props::from_props(wire_props! {"find" => "draft", "replace" => "🦀", "wholeWord" => true, "matchCase" => false}).unwrap());
    let commit = file.apply(item).unwrap();
    assert_eq!(commit.value().matched(), Some(count));
    let restored = commit.patch().inverse().apply(commit.file()).unwrap();
    assert_eq!(restored.to_bytes().unwrap(), before);
    assert_eq!(file.to_bytes().unwrap(), before);
    let after = commit.file().to_bytes().unwrap();
    assert_eq!(before == after, count == 0);
    open_bytes(after).unwrap()
}

#[test]
fn cells_are_scoped_and_names_are_untouched() {
    for (path, cell) in [
        #[cfg(feature = "pages")]
        (
            "pages/body-table-catalog-native.pages",
            "/body/tbl[1]/tr[2]/tc[2]",
        ),
        #[cfg(feature = "keynote")]
        (
            "keynote/slide-table-read-native.key",
            "/slide[1]/table[1]/tr[2]/tc[2]",
        ),
        #[cfg(feature = "numbers")]
        ("numbers/basic.numbers", "/sheet[1]/table[1]/B2"),
    ] {
        let file = read(path);
        let key = if path.ends_with("numbers") {
            "value"
        } else {
            "text"
        };
        let file = file
            .set(
                cell,
                litchi_ops::Props::from_wire([(key, "Draft draft_d draft")]),
            )
            .unwrap();
        let scoped = replace(&file, cell, 2);
        let all = replace(&file, "/", 2);
        for edited in [scoped, all] {
            assert_eq!(text(&edited, cell), "🦀 draft_d 🦀");
            replace(&edited, "/", 0);
            assert_eq!(
                edited
                    .replace(cell, "🦀", "")
                    .unwrap()
                    .get(cell)
                    .unwrap()
                    .view()
                    .text()
                    .unwrap()
                    .as_deref(),
                Some(" draft_d ")
            );
        }
        assert_eq!(
            file.replace("/", "", "x").unwrap_err().code(),
            Code::InvalidValue
        );
        assert_eq!(
            file.set(
                "/",
                wire_props! {"find" => "draft", "regex" => true, "replace" => ""}
            )
            .unwrap_err()
            .code(),
            Code::UnsupportedCapability
        );
    }
}

#[cfg(feature = "pages")]
#[test]
fn body_headers_and_footers_share_one_patch() {
    let file = read("pages/basic.pages")
        .set(
            "/section[1]",
            wire_props! {"text" => "😀 Draft\ndraft draft_d"},
        )
        .unwrap()
        .set(
            "/section[1]/header[1]",
            wire_props! {"text" => "Draft title"},
        )
        .unwrap()
        .set(
            "/section[1]/footer[3]",
            wire_props! {"text" => "draft footer"},
        )
        .unwrap();
    let scoped = replace(&file, "/body/p[2]", 1);
    assert_eq!(text(&scoped, "/section[1]"), "😀 Draft\n🦀 draft_d");
    let all = replace(&file, "/", 4);
    assert_eq!(text(&all, "/section[1]"), "😀 🦀\n🦀 draft_d");
    assert_eq!(text(&all, "/section[1]/header[1]"), "🦀 title");
    assert_eq!(text(&all, "/section[1]/footer[3]"), "🦀 footer");
}

#[cfg(feature = "pages")]
#[test]
fn inline_box_and_a_thousand_matches() {
    use litchi_pages::drawable::{Point, Size};
    let file = read("pages/body-table-catalog-native.pages");
    let package = litchi_pages::Package::from_bytes(&file.to_bytes().unwrap()).unwrap();
    let mut edit = package.edit_body_media();
    edit.add_text_box(
        litchi_pages::TextPosition::ZERO,
        &"draft ".repeat(1000),
        Point { x: 30., y: 40. },
        Size {
            width: 100.,
            height: 60.,
        },
    )
    .unwrap();
    let file = open_bytes(edit.commit().unwrap().package().to_bytes().unwrap()).unwrap();
    assert!(
        replace(&file, "/", 1000)
            .text()
            .unwrap()
            .contains(&"🦀 ".repeat(1000))
    );
}

#[cfg(feature = "keynote")]
#[test]
fn title_body_and_notes_share_one_patch() {
    let package = litchi_keynote::Builder::new()
        .identity(litchi_keynote::Identity::BLANK)
        .title("Draft")
        .subtitle("draft and DRAFT")
        .notes("😀 draft")
        .build()
        .unwrap();
    let mut bytes = Vec::new();
    package.write_to(&mut bytes).unwrap();
    let file = open_bytes(bytes).unwrap();
    let scoped = replace(&file, "/slide[1]/notes", 1);
    assert_eq!(text(&scoped, "/slide[1]/placeholder[title]"), "Draft");
    let all = replace(&file, "/", 4);
    assert_eq!(text(&all, "/slide[1]/placeholder[title]"), "🦀");
    assert_eq!(text(&all, "/slide[1]/placeholder[body]"), "🦀 and 🦀");
    assert_eq!(text(&all, "/slide[1]/notes"), "😀 🦀");
}

#[cfg(feature = "numbers")]
#[test]
fn cached_formula_match_refuses_the_whole_edit() {
    let file = read("numbers/basic.numbers")
        .set("/sheet[1]/table[1]/B2", wire_props! {"value" => "draft"})
        .unwrap()
        .set(
            "/sheet[1]/table[1]/C3",
            wire_props! {"formula" => "=B2", "cachedValue" => "draft"},
        )
        .unwrap();
    let before = file.to_bytes().unwrap();
    assert_eq!(
        file.replace("/", "draft", "final").unwrap_err().code(),
        Code::UnsupportedCapability
    );
    assert_eq!(file.to_bytes().unwrap(), before);
    replace(&file, "/sheet[1]/table[1]/B2", 1);
    assert_eq!(
        file.replace("/", "Sheet", "X").unwrap().to_bytes().unwrap(),
        before
    );
}
