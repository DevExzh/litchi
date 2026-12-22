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
    let props = wire_props! {
        "find" => "draft",
        "replace" => "🦀",
        "wholeWord" => true,
        "matchCase" => false,
    };
    item.props = Some(litchi_ops::Props::from_props(props).unwrap());
    let commit = file.apply(item).unwrap();
    assert_eq!(commit.diagnostics().operations(), 1);
    assert_eq!(commit.value().matched(), Some(count));
    let restored = commit.patch().inverse().apply(commit.file()).unwrap();
    assert_eq!(restored.to_bytes().unwrap(), before);
    assert_eq!(file.to_bytes().unwrap(), before);
    let after = commit.file().to_bytes().unwrap();
    assert_eq!(
        commit.patch().apply(&restored).unwrap().to_bytes().unwrap(),
        after
    );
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
            "keynote/table-discovery.key",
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
            let deleted = edited.replace(cell, "🦀", "").unwrap();
            assert_eq!(text(&deleted, cell), " draft_d ");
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

#[cfg(any(feature = "keynote", feature = "pages"))]
#[test]
fn table_search_skips_the_displayed_formula_result() {
    let check = |fixture, path: &str, value: &str| {
        let file = read(fixture);
        assert_eq!(text(&file, path), value);
        let before = file.to_bytes().unwrap();
        assert_eq!(
            file.replace(path, value, "final")
                .unwrap()
                .to_bytes()
                .unwrap(),
            before
        );
    };
    #[cfg(feature = "pages")]
    check(
        "pages/body-table-read-native.pages",
        "/body/tbl[1]/tr[4]/tc[2]",
        "5.5",
    );
    #[cfg(feature = "keynote")]
    check(
        "keynote/slide-table-read-native.key",
        "/slide[1]/table[1]/tr[2]/tc[4]",
        "13.5",
    );
}

#[cfg(feature = "numbers")]
#[test]
fn cached_formula_matches_are_skipped() {
    let file = read("numbers/formula-events-native.numbers");
    let before = file.to_bytes().unwrap();
    assert_eq!(
        file.replace("/", "北京", "final")
            .unwrap()
            .to_bytes()
            .unwrap(),
        before
    );
    assert_eq!(file.to_bytes().unwrap(), before);
    assert_eq!(
        file.replace("/", "Sheet", "X").unwrap().to_bytes().unwrap(),
        before
    );
    let file = read("numbers/literal-if.numbers");
    let result = file.replace("/", "e", "X").unwrap();
    assert_eq!(
        text(&file, "/sheet[1]/table[1]/C2"),
        text(&result, "/sheet[1]/table[1]/C2")
    );
    assert_eq!(text(&result, "/sheet[1]/table[1]/F2"), "rXady");
}

#[cfg(feature = "pages")]
#[test]
fn cross_run_replacement_keeps_the_first_style_and_the_gap() {
    use litchi_pages::section::text_style::CharacterProperties;
    use litchi_pages::{Package, TextSpan};

    let file = read("pages/basic.pages")
        .set("/section[1]", wire_props! {"text" => "draft plain draft"})
        .unwrap();
    let package = Package::from_bytes(&file.to_bytes().unwrap()).unwrap();
    let mut style = CharacterProperties::new();
    style.bold = Some(true);
    let mut edit = package.edit_section_text_style(0).unwrap();
    edit.set(TextSpan::from_utf16_indexes(0, 2).unwrap(), style)
        .unwrap();
    let styled = open_bytes(edit.commit().unwrap().package().to_bytes().unwrap()).unwrap();
    let result = replace(&styled, "/body", 2);
    let package = Package::from_bytes(&result.to_bytes().unwrap()).unwrap();
    let runs = package.section_text_runs(0).unwrap();
    assert_eq!(text(&result, "/body/p[1]"), "🦀 plain 🦀");
    assert_eq!(runs[0].span(), TextSpan::from_utf16_indexes(0, 2).unwrap());
    assert_eq!(runs[0].style().bold, Some(true));
    assert_eq!(runs[1].span(), TextSpan::from_utf16_indexes(2, 11).unwrap());
    assert_ne!(runs[1].style().bold, Some(true));
}

#[cfg(feature = "pages")]
#[test]
fn protected_note_match_aborts_body_replacement() {
    let file = read("pages/basic.pages")
        .set("/body/p[1]", wire_props! {"text" => "draft"})
        .unwrap()
        .add(
            "/body/p[1]",
            litchi_ops::NewNode::wire("footnote").prop(litchi_ops::Key::wire("text"), "draft note"),
        )
        .unwrap()
        .file;
    let before = file.to_bytes().unwrap();
    assert_eq!(
        file.replace("/", "draft", "final").unwrap_err().code(),
        Code::UnsupportedCapability
    );
    assert_eq!(file.to_bytes().unwrap(), before);
    let scoped = replace(&file, "/body", 1);
    assert_eq!(text(&scoped, "/body/p[1]"), "🦀");
    assert_eq!(text(&scoped, "/footnotes/footnote[1]"), "draft note");
}

#[cfg(feature = "pages")]
mod page_numbers {
    use super::*;
    use litchi_pages::{
        Package, TextPosition,
        number_attachment::{Target, TextNumberAttachmentKind, TextNumberAttachmentSettings},
    };

    fn numbered(target: Target<'_>) -> File {
        let file = read("pages/basic.pages")
            .set("/section[1]", wire_props! {"text"=>"aa draft bb tail"})
            .unwrap()
            .set(
                "/section[1]/footer[2]",
                wire_props! {"text" => "draft of draft"},
            )
            .unwrap();
        let package = Package::from_bytes(&file.to_bytes().unwrap()).unwrap();
        let mut edit = package.edit_number_attachments(target).unwrap();
        edit.insert(
            TextPosition::from_utf16_index(if matches!(target, Target::Body) { 2 } else { 6 })
                .unwrap(),
            TextNumberAttachmentSettings::new(TextNumberAttachmentKind::PageNumber),
        )
        .unwrap();
        open_bytes(edit.commit().unwrap().package().to_bytes().unwrap()).unwrap()
    }
    #[test]
    fn body_number_is_a_match_boundary() {
        let file = numbered(Target::Body);
        let after = replace(&file, "/body", 1);
        assert_eq!(text(&after, "/body/p[1]"), "aa 🦀 bb tail");
    }
    #[test]
    fn page_number_moves_with_footer_text() {
        let target = Target::HeaderFooter(litchi_pages::HeaderFooterSelector::index(
            0,
            litchi_pages::Template::First,
            litchi_pages::Kind::Footer,
            1,
        ));
        let file = numbered(target);
        let after = replace(&file, "/section[1]/footer[2]", 2);
        let package = Package::from_bytes(&after.to_bytes().unwrap()).unwrap();
        assert_eq!(
            package.number_attachments(target).unwrap()[0].position(),
            TextPosition::from_utf16_index(3).unwrap()
        );
    }
}

#[cfg(feature = "pages")]
mod pages_objects {
    use super::*;
    use litchi_pages::{
        DrawableSelector, Package, TextPosition,
        drawable::{Point, Size, annotation::TextRange},
    };
    fn body() -> Package {
        let file = read("pages/basic.pages")
            .set("/section[1]", wire_props! {"text" => "aa draft bb tail"})
            .unwrap();
        Package::from_bytes(&file.to_bytes().unwrap()).unwrap()
    }
    fn opened(package: &Package) -> File {
        open_bytes(package.to_bytes().unwrap()).unwrap()
    }
    #[test]
    fn comments_and_bookmarks_are_never_stretched_or_reported_as_corrupt() {
        use litchi_pages::bookmark::{Name, Settings};
        let p = body();
        let mut edit = p.edit_body_media();
        edit.add_text_box(
            TextPosition::ZERO,
            "aa draft bb tail",
            Point { x: 30., y: 40. },
            Size {
                width: 100.,
                height: 60.,
            },
        )
        .unwrap();
        let boxed = edit.commit().unwrap().into_package();
        let mut edit = boxed
            .edit_body_drawable_annotations(DrawableSelector::text_box(0))
            .unwrap();
        let span = TextRange::from_utf16_indexes(3, 8).unwrap();
        edit.add_comment(span, "note").unwrap();
        let annotated = opened(edit.commit().unwrap().package());
        let mut edit = p.edit_body_bookmarks().unwrap();
        edit.add(span, Settings::new().with_name(Name::new("Intro").unwrap()))
            .unwrap();
        let bookmarked = opened(edit.commit().unwrap().package());
        for (file, object, location) in [
            (annotated, "comment", "box"),
            (bookmarked, "bookmark", "section"),
        ] {
            for (from, to) in [("a dr", "x"), ("ft b", "x"), ("draft", "")] {
                let error = file.replace("/", from, to).unwrap_err();
                assert_eq!(error.code(), Code::UnsupportedCapability, "{error}");
                let message = error.to_string().to_lowercase();
                assert!(
                    message.contains(object) && message.contains(location),
                    "{message}"
                );
            }
            assert!(file.replace("/", "aa ", "").is_ok());
        }
    }
    #[test]
    fn deleting_the_whole_bold_run_and_crossing_it_use_first_style() {
        let package = body();
        for (start, end, to) in [(3, 8, ""), (4, 7, "new"), (5, 8, "new"), (3, 6, "new")] {
            let mut style = litchi_pages::section::text_style::CharacterProperties::new();
            style.bold = Some(true);
            let mut edit = package.edit_section_text_style(0).unwrap();
            edit.set(
                litchi_pages::TextSpan::from_utf16_indexes(start, end).unwrap(),
                style,
            )
            .unwrap();
            let file = opened(edit.commit().unwrap().package());
            let after = file.replace("/", "draft", to).unwrap();
            let reopened = Package::from_bytes(&after.to_bytes().unwrap()).unwrap();
            assert_eq!(
                reopened.section_text(0).unwrap(),
                format!("aa {to} bb tail")
            );
            let runs = reopened.section_text_runs(0).unwrap();
            let bold = |at| {
                runs.iter()
                    .find(|run| {
                        run.span().start().utf16_index() <= at
                            && run.span().end().utf16_index() > at
                    })
                    .unwrap()
                    .style()
                    .bold
                    == Some(true)
            };
            assert_eq!(bold(3), start == 3 && !to.is_empty());
            assert!(!bold(3 + to.len() as u32));
        }
    }
}

#[cfg(feature = "pages")]
#[test]
fn floating_drawings_name_the_uneditable_target() {
    let file = read("pages/floating-text.pages");
    for (needle, position) in [("TEXT_BOX", 1), ("SHAPE", 2)] {
        let err = file.replace("/", needle, "x").unwrap_err();
        assert_eq!(err.code(), Code::UnsupportedCapability);
        assert!(
            err.to_string().contains(&format!("/drawing[{position}]")),
            "{err}"
        );
    }
}

#[cfg(feature = "numbers")]
#[test]
fn numbers_sheet_text_boxes_are_separate_from_cells() {
    use litchi_numbers::sheet::drawable::{DrawableSelector, Geometry, Point, Size};
    let file = read("numbers/basic.numbers");
    let package = litchi_numbers::Package::from_bytes(&file.to_bytes().unwrap()).unwrap();
    let mut edit = package.edit_sheet_drawables(0).unwrap();
    edit.add_text_box(
        Geometry::new(
            Point { x: 40., y: 60. },
            Size {
                width: 200.,
                height: 50.,
            },
        ),
        "draft box",
    )
    .unwrap();
    let file = open_bytes(edit.commit().unwrap().into_package().to_bytes().unwrap()).unwrap();
    replace(&file, "/sheet[1]/table[1]", 0);
    let after = replace(&file, "/sheet[1]", 1);
    let package = litchi_numbers::Package::from_bytes(&after.to_bytes().unwrap()).unwrap();
    assert_eq!(
        package
            .sheet_drawable_plain_text(0, DrawableSelector::text_box(0))
            .unwrap(),
        "🦀 box"
    );
}

#[cfg(feature = "keynote")]
#[test]
fn keynote_shapes_are_searchable_in_their_own_scope_and_in_slides() {
    let file = read("keynote/multi-slide.key");
    let path = "/slide[1]/shape[1]";
    for target in ["/", "/slide[1]", path, "/slide[1]/shape[1]/paragraph[1]"] {
        let result = file.replace(target, "2026-08-07", "updated").unwrap();
        assert_eq!(text(&result, path), "updated");
    }
    let added = file
        .add(
            "/slide[1]",
            litchi_ops::NewNode::wire("textbox")
                .prop(litchi_ops::Key::wire("text"), "draft and draft")
                .prop(litchi_ops::Key::wire("x"), "1in")
                .prop(litchi_ops::Key::wire("y"), "1in")
                .prop(litchi_ops::Key::wire("width"), "3in")
                .prop(litchi_ops::Key::wire("height"), "1in"),
        )
        .unwrap();
    assert_eq!(
        text(&replace(&added.file, "/", 2), &added.path.to_string()),
        "🦀 and 🦀"
    );
}
