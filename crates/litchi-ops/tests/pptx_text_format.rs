//! Unified PPTX rich text writes: run and paragraph
//! formatting, paragraph/run/cell text and table-cell fill, through both
//! native owner routes, read back through `get` and after a byte round trip.
#![cfg(feature = "pptx")]

use litchi_ops::{Code, File, OpenOptions, PropValue, SourceMode, props};

const RUN: &str = "/slide[1]/shape[1]/paragraph[1]/run[1]";
const PARAGRAPH: &str = "/slide[1]/shape[1]/paragraph[1]";
const CELL: &str = "/slide[1]/table[1]/tr[2]/tc[1]";

fn fixture() -> Vec<u8> {
    let mut builder = litchi_pptx::builder::Builder::new().unwrap();
    builder
        .presentation()
        .unwrap()
        .add_slide()
        .unwrap()
        .add_text_box("alpha", 0, 0, 1_828_800, 914_400);
    let package = builder.build().unwrap();
    let mut edit = package.edit().unwrap();
    edit.add_table(
        0usize,
        &[
            vec!["a1".to_owned(), "b1".to_owned()],
            vec!["a2".to_owned(), "b2".to_owned()],
        ],
        (0, 1_000_000, 2_000_000, 600_000),
    )
    .unwrap();
    edit.commit().unwrap().into_package().to_bytes().unwrap()
}

fn open(bytes: &[u8], eager: bool) -> File {
    litchi_ops::open_bytes_with(
        bytes.to_vec(),
        &OpenOptions::new().source_mode(if eager {
            SourceMode::Eager
        } else {
            SourceMode::Auto
        }),
    )
    .unwrap()
}

fn reopen(file: &File, eager: bool) -> File {
    open(&file.to_bytes().unwrap(), eager)
}

fn prop(file: &File, path: &str, key: &str) -> Option<String> {
    let node = file.get(path).unwrap();
    node.view()
        .format()
        .unwrap()
        .find(|property| property.key() == key)
        .map(|property| property.value().to_string())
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

#[test]
fn run_formatting_reads_back_on_both_owners() {
    let bytes = fixture();
    for eager in [false, true] {
        let file = open(&bytes, eager);
        let updated = file
            .set(
                RUN,
                props! {
                    litchi_ops::Key::wire("bold") => true,
                    litchi_ops::Key::wire("italic") => true,
                    litchi_ops::Key::wire("size") => "24pt",
                    litchi_ops::Key::wire("color") => "1F4E79",
                    litchi_ops::Key::wire("font.latin") => "Georgia",
                },
            )
            .unwrap();
        for file in [&updated, &reopen(&updated, eager)] {
            assert_eq!(prop(file, RUN, "bold").as_deref(), Some("true"), "{eager}");
            assert_eq!(prop(file, RUN, "italic").as_deref(), Some("true"));
            assert_eq!(prop(file, RUN, "size").as_deref(), Some("24pt"));
            assert_eq!(prop(file, RUN, "color").as_deref(), Some("#1F4E79"));
            assert_eq!(prop(file, RUN, "font.latin").as_deref(), Some("Georgia"));
            assert_eq!(text(file, RUN), "alpha");
        }
        // The source handle is unchanged.
        assert_eq!(prop(&file, RUN, "bold"), None);
        // Null removes the local property.
        let cleared = updated
            .set(
                RUN,
                props! { litchi_ops::Key::wire("bold") => PropValue::Null, litchi_ops::Key::wire("font") => PropValue::Null },
            )
            .unwrap();
        assert_eq!(prop(&cleared, RUN, "bold"), None);
        assert_eq!(prop(&cleared, RUN, "font.latin"), None);
        assert_eq!(prop(&cleared, RUN, "italic").as_deref(), Some("true"));
        // Run text keeps the formatting.
        let retexted = updated
            .set(RUN, props! { litchi_ops::Key::wire("text") => "omega" })
            .unwrap();
        assert_eq!(text(&retexted, RUN), "omega");
        assert_eq!(prop(&retexted, RUN, "bold").as_deref(), Some("true"));
    }
}

#[test]
fn paragraph_text_alignment_and_shape_level_formatting() {
    let bytes = fixture();
    for eager in [false, true] {
        let file = open(&bytes, eager);
        let updated = file
            .set(
                PARAGRAPH,
                props! { litchi_ops::Key::wire("text") => "new words", litchi_ops::Key::wire("align") => "center", litchi_ops::Key::wire("bold") => true },
            )
            .unwrap();
        let reread = reopen(&updated, eager);
        assert_eq!(text(&reread, PARAGRAPH), "new words");
        assert_eq!(prop(&reread, PARAGRAPH, "align").as_deref(), Some("center"));
        assert_eq!(prop(&reread, RUN, "bold").as_deref(), Some("true"));

        let shaped = file
            .set(
                "/slide[1]/shape[1]",
                props! { litchi_ops::Key::wire("italic") => true, litchi_ops::Key::wire("size") => "18pt", litchi_ops::Key::wire("align") => "right" },
            )
            .unwrap();
        assert_eq!(prop(&shaped, RUN, "italic").as_deref(), Some("true"));
        assert_eq!(
            prop(&shaped, "/slide[1]/shape[1]", "size").as_deref(),
            Some("18pt")
        );
        assert_eq!(prop(&shaped, PARAGRAPH, "align").as_deref(), Some("right"));

        // Shape text and formatting stage in one native edit.
        let mixed = file
            .set(
                "/slide[1]/shape[1]",
                props! { litchi_ops::Key::wire("text") => "both", litchi_ops::Key::wire("bold") => true },
            )
            .unwrap();
        assert_eq!(text(&mixed, "/slide[1]/shape[1]"), "both");
        assert_eq!(prop(&mixed, RUN, "bold").as_deref(), Some("true"));
    }
}

#[test]
fn table_cell_text_and_fill() {
    let bytes = fixture();
    for eager in [false, true] {
        let file = open(&bytes, eager);
        assert_eq!(prop(&file, CELL, "fill"), None);
        let updated = file
            .set(
                CELL,
                props! { litchi_ops::Key::wire("text") => "changed", litchi_ops::Key::wire("fill") => "FFEE00", litchi_ops::Key::wire("bold") => true },
            )
            .unwrap();
        let reread = reopen(&updated, eager);
        assert_eq!(text(&reread, CELL), "changed");
        assert_eq!(prop(&reread, CELL, "fill").as_deref(), Some("#FFEE00"));
        assert_eq!(
            prop(&reread, "/slide[1]/table[1]/tr[1]/tc[1]", "fill"),
            None
        );
        assert_eq!(text(&reread, "/slide[1]/table[1]/tr[1]/tc[2]"), "b1");
        let cleared = updated
            .set(
                CELL,
                props! { litchi_ops::Key::wire("fill") => PropValue::Null },
            )
            .unwrap();
        assert_eq!(prop(&cleared, CELL, "fill"), None);
    }
}

#[test]
fn query_fans_out_over_every_run() {
    let bytes = fixture();
    let file = open(&bytes, false);
    let query = litchi_core::selector::Query::parse("slide[1] run")
        .unwrap()
        .with_scope(litchi_core::selector::Scope::Path(Box::new(
            litchi_core::selector::Path::parse("/").unwrap(),
        )));
    let updated = file
        .set(query, props! { litchi_ops::Key::wire("italic") => true })
        .unwrap();
    assert_eq!(prop(&updated, RUN, "italic").as_deref(), Some("true"));
    assert_eq!(
        prop(&updated, "/slide[1]/table[1]/tr[1]/tc[1]", "fill"),
        None,
        "cells are not runs of a shape"
    );
}

#[test]
fn typed_refusals_leave_the_handle_unchanged() {
    let bytes = fixture();
    let file = open(&bytes, false);
    let before = file.to_bytes().unwrap();
    let code = |result: litchi_ops::Result<File>| result.err().map(|error| error.code());
    assert_eq!(
        code(file.set(RUN, props! { litchi_ops::Key::wire("fill") => "FF0000" })),
        Some(Code::UnsupportedProperty)
    );
    assert_eq!(
        code(file.set(RUN, props! { litchi_ops::Key::wire("size") => "0.5pt" })),
        Some(Code::InvalidValue)
    );
    assert_eq!(
        code(file.set(RUN, props! { litchi_ops::Key::wire("color") => "accent1" })),
        Some(Code::UnsupportedProperty)
    );
    assert_eq!(
        code(file.set(
            "/slide[1]/shape[1]/paragraph[9]",
            props! { litchi_ops::Key::wire("bold") => true }
        )),
        Some(Code::PathNotFound)
    );
    assert_eq!(
        code(file.set(RUN, props! { litchi_ops::Key::wire("text") => "a\nb" })),
        Some(Code::InvalidValue)
    );
    assert_eq!(file.to_bytes().unwrap(), before);
}

#[test]
fn edit_closure_composes_text_writes_atomically() {
    let bytes = fixture();
    for eager in [false, true] {
        let file = open(&bytes, eager);
        let updated = file
            .edit(|edit| {
                edit.set(RUN, props! { litchi_ops::Key::wire("bold") => true })?;
                edit.set(CELL, props! { litchi_ops::Key::wire("fill") => "00FF00" })?;
                Ok(())
            })
            .unwrap()
            .into_file();
        assert_eq!(prop(&updated, RUN, "bold").as_deref(), Some("true"));
        assert_eq!(prop(&updated, CELL, "fill").as_deref(), Some("#00FF00"));
        let failed = file.edit(|edit| {
            edit.set(RUN, props! { litchi_ops::Key::wire("bold") => true })?;
            // A transformed theme colour is not writable.
            edit.set(
                CELL,
                props! { litchi_ops::Key::wire("fill") => "accent1+lumMod75" },
            )?;
            Ok(())
        });
        assert!(failed.is_err());
        assert_eq!(prop(&file, RUN, "bold"), None);
    }
}

#[test]
fn paragraph_character_and_frame_properties_survive_reopen() {
    use litchi_ops::props::wire_entries;

    for eager in [false, true] {
        let file = open(&fixture(), eager);
        let updated = file
            .set(
                "/slide[1]/shape[1]",
                wire_entries(
                    &[
                        "font.ea=Noto Sans",
                        "font.cs=Amiri",
                        "highlight=FFC000",
                        "cap=small",
                        "spacing=-0.25",
                        "kern=1200",
                        "lang=ar-SA",
                        "indent=-3pt",
                        "marginLeft=12pt",
                        "marginRight=4pt",
                        "list=numbered",
                        "direction=rtl",
                        "lineSpacing=1.25x",
                        "spaceBefore=6pt",
                        "spaceAfter=3pt",
                        "autoFit=normal",
                        "fontScale=75%",
                        "lnSpcReduction=20%",
                        "textDirection=vertical270",
                        "valign=center",
                        "wrap=false",
                        "columns=2",
                        "margin=1pt,2pt,3pt,4pt",
                    ][..],
                ),
            )
            .unwrap();
        let updated = updated
            .set(RUN, wire_entries(&["baseline=-12.345%"][..]))
            .unwrap();
        let updated = updated
            .set(CELL, wire_entries(&["direction=rtl", "spaceAfter=4pt"][..]))
            .unwrap();
        let reloaded = reopen(&updated, eager);
        for f in [&updated, &reloaded] {
            for (key, expected) in [
                ("font.ea", "Noto Sans"),
                ("font.cs", "Amiri"),
                ("highlight", "#FFC000"),
                ("cap", "small"),
                ("spacing", "-0.25"),
                ("kern", "1200"),
                ("lang", "ar-SA"),
                ("baseline", "-12.35%"),
            ] {
                assert_eq!(prop(f, RUN, key).as_deref(), Some(expected), "{key}");
            }
            for (key, expected) in [
                ("indent", "-3pt"),
                ("marginLeft", "12pt"),
                ("marginRight", "4pt"),
                ("list", "numbered"),
                ("direction", "rtl"),
                ("lineSpacing", "1.25x"),
                ("spaceBefore", "6pt"),
                ("spaceAfter", "3pt"),
            ] {
                assert_eq!(prop(f, PARAGRAPH, key).as_deref(), Some(expected), "{key}");
            }
            for (key, expected) in [
                ("autoFit", "normal"),
                ("fontScale", "75%"),
                ("lnSpcReduction", "20%"),
                ("textDirection", "vertical270"),
                ("valign", "center"),
                ("wrap", "false"),
                ("columns", "2"),
                ("margin", "1pt,2pt,3pt,4pt"),
            ] {
                assert_eq!(
                    prop(f, "/slide[1]/shape[1]", key).as_deref(),
                    Some(expected),
                    "{key}"
                );
            }
            for (key, expected) in [
                ("direction", "rtl"),
                ("spaceAfter", "4pt"),
                ("wrap", "true"),
            ] {
                assert_eq!(prop(f, CELL, key).as_deref(), Some(expected), "{key}");
            }
        }
        let before = file.to_bytes().unwrap();
        let unwrapped = file
            .set(CELL, wire_entries(&["spaceAfter=4pt", "wrap=false"][..]))
            .unwrap();
        assert_eq!(
            prop(&reopen(&unwrapped, eager), CELL, "wrap").as_deref(),
            Some("false")
        );
        assert_eq!(file.to_bytes().unwrap(), before);
        for bad in [
            &["autoFit=shape", "fontScale=70%"][..],
            &["fontScale=101%"],
            &["fontScale=0.9%"],
            &["list=unknown"],
            &["margin=1pt,2pt,3pt"],
            &["columns=17"],
            &["spacing=4001"],
            &["kern=-1"],
            &["indent=999in"],
            &["lineSpacing=133x"],
            &["font=Arial", "font.ea=Calibri"],
        ] {
            let target = "/slide[1]/shape[1]";
            let error = file
                .set(target, wire_entries(bad))
                .expect_err("invalid assignment");
            assert_eq!(error.code(), Code::InvalidValue, "{bad:?} {error}");
            assert_eq!(file.to_bytes().unwrap(), before);
        }
    }
}

#[test]
fn table_style_and_root_theme_use_named_properties() {
    use litchi_ops::props::wire_entries;
    for eager in [false, true] {
        let file = open(&fixture(), eager);
        let f = file
            .set(
                "/",
                wire_entries(
                    &[
                        "theme.color.accent1=336699",
                        "theme.font.major.latin=Georgia",
                        "title=Deck",
                    ][..],
                ),
            )
            .unwrap();
        let f = f
            .set(
                "/slide[1]/table[1]",
                wire_entries(&["style=medium2-accent1", "firstRow=true", "x=1in"][..]),
            )
            .unwrap();
        let f = reopen(&f, eager);
        assert_eq!(prop(&f, "/theme", "accent1").as_deref(), Some("#336699"));
        assert_eq!(
            prop(&f, "/", "theme.font.major.latin").as_deref(),
            Some("Georgia")
        );
        assert_eq!(prop(&f, "/", "title").as_deref(), Some("Deck"));
        assert_eq!(prop(&f, "/slide[1]/table[1]", "style"), None);
        let pkg =
            litchi_opc::OpcPackage::from_bytes(&f.to_bytes().unwrap(), Default::default()).unwrap();
        let slide = pkg
            .get_part(&litchi_opc::PackURI::new("/ppt/slides/slide1.xml").unwrap())
            .unwrap();
        assert!(
            std::str::from_utf8(slide.blob())
                .unwrap()
                .contains("{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}")
        );
        assert_eq!(
            prop(&f, "/slide[1]/table[1]", "x").as_deref(),
            Some("2.54cm")
        );
        // The grid sets a table's size, so its frame extent is not writable.
        assert_eq!(
            f.set("/slide[1]/table[1]", wire_entries(&["width=4in"][..]))
                .err()
                .unwrap()
                .code(),
            Code::UnsupportedProperty
        );
        for (path, bad) in [
            ("/", "theme.color.lt1=accent2"),
            ("/slide[1]/table[1]", "style=missing"),
        ] {
            assert_eq!(
                f.set(path, wire_entries(&[bad][..])).err().unwrap().code(),
                Code::InvalidValue
            );
        }
    }
}

#[test]
fn drawing_names_and_text_properties_commit_together() {
    use litchi_ops::props::wire_entries;
    for eager in [false, true] {
        let file = open(&fixture(), eager);
        let revised = file
            .edit(|tx| {
                tx.set(
                    "/slide[1]/shape[1]",
                    wire_entries(&["name=Title box", "alt=A heading"][..]),
                )?;
                tx.set(
                    "/slide[1]/shape[1]",
                    wire_entries(&["spaceBefore=8pt", "direction=rtl"][..]),
                )?;
                tx.set(RUN, wire_entries(&["highlight=33AAFF"][..]))?;
                Ok(())
            })
            .unwrap()
            .into_file();
        let reopened = reopen(&revised, eager);
        assert_eq!(
            prop(&reopened, "/slide[1]/shape[1]", "name").as_deref(),
            Some("Title box")
        );
        assert_eq!(
            prop(&reopened, PARAGRAPH, "spaceBefore").as_deref(),
            Some("8pt")
        );
        assert_eq!(
            prop(&reopened, RUN, "highlight").as_deref(),
            Some("#33AAFF")
        );
        let before = file.to_bytes().unwrap();
        assert!(
            file.edit(|tx| {
                tx.set("/slide[1]/shape[1]", wire_entries(&["name=Title box"][..]))?;
                tx.set(PARAGRAPH, wire_entries(&["level=30"][..]))?;
                Ok(())
            })
            .is_err()
        );
        assert_eq!(before, file.to_bytes().unwrap());
    }
}

#[test]
fn root_theme_edit_preserves_an_unreadable_supplemental_typeface() {
    use std::io::{Cursor, Read};
    let bytes = include_bytes!("../../../test-data/ooxml/pptx/sample.pptx");
    for eager in [false, true] {
        let file = open(bytes, eager);
        assert_eq!(file.get("/theme").err().unwrap().code(), Code::InvalidValue);
        let edited = file
            .set(
                "/",
                props! {litchi_ops::Key::wire("theme.font.major.latin")=>"Georgia"},
            )
            .unwrap();
        assert_eq!(
            reopen(&edited, eager).get("/theme").err().unwrap().code(),
            Code::InvalidValue
        );
        let mut zip = zip::ZipArchive::new(Cursor::new(edited.to_bytes().unwrap())).unwrap();
        let mut theme = String::new();
        zip.by_name("ppt/theme/theme1.xml")
            .unwrap()
            .read_to_string(&mut theme)
            .unwrap();
        assert!(theme.contains(r#"<a:latin typeface="Georgia""#));
        assert!(theme.contains("script=\"Grek\" typeface=\"\""));
    }
}

#[test]
fn setting_the_existing_frame_name_is_a_noop() {
    let path = std::path::Path::new(env!("CARGO_MANIFEST_DIR"))
        .join("../../test-data/ooxml/pptx/shapes.pptx");
    let bytes = std::fs::read(path).unwrap();
    for eager in [false, true] {
        let file = open(&bytes, eager);
        let commit = file
            .edit(|edit| {
                edit.set(
                    "/slide[1]/shape[1]",
                    props! {
                        litchi_ops::Key::wire("name") => "TextBox 3"
                    },
                )
            })
            .unwrap();
        assert!(!commit.diagnostics().changed());
        assert!(commit.patch().is_noop());
    }
}

#[test]
fn invalid_frame_coordinates_name_the_offending_axis() {
    let path = std::path::Path::new(env!("CARGO_MANIFEST_DIR"))
        .join("../../test-data/ooxml/pptx/shapes.pptx");
    let bytes = std::fs::read(path).unwrap();
    for eager in [false, true] {
        let file = open(&bytes, eager);
        for (axis, value) in [
            ("x", "27273042316901emu"),
            ("y", "-27273042329601emu"),
            ("width", "27273042316901emu"),
        ] {
            let error = file
                .set(
                    "/slide[1]/connector[1]",
                    props! { litchi_ops::Key::wire(axis) => value },
                )
                .unwrap_err();
            assert_eq!(error.code(), Code::InvalidValue);
            assert_eq!(error.property_wire(), Some(axis));
        }
        assert_eq!(file.to_bytes().unwrap(), bytes);
    }
}

#[test]
fn list_categories_preserve_numbering_punctuation_and_character_glyphs_on_reapplication() {
    for (scheme, category) in [
        ("arabicParenR", "numbered"),
        ("romanLcParenBoth", "romanLc"),
        ("○", "bullet"),
        ("➤", "arrow"),
    ] {
        let source = open(&fixture(), false);
        let edited = source
            .set(
                "/slide[1]/shape[1]",
                props! { litchi_ops::Key::wire("list") => scheme },
            )
            .unwrap();
        let reopened = reopen(&edited, false);
        let value = prop(&reopened, PARAGRAPH, "list").unwrap();
        assert_eq!(value, category);
        let bytes = reopened.to_bytes().unwrap();
        let package = litchi_opc::OpcPackage::from_bytes(&bytes, Default::default()).unwrap();
        let xml = package
            .get_part(&litchi_opc::PackURI::new("/ppt/slides/slide1.xml").unwrap())
            .unwrap()
            .blob();
        assert!(std::str::from_utf8(xml).unwrap().contains(scheme));
        let again = reopened
            .set(
                "/slide[1]/shape[1]",
                props! {litchi_ops::Key::wire("list") => category},
            )
            .unwrap();
        assert!(again.to_bytes().unwrap() == bytes);
    }
}

#[test]
fn cell_text_and_border_report_a_combination_conflict() {
    use litchi_ops::batch::{Options, Unsupported};
    let border = "Border.Left=2pt dash FF0000";
    let file = open(&fixture(), false);
    for fields in [[border, "text=New"], ["text=New", border]] {
        let err = file.set(CELL, props::wire_entries(fields)).unwrap_err();
        assert_eq!(err.code(), Code::UnsupportedProperty);
        assert_eq!(err.property_wire(), Some("Border.Left"));
        assert!(err.message().contains("separately from replacement text"));
        let mut item = litchi_ops::BatchItem::new("set");
        item.path = Some(CELL.into());
        item.props = Some(litchi_ops::Props::from_wire(
            fields.map(|s| s.split_once('=').unwrap()),
        ));
        let warn = Options::new().unsupported(Unsupported::Warn);
        let changed = file.apply_with(item, &warn).unwrap();
        assert_eq!(text(changed.file(), CELL), "New");
        assert_eq!(
            changed.value().warnings[0].property_wire(),
            Some("Border.Left")
        );
    }
}

#[test]
fn cell_borders_orientation_and_baseline_round_trip() {
    use litchi_ops::props::wire_entries;
    for eager in [false, true] {
        let file = open(&fixture(), eager);
        let changed = file
            .set(
                CELL,
                wire_entries(
                    &[
                        "border=2pt dash FF0000",
                        "border.tl2br=single;8;0000FF",
                        "border.tr2bl=none",
                        "textDirection=vertical270",
                        "baseline=30%",
                    ][..],
                ),
            )
            .unwrap();
        let changed = reopen(&changed, eager);
        for (k, v) in [
            ("border.all", "2pt dash #FF0000"),
            ("border.left", "2pt dash #FF0000"),
            ("border.right", "2pt dash #FF0000"),
            ("border.top", "2pt dash #FF0000"),
            ("border.bottom", "2pt dash #FF0000"),
            ("border.tl2br", "1pt solid #0000FF"),
            ("border.tr2bl", "none"),
            ("textDirection", "vertical270"),
            ("baseline", "30%"),
        ] {
            assert_eq!(prop(&changed, CELL, k).as_deref(), Some(v), "{k}");
        }
        let mixed = changed
            .set(CELL, wire_entries(&["border.top=1pt dot 000000"][..]))
            .unwrap();
        assert_eq!(prop(&mixed, CELL, "border.all"), None);
        let cleared = mixed
            .set(
                CELL,
                props! {litchi_ops::Key::wire("border.top") => PropValue::Null},
            )
            .unwrap();
        assert_eq!(prop(&reopen(&cleared, eager), CELL, "border.top"), None);
        for assignments in [
            ["border.all=none", "border.left=2pt dash #FF0000"],
            ["border.left=2pt dash #FF0000", "border.all=none"],
        ] {
            let next = changed.set(CELL, wire_entries(&assignments[..])).unwrap();
            assert_eq!(
                prop(&next, CELL, "border.left").as_deref(),
                Some("2pt dash #FF0000")
            );
            assert_eq!(prop(&next, CELL, "border.top").as_deref(), Some("none"));
            assert_eq!(
                next.set(CELL, wire_entries(&assignments[..]))
                    .unwrap()
                    .to_bytes()
                    .unwrap(),
                next.to_bytes().unwrap()
            );
        }
        for bad in [
            &["border.top=2000pt solid FF0000"][..],
            &["border.bottom=1pt dash FF0000 extra"],
        ] {
            let before = changed.to_bytes().unwrap();
            assert_eq!(
                changed.set(CELL, wire_entries(bad)).unwrap_err().code(),
                Code::InvalidValue
            );
            assert_eq!(changed.to_bytes().unwrap(), before);
        }
    }
}

#[test]
fn table_grid_dimensions_update_cells_and_frame_together() {
    use litchi_ops::props::wire_entries;
    let table = "/slide[1]/table[1]";
    for eager in [false, true] {
        let file = open(&fixture(), eager);
        let changed = file
            .set(
                table,
                wire_entries(
                    &[
                        "colWidths=1in;2in",
                        "rowHeight=1in",
                        "alt=Quarterly results",
                        "border.horizontal=2pt solid 00FF00",
                        "border.vertical=single;8;0000FF",
                    ][..],
                ),
            )
            .unwrap();
        let changed = reopen(&changed, eager);
        for (key, value) in [
            ("width", "7.62cm"),
            ("height", "5.08cm"),
            ("rowHeight", "2.54cm"),
            ("colWidths", "2.54cm,5.08cm"),
            ("alt", "Quarterly results"),
            ("border.horizontal", "2pt solid #00FF00"),
            ("border.vertical", "1pt solid #0000FF"),
        ] {
            assert_eq!(prop(&changed, table, key).as_deref(), Some(value), "{key}");
        }
        assert_eq!(
            prop(&changed, "/slide[1]/table[1]/tr[2]", "height").as_deref(),
            Some("2.54cm")
        );
        assert_eq!(
            prop(&changed, "/slide[1]/table[1]/col[2]", "width").as_deref(),
            Some("5.08cm")
        );
        for (key, val) in [
            ("border.top", "2pt solid #00FF00"),
            ("border.right", "1pt solid #0000FF"),
        ] {
            assert_eq!(prop(&changed, CELL, key).as_deref(), Some(val));
        }
        assert_eq!(prop(&changed, CELL, "border.left"), None);
        let same = changed
            .edit(|e| {
                e.set(
                    table,
                    wire_entries(&["colWidths=1in,2in", "rowHeight=1in"][..]),
                )
            })
            .unwrap();
        assert!(!same.diagnostics().changed());
        for props in [
            &["rowHeight=1in", "colWidths=1in"][..],
            &["colWidths=1in,-2in"],
            &["rowHeight=0"],
        ] {
            assert_eq!(
                file.set(table, wire_entries(props)).unwrap_err().code(),
                Code::InvalidValue
            );
        }
    }
}

#[test]
fn table_dividers_do_not_partially_apply_when_an_axis_has_no_divider() {
    use litchi_ops::props::wire_entries;
    let table = "/slide[1]/table[1]";
    let file = open(&fixture(), false)
        .remove("/slide[1]/table[1]/tr[2]")
        .unwrap();
    let before = file.to_bytes().unwrap();
    let error = file
        .set(
            table,
            wire_entries(&["border.vertical=2pt solid FF0000", "border.horizontal=none"][..]),
        )
        .unwrap_err();
    assert_eq!(error.code(), Code::UnsupportedProperty);
    assert_eq!(error.property_wire(), Some("border.horizontal"));
    assert_eq!(file.to_bytes().unwrap(), before);
}

#[test]
fn connector_extents_accept_the_advertised_drawingml_range() {
    use litchi_ops::props::wire_entries;
    let path = std::path::Path::new(env!("CARGO_MANIFEST_DIR"))
        .join("../../test-data/ooxml/pptx/shapes.pptx");
    let bytes = std::fs::read(path).unwrap();
    for eager in [false, true] {
        let file = open(&bytes, eager);
        for (key, wire) in [("width", "2147483648emu"), ("height", "27273042316900emu")] {
            let property = format!("{key}={wire}");
            let changed = file
                .set(
                    "/slide[1]/connector[1]",
                    wire_entries(&[property.as_str()][..]),
                )
                .unwrap();
            let saved = reopen(&changed, eager);
            assert_ne!(
                prop(&saved, "/slide[1]/connector[1]", key),
                prop(&file, "/slide[1]/connector[1]", key)
            );
        }
    }
}

#[test]
fn placeholder_extents_edit_the_local_shape_transform() {
    let path = std::path::Path::new(env!("CARGO_MANIFEST_DIR"))
        .join("../../test-data/poi/test-data/slideshow/45545_Comment.pptx");
    let bytes = std::fs::read(path).unwrap();
    let target = "/slide[1]/placeholder[1]";
    for eager in [false, true] {
        let file = open(&bytes, eager);
        let before = prop(&file, target, "width");
        let changed = file
            .edit(|edit| {
                edit.set(
                    target,
                    props! {
                        litchi_ops::Key::wire("width") => "2147483648emu",
                        litchi_ops::Key::wire("height") => "27273042316900emu"
                    },
                )
            })
            .unwrap();
        assert!(changed.diagnostics().changed());
        assert_ne!(
            prop(&reopen(changed.file(), eager), target, "width"),
            before
        );
    }
}

#[test]
fn alpha_round_trips_through_run_and_cell_paints() {
    use litchi_ops::Key;
    for eager in [false, true] {
        let file = open(&fixture(), eager);
        for (path, key) in [(RUN, "color"), (RUN, "highlight"), (CELL, "fill")] {
            let set =
                |file: &File, value: &str| file.set(path, props! {Key::wire(key)=>value}).unwrap();
            let next = reopen(&set(&file, "801256AB"), eager);
            assert_eq!(
                prop(&next, path, key).as_deref(),
                Some("#1256AB80"),
                "{path} {key}"
            );
            assert_eq!(
                set(&next, "#1256AB80").to_bytes().unwrap(),
                next.to_bytes().unwrap()
            );
            let opaque = set(&next, "1256AB");
            assert_eq!(prop(&opaque, path, key).as_deref(), Some("#1256AB"));
        }
    }
}

#[test]
fn two_color_cell_gradient_preserves_its_angle() {
    use litchi_ops::Key;
    let original = open(&fixture(), false);
    let set = |file: &File, fill: &str| file.set(CELL, props! {Key::wire("fill")=>fill}).unwrap();
    let deck = reopen(&set(&original, "FF0000-0000FF-90"), false);
    let value = prop(&deck, CELL, "fill").unwrap();
    assert_eq!(value, "linear;FF0000;0000FF;90");
    assert_eq!(
        set(&deck, &value).to_bytes().unwrap(),
        deck.to_bytes().unwrap()
    );
    assert_eq!(
        prop(&set(&deck, "ABCDEF"), CELL, "fill").as_deref(),
        Some("#ABCDEF")
    );
}
