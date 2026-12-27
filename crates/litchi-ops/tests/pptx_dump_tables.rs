//! Replay the table grid and account for omissions in PowerPoint dumps.
#![cfg(feature = "pptx")]

use litchi_core::FileFormat;
use litchi_ops::{BatchMode, File, Key, NewNode};

const SLIDE: &str = "/slide[1]";
const TABLE: &str = "/slide[1]/table[1]";

fn deck() -> File {
    litchi_ops::create(FileFormat::Pptx)
        .unwrap()
        .add(
            "/",
            NewNode::wire("slide").prop(Key::wire("layout"), "Blank"),
        )
        .unwrap()
        .file
        .add(
            SLIDE,
            NewNode::wire("table").prop(Key::wire("data"), "a,b;c,d"),
        )
        .unwrap()
        .file
}

fn rewrite(file: &File, change: impl FnOnce(&str) -> String) -> File {
    let mut package =
        litchi_opc::OpcPackage::from_bytes(&file.to_bytes().unwrap(), Default::default()).unwrap();
    let slide = package
        .get_part_mut(&litchi_opc::PackURI::new("/ppt/slides/slide1.xml").unwrap())
        .unwrap();
    let xml = std::str::from_utf8(slide.blob()).unwrap();
    let new = change(xml);
    assert_ne!(xml, new);
    slide.set_blob(new.into_bytes());
    let mut bytes = Vec::new();
    package.write_to(std::io::Cursor::new(&mut bytes)).unwrap();
    litchi_ops::open_bytes(bytes).unwrap()
}

/// The replay, which has to work in both modes.
fn replay(file: &File) -> File {
    let items = file.dump().unwrap().into_items();
    let run = |mode| {
        litchi_ops::create(FileFormat::Pptx)
            .unwrap()
            .batch(&items, mode)
            .unwrap()
    };
    let single = run(BatchMode::BestEffort).into_file();
    let file = run(BatchMode::Atomic).into_file();
    let slide = |file: &File| {
        let bytes = file.to_bytes().unwrap();
        let package = litchi_opc::OpcPackage::from_bytes(&bytes, Default::default()).unwrap();
        let name = litchi_opc::PackURI::new("/ppt/slides/slide1.xml").unwrap();
        package.get_part(&name).unwrap().blob().to_vec()
    };
    assert!(slide(&single) == slide(&file));
    file
}

#[test]
fn total_height_must_fit_the_frame() {
    let limit = litchi_drawingml::coordinate::MAX_EMU / 2;
    for height in [limit, limit + 1, 14_000_000_000_000] {
        let file = rewrite(&deck(), |xml| {
            xml.replace("h=\"370840\"", &format!("h=\"{height}\""))
        });
        assert_eq!(replay(&file).get(TABLE).is_ok(), height == limit);
    }
}

#[test]
fn skipped_drawings_report_the_first_path_and_the_remaining_count() {
    let mut file = deck();
    for _ in 0..3 {
        file = file.add(SLIDE, NewNode::wire("connector")).unwrap().file;
    }
    let dump = file.dump().unwrap();
    let warnings: Vec<_> = dump
        .warnings()
        .iter()
        .filter(|e| e.message().contains("connector"))
        .collect();
    assert_eq!(warnings.len(), 1);
    assert!(
        warnings[0].message().contains("/slide[1]/connector[1]")
            && warnings[0].message().contains("and 2 more")
    );
}

#[test]
fn linked_shapes_retain_the_table_on_each_commit() {
    let file = deck()
        .add(
            SLIDE,
            NewNode::wire("shape")
                .prop(Key::wire("width"), "3in")
                .prop(Key::wire("height"), "1in")
                .prop(Key::wire("link"), "https://example.org/")
                .prop(Key::wire("text"), "Note"),
        )
        .unwrap()
        .file;
    let make = |copies| {
        rewrite(&file, |xml| {
            let start = xml.find("<p:sp ").unwrap();
            let end = xml.find("</p:sp>").unwrap() + 7;
            let shapes = (0..copies)
                .map(|i| xml[start..end].replace(r#"id="3""#, &format!(r#"id="{}""#, i + 3)))
                .collect::<String>();
            xml.replace(&xml[start..end], &shapes)
                .replace(">a<", &format!(">{}<", "x".repeat(1 << 20)))
        })
    };
    let has_table = |file: &File| {
        file.dump()
            .unwrap()
            .items()
            .iter()
            .any(|i| i.kind.as_deref() == Some("table"))
    };
    assert!(has_table(&make(100)));
    let above = make(140);
    assert!(!has_table(&above));
    // At the same box count an eight-column grid of short labels still fits.
    let compact = rewrite(&above, |xml| {
        let start = xml.find("<a:tblGrid>").unwrap();
        let end = xml.find("</a:tbl>").unwrap();
        let cols = r#"<a:gridCol w="1028700"/>"#.repeat(8);
        let cells =
            "<a:tc><a:txBody><a:p><a:r><a:t>Item 12</a:t></a:r></a:p></a:txBody><a:tcPr/></a:tc>"
                .repeat(8);
        let rows = format!(r#"<a:tr h="370840">{cells}</a:tr>"#).repeat(1000);
        xml.replace(
            &xml[start..end],
            &format!("<a:tblGrid>{cols}</a:tblGrid>{rows}"),
        )
    });
    assert!(has_table(&compact));
    assert!(replay(&above).get("/slide[1]/shape[140]").is_ok());
}

#[test]
fn an_oversized_table_does_not_discard_its_neighbour() {
    let file = deck()
        .add(
            SLIDE,
            NewNode::wire("table")
                .prop(Key::wire("data"), "keep")
                .prop(Key::wire("name"), "Small"),
        )
        .unwrap()
        .file
        .set(
            "/slide[1]/table[2]",
            litchi_ops::props! {Key::wire("alt")=>"Keep this description"},
        )
        .unwrap();
    let file = rewrite(&file, |xml| {
        ["a", "b", "c", "d"]
            .into_iter()
            .fold(xml.to_owned(), |xml, v| {
                xml.replace(&format!(">{v}<"), &format!(">{}<", "x".repeat(5 << 18)))
            })
    });
    let output = replay(&file);
    let table = output.get(TABLE).unwrap();
    assert_eq!(
        table
            .view()
            .format()
            .unwrap()
            .find(|p| p.key() == "alt")
            .unwrap()
            .to_string(),
        "Keep this description"
    );
    assert_eq!(
        output
            .get("/slide[1]/table[1]/tr[1]/tc[1]")
            .unwrap()
            .view()
            .text()
            .unwrap()
            .as_deref(),
        Some("keep")
    );
}

fn table_warnings(file: &File) -> Vec<String> {
    file.dump()
        .unwrap()
        .warnings()
        .iter()
        .filter(|e| e.property_wire() == Some("table"))
        .map(|e| e.message().to_owned())
        .collect()
}

#[test]
fn table_warnings_distinguish_lossless_omitted_and_changed_tables() {
    let plain = deck();
    assert!(table_warnings(&plain).is_empty());
    let file = plain
        .add(SLIDE, NewNode::wire("table").prop(Key::wire("data"), "x"))
        .unwrap()
        .file;
    let lost = rewrite(&file, |xml| xml.replace(">x<", ">1,234<"));
    let warnings = table_warnings(&lost);
    assert_eq!(warnings.len(), 1);
    assert!(
        warnings[0].contains("omitted 1 table") && warnings[0].contains("/slide[1]/table[2]"),
        "{warnings:?}"
    );
    let cell = "/slide[1]/table[1]/tr[1]/tc[1]";
    for (path, key, value, what) in [
        (cell, "bold", "true", "formatting"),
        (cell, "fill", "FF0000", "formatting"),
        (cell, "border.left", "1pt solid 0000FF", "formatting"),
        (cell, "colspan", "2", "merge"),
        ("/slide[1]/table[1]/tr[1]", "height", "1in", "row heights"),
    ] {
        let changed = lost
            .set(path, litchi_ops::props! {Key::wire(key)=>value})
            .unwrap();
        let warnings = table_warnings(&changed);
        assert_eq!(warnings.len(), 2, "{key}: {warnings:?}");
        assert!(
            warnings
                .iter()
                .any(|w| w.contains(what) && w.contains(TABLE)),
            "{key}: {warnings:?}"
        );
        assert!(replay(&changed).get(TABLE).is_ok());
    }
}

#[test]
fn absent_switches_stay_off_and_alt_follows_its_table() {
    let file = deck()
        .set(TABLE, litchi_ops::props! {Key::wire("alt")=>"A & B"})
        .unwrap();
    let file = rewrite(&file, |xml| {
        xml.replace(r#"<a:tblPr firstRow="1" bandRow="1"/>"#, "")
    });
    let output = replay(&file);
    let node = output.get(TABLE).unwrap();
    for (key, value) in [
        ("firstRow", "false"),
        ("bandedRows", "false"),
        ("alt", "A & B"),
    ] {
        assert_eq!(
            node.view()
                .format()
                .unwrap()
                .find(|p| p.key() == key)
                .unwrap()
                .to_string(),
            value,
            "{key}"
        );
    }
}

#[test]
fn custom_style_and_cell_losses_count_each_table_once() {
    let file = deck()
        .add(
            SLIDE,
            NewNode::wire("table").prop(Key::wire("data"), "a,b;c,d"),
        )
        .unwrap()
        .file;
    let changed = rewrite(&file, |xml| {
        xml.replace(
        r#"<a:tblPr firstRow="1" bandRow="1"/>"#,
        r#"<a:tblPr firstRow="1" bandRow="1"><a:tableStyleId>{12345678-1234-1234-1234-123456789012}</a:tableStyleId></a:tblPr>"#
    ).replace("<a:r>",r#"<a:r><a:rPr b="1"/>"#)
    });
    let warnings = table_warnings(&changed);
    assert_eq!(warnings.len(), 2, "{warnings:?}");
    for what in ["formatting", "custom style"] {
        assert!(
            warnings
                .iter()
                .any(|m| m.contains(what) && m.contains("2 tables") && m.contains(TABLE)),
            "{warnings:?}"
        );
    }
}
#[test]
fn table_behind_a_title_stays_behind_it() {
    let file = litchi_ops::create(FileFormat::Pptx)
        .unwrap()
        .add(
            "/",
            NewNode::wire("slide").prop(Key::wire("layout"), "Title Only"),
        )
        .unwrap()
        .file
        .add(
            SLIDE,
            NewNode::wire("table")
                .prop(Key::wire("data"), "q")
                .prop(Key::wire("zorder"), "back"),
        )
        .unwrap()
        .file;
    let output = replay(&file);
    let first = output
        .get(SLIDE)
        .unwrap()
        .view_with(litchi_ops::node::ViewOptions::DEFAULT.depth(2))
        .children()
        .next()
        .unwrap()
        .unwrap()
        .kind();
    assert_eq!(first, litchi_ops::ElementKind::Table);
}

#[test]
fn joining_runs_must_not_create_an_unpublishable_text_token() {
    let file = deck()
        .add(
            SLIDE,
            NewNode::wire("shape")
                .prop(Key::wire("width"), "2in")
                .prop(Key::wire("height"), "1in")
                .prop(Key::wire("text"), "RUN"),
        )
        .unwrap()
        .file;
    let half = "x".repeat(2 * 1024 * 1024);
    for extra in ["", "x"] {
        let source = rewrite(&file, |xml| {
            xml.replace(
                ">RUN<",
                &format!(">{half}</a:t></a:r><a:r><a:t>{half}{extra}<"),
            )
        });
        let result = replay(&source);
        let text = result
            .get("/slide[1]/shape[1]")
            .unwrap()
            .view()
            .text()
            .unwrap()
            .unwrap_or_default()
            .len();
        assert_eq!(text, if extra.is_empty() { 2 * half.len() } else { 0 });
        assert_eq!(
            source
                .dump()
                .unwrap()
                .warnings()
                .iter()
                .any(|w| w.property_wire() == Some("text")),
            !extra.is_empty()
        );
        result.to_bytes().unwrap();
    }
}

#[test]
fn table_behind_a_placeholder_ignores_boxes_appended_above_it() {
    let file = litchi_ops::create(FileFormat::Pptx)
        .unwrap()
        .add(
            "/",
            NewNode::wire("slide").prop(Key::wire("layout"), "Title and Content"),
        )
        .unwrap()
        .file
        .add(
            SLIDE,
            NewNode::wire("shape")
                .prop(Key::wire("text"), "Box")
                .prop(Key::wire("width"), "3in")
                .prop(Key::wire("height"), "1in")
                .prop(Key::wire("zorder"), "back"),
        )
        .unwrap()
        .file
        .add(
            SLIDE,
            NewNode::wire("table")
                .prop(Key::wire("data"), "a,b")
                .prop(Key::wire("zorder"), "2"),
        )
        .unwrap()
        .file;
    let result = replay(&file);
    let slide = result.get(SLIDE).unwrap();
    let mut children = slide
        .view_with(litchi_ops::node::ViewOptions::DEFAULT.depth(2))
        .children();
    assert_eq!(
        children.next().unwrap().unwrap().kind(),
        litchi_ops::ElementKind::Table
    );
    assert_eq!(
        children.next().unwrap().unwrap().kind(),
        litchi_ops::ElementKind::Title
    );
}

#[test]
fn table_name_and_description_must_fit_after_xml_escaping() {
    let plain = deck();
    for (key, other, warning) in [
        ("name", "descr", "frame properties"),
        ("descr", "name", "alternative text"),
    ] {
        for (value, fits) in [
            (">".repeat(16_384), true),
            (">".repeat(16_385), false),
            ("\"".repeat(11_000), false),
        ] {
            let source = rewrite(&plain, |xml| {
                xml.replace(
                    r#"name="Table 1""#,
                    &format!(r#"{key}='{value}' {other}="kept""#),
                )
            });
            let output = replay(&source);
            let bytes = output.to_bytes().unwrap();
            let reopened = litchi_ops::open_bytes(bytes).unwrap();
            let table = reopened.get(TABLE).unwrap();
            let prop = |key| {
                table
                    .view()
                    .format()
                    .unwrap()
                    .find(|p| p.key() == if key == "descr" { "alt" } else { "name" })
                    .map(|p| p.to_string())
            };
            assert_eq!(prop(other).as_deref(), Some("kept"));
            assert_eq!(prop(key).as_ref() == Some(&value), fits);
            let warnings = table_warnings(&source);
            assert_eq!(warnings.len(), usize::from(!fits));
            if !fits {
                assert!(warnings[0].contains(warning), "{warnings:?}");
            }
        }
    }
}

#[test]
fn table_losses_include_frame_and_grid_markup_the_writer_cannot_emit() {
    let plain = deck();
    let mut missed = Vec::new();
    for (old, new, warning) in [
        ("<a:tblPr ", r#"<a:tblPr rtl="1" "#, "cell formatting"),
        ("<a:tblPr ", r#"<a:tblPr future="1" "#, "cell formatting"),
        (
            "<a:tbl>",
            r#"<a:tbl xmlns:v="urn:vendor" v:bandRow="1">"#,
            "cell formatting",
        ),
        ("<a:tblGrid>", "<a:tblGrid><a:future/>", "cell formatting"),
        (
            r#"bandRow="1"/>"#,
            r#"bandRow="1"><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></a:tblPr>"#,
            "cell formatting",
        ),
        (
            r#"bandRow="1"/>"#,
            r#"bandRow="1"><a:effectLst><a:glow rad="10"/></a:effectLst></a:tblPr>"#,
            "cell formatting",
        ),
        (
            "<a:lstStyle/>",
            r#"<a:lstStyle><a:lvl1pPr algn="ctr"/></a:lstStyle>"#,
            "cell formatting",
        ),
        (
            "<a:r><a:t>b</a:t></a:r>",
            r#"<a:fld id="{B6F15528-21DE-4FAA-801E-634DDDAF4B2B}" type="slidenum"><a:t>1</a:t></a:fld>"#,
            "cell formatting",
        ),
        (
            "<a:r>",
            r#"<a:r><a:rPr dirty="0" lang="fr" b="1"/>"#,
            "cell formatting",
        ),
        (
            "<a:r>",
            r#"<a:r><v:rPr xmlns:v="urn:vendor" lang="fr"/>"#,
            "cell formatting",
        ),
        (
            "<a:tcPr/>",
            r#"<a:tcPr><v:t xmlns:v="urn:unknown">extra</v:t></a:tcPr>"#,
            "cell formatting",
        ),
        (
            r#"name="Table 1""#,
            r#"name="Table 1" hidden="1""#,
            "frame properties",
        ),
        (
            r#"name="Table 1""#,
            r#"name="Table 1" title="caption""#,
            "frame properties",
        ),
        (
            r#"name="Table 1"/>"#,
            r#"name="Table 1"><a:hlinkClick action="ppaction://hlinkshowjump?jump=nextslide"/></p:cNvPr>"#,
            "frame properties",
        ),
        (
            r#"name="Table 1"/>"#,
            r#"name="Table 1"><a:hlinkHover action="ppaction://hlinkshowjump?jump=nextslide"/></p:cNvPr>"#,
            "frame properties",
        ),
        (
            "<p:nvPr/>",
            "<p:nvPr><p:future/></p:nvPr>",
            "frame properties",
        ),
    ] {
        let source = rewrite(&plain, |xml| {
            let frame = xml.find("<p:graphicFrame ").unwrap();
            format!("{}{}", &xml[..frame], xml[frame..].replacen(old, new, 1))
        });
        let warnings = table_warnings(&source);
        if warnings.len() != 1 || !warnings[0].contains(warning) || !warnings[0].contains(TABLE) {
            missed.push((new, warnings));
        }
        assert!(replay(&source).get(TABLE).is_ok(), "{new}");
    }
    assert!(missed.is_empty(), "{missed:?}");
}

#[test]
fn proofing_metadata_and_empty_properties_are_not_table_losses() {
    let plain = rewrite(&deck(), |xml| {
        xml.replace(
            "<a:r>",
            r#"<a:r><a:rPr lang="en-US" altLang="de-DE" noProof="1" dirty="0" err="1" smtClean="0"/>"#,
        )
        .replace("</a:p>", r#"<a:endParaRPr lang="en-US"/></a:p>"#)
        .replace("<a:tcPr/>", "<a:tcPr></a:tcPr>")
    });
    assert!(table_warnings(&plain).is_empty());
    let office = litchi_ops::open_bytes(
        include_bytes!("../../../test-data/microsoft-office/powerpoint/powerpoint-text-table.pptx")
            .to_vec(),
    )
    .unwrap();
    assert!(table_warnings(&office).is_empty());
    assert!(replay(&office).get("/slide[3]/table[1]").is_ok());
}

/// A producer can supply a slide whose grid already exceeds the string
/// budget used when appending the next drawing.
fn grids(rows: &[usize], trailing_box: bool) -> File {
    grids_after(deck(), rows, trailing_box)
}

/// Replace the table of `source` with grids of ten columns.
fn grids_after(mut source: File, rows: &[usize], trailing_box: bool) -> File {
    if trailing_box {
        source = source
            .add(
                SLIDE,
                NewNode::wire("shape")
                    .prop(Key::wire("width"), "3in")
                    .prop(Key::wire("height"), "1in")
                    .prop(Key::wire("text"), "After"),
            )
            .unwrap()
            .file;
    }
    rewrite(&source, |xml| {
        let start = xml.find("<p:graphicFrame ").unwrap();
        let end = xml.find("</p:graphicFrame>").unwrap() + "</p:graphicFrame>".len();
        let frame = &xml[start..end];
        let grid = &frame[frame.find("<a:tblGrid>").unwrap()..frame.find("</a:tbl>").unwrap()];
        let cols = r#"<a:gridCol w="200000"/>"#.repeat(10);
        let cells = "<a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>λ</a:t></a:r></a:p></a:txBody><a:tcPr/></a:tc>".repeat(10);
        let row = format!(r#"<a:tr h="350000">{cells}</a:tr>"#);
        let mut frames = String::new();
        for (i, &n) in rows.iter().enumerate() {
            let part = frame
                .replace(r#"id="2""#, &format!(r#"id="{}""#, i + 20))
                .replace("Table 1", &format!("Table {}", i + 1))
                .replace(
                    r#"cx="8229600" cy="741680""#,
                    &format!(r#"cx="2000000" cy="{}""#, 350000 * n),
                )
                .replace(
                    grid,
                    &format!("<a:tblGrid>{cols}</a:tblGrid>{}", row.repeat(n)),
                );
            frames.push_str(&part);
        }
        xml.replace(frame, &frames)
    })
}

#[test]
fn budget_decoded_grid_strings_before_the_next_drawing() {
    for (rows, trailing_box, omitted) in [
        (&[900][..], true, Some(1)),
        (&[880], true, None),
        (&[1000], false, None),
        (&[1000, 2], false, Some(1)),
        (&[500, 500], false, None),
        (&[500, 500, 500], false, Some(2)),
        (&[300, 300, 300], true, Some(3)),
    ] {
        let source = grids(rows, trailing_box);
        let result = replay(&source);
        let kept = rows.len() - usize::from(omitted.is_some());
        assert!(result.get(&format!("{SLIDE}/table[{}]", kept + 1)).is_err());
        if kept != 0 {
            assert!(
                result.get(&format!("{SLIDE}/table[{kept}]")).is_ok(),
                "{rows:?}"
            );
        }
        if trailing_box {
            assert_eq!(
                result
                    .get("/slide[1]/shape[1]")
                    .unwrap()
                    .view()
                    .text()
                    .unwrap()
                    .as_deref(),
                Some("After")
            );
        }
        let warnings = table_warnings(&source);
        assert_eq!(warnings.len(), usize::from(omitted.is_some()), "{rows:?}");
        if let Some(index) = omitted {
            assert!(
                warnings[0].contains(&format!("omitted 1 table, first at {SLIDE}/table[{index}]"))
            );
        }
    }
}

#[test]
fn table_prefix_accepts_the_exact_string_limit() {
    // The blank slide and this grid leave 851 decoded bytes before the
    // append. Exercise the inclusive boundary with multibyte cell text.
    let input = grids(&[893], true);
    for padding in [851, 852] {
        let source = rewrite(&input, |xml| {
            xml.replacen(">λ<", &format!(">{}λ<", "x".repeat(padding)), 1)
        });
        assert_eq!(replay(&source).get(TABLE).is_ok(), padding == 851);
    }
}

/// The deck of the grids with a text box ahead of its table.
fn boxed(text: &str, format: &[(&'static str, &str)]) -> File {
    let blank = litchi_ops::create(FileFormat::Pptx).unwrap();
    let slide = NewNode::wire("slide").prop(Key::wire("layout"), "Blank");
    let mut node = NewNode::wire("shape")
        .prop(Key::wire("width"), "3in")
        .prop(Key::wire("height"), "1in")
        .prop(Key::wire("text"), text);
    for (key, value) in format {
        node = node.prop(Key::wire(*key), *value);
    }
    let file = blank.add("/", slide).unwrap().file;
    let file = file.add(SLIDE, node).unwrap().file;
    let table = NewNode::wire("table").prop(Key::wire("data"), "A,B;C,D");
    rewrite(&file.add(SLIDE, table).unwrap().file, |xml| {
        // The grids look for the frame of a deck without a box.
        let at = xml.find("<p:graphicFrame ").unwrap();
        xml[..at].to_owned() + &xml[at..].replacen(r#"id="3""#, r#"id="2""#, 1)
    })
}

/// Each line of a box repeats its formatting, which the dump writes once.
#[test]
fn formatting_repeated_on_every_line_counts_before_the_next_drawing() {
    let font = &[("font", "Arial"), ("color", "336699")][..];
    let link = &[("link", "https://example.org/")][..];
    for (lines, format, kept, omitted) in [
        (2000, font, 400, 600),
        (1000, link, 700, 800),
        (300, &[("list", "bullet")][..], 850, 870),
    ] {
        let source = boxed(&vec!["x"; lines].join("\n"), format);
        for rows in [kept, omitted] {
            let file = grids_after(source.clone(), &[rows], true);
            assert_eq!(replay(&file).get(TABLE).is_ok(), rows == kept, "{format:?}");
            assert_eq!(table_warnings(&file).len(), usize::from(rows != kept));
        }
    }
}

#[test]
fn a_long_formatted_placeholder_does_not_displace_a_small_table() {
    let slide = NewNode::wire("slide")
        .prop(Key::wire("layout"), "Title and Content")
        .prop(Key::wire("text"), vec!["x"; 1300].join("\n"));
    let blank = litchi_ops::create(FileFormat::Pptx).unwrap();
    let mut file = blank.add("/", slide).unwrap().file;
    for (key, value) in [("font", "Arial"), ("color", "336699")] {
        let props = litchi_ops::Props::new().with(Key::wire(key), value);
        file = file.set("/slide[1]/shape[2]", props).unwrap();
    }
    let table = NewNode::wire("table").prop(Key::wire("data"), "A,B");
    let after = NewNode::wire("shape")
        .prop(Key::wire("width"), "3in")
        .prop(Key::wire("height"), "1in");
    let file = file.add(SLIDE, table).unwrap().file;
    let file = file.add(SLIDE, after).unwrap().file;
    assert!(table_warnings(&file).is_empty());
    assert!(replay(&file).get(TABLE).is_ok());
}

/// The last byte that the dump admits replays, and one more does not: with
/// this byte in the table the replay itself refuses the next drawing.
#[test]
fn tables_beside_formatted_boxes_reach_the_exact_string_limit() {
    let mixed = [
        ("name", "A & B"),
        ("link", "https://example.org/?a=1&b=2"),
        ("tooltip", "more \"text\""),
        ("lineSpacing", "1.5x"),
    ];
    let shape = [
        ("fill", "#FF0000"),
        ("bold", "true"),
        ("geometry", "ellipse"),
    ];
    for (text, format, rows, length) in [
        ("a\nb\u{b}c & d\n\n".repeat(20), &mixed[..], 881, 4384),
        ("λ".to_owned(), &shape[..], 892, 4156),
    ] {
        let source = grids_after(boxed(&text, format), &[rows], true);
        let pad = |n: usize| {
            rewrite(&source, |xml| {
                xml.replacen(
                    ">λ</a:t></a:r></a:p></a:txBody><a:tcPr/>",
                    &format!(">{}</a:t></a:r></a:p></a:txBody><a:tcPr/>", "x".repeat(n)),
                    1,
                )
            })
        };
        assert!(replay(&pad(length)).get(TABLE).is_ok());
        assert!(replay(&pad(length + 1)).get(TABLE).is_err());
        let mut items = pad(length).dump().unwrap().into_items();
        for item in &mut items {
            if item.kind.as_deref() == Some("table")
                && let Some(props) = &mut item.props
            {
                *props = std::mem::take(props)
                    .into_iter()
                    .map(|(key, value)| match value.as_text() {
                        Some(data) if key.as_str() == "data" => (key, format!("x{data}").into()),
                        _ => (key, value),
                    })
                    .collect();
            }
        }
        let blank = litchi_ops::create(FileFormat::Pptx).unwrap();
        assert!(blank.batch(&items, BatchMode::Atomic).is_err());
    }
}

/// An atomic replay adds adjacent boxes at once and reads the slide before
/// them only. Best effort reads it, and retains it, for each box.
#[test]
fn tables_ahead_of_many_boxes_replay_in_both_modes() {
    for (rows, count, length) in [(600, 75, 20_000), (700, 6, 190_000), (850, 200, 50)] {
        let text = "w".repeat(length);
        let boxes = (0..count).map(|_| {
            let mut item = litchi_ops::BatchItem::new("add");
            item.parent = Some(SLIDE.into());
            item.kind = Some("shape".into());
            item.props = Some(
                litchi_ops::Props::new()
                    .with(Key::wire("width"), "3in")
                    .with(Key::wire("height"), "1in")
                    .with(Key::wire("text"), text.as_str()),
            );
            item
        });
        let file = deck().batch(boxes, BatchMode::Atomic).unwrap().into_file();
        let file = grids_after(file, &[rows], false);
        assert!(replay(&file).get(TABLE).is_err(), "{rows}");
        assert_eq!(table_warnings(&file).len(), 1);
    }
}
