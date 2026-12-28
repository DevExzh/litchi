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

fn replay_with_warnings(file: &File) -> (File, Vec<String>) {
    let dump = file.dump().unwrap();
    let warnings = messages(dump.warnings());
    let items = dump.into_items();
    let run = |mode| {
        litchi_ops::create(FileFormat::Pptx)
            .unwrap()
            .batch(&items, mode)
            .unwrap()
    };
    let single = run(BatchMode::BestEffort).into_file();
    let file = run(BatchMode::Atomic).into_file();
    assert!(slide(&single) == slide(&file));
    (file, warnings)
}

fn messages(warnings: &[litchi_ops::Error]) -> Vec<String> {
    warnings
        .iter()
        .filter(|e| e.property_wire() == Some("table"))
        .map(|e| e.message().to_owned())
        .collect()
}

fn slide(file: &File) -> String {
    let bytes = file.to_bytes().unwrap();
    let package = litchi_opc::OpcPackage::from_bytes(&bytes, Default::default()).unwrap();
    let name = litchi_opc::PackURI::new("/ppt/slides/slide1.xml").unwrap();
    String::from_utf8(package.get_part(&name).unwrap().blob().to_vec()).unwrap()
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

/// Rows without a height are as high as their text.
#[test]
fn rows_without_a_height_keep_their_table() {
    let bold = litchi_ops::props! {Key::wire("bold") => true};
    let file = deck().set("/slide[1]/table[1]/tr[2]/tc[1]", bold).unwrap();
    for (height, rows) in [("0", 1), ("-1", 1), ("0", 2)] {
        let file = rewrite(&file, |xml| {
            xml.replacen("h=\"370840\"", &format!("h=\"{height}\""), rows)
        });
        let output = replay(&file);
        let cell = |path: &str| {
            let node = output.get(format!("{TABLE}/{path}").as_str()).unwrap();
            let text = node.view().text().unwrap();
            text.map(|text| text.into_owned())
        };
        assert_eq!(cell("tr[1]/tc[1]").as_deref(), Some("a"));
        assert_eq!(cell("tr[2]/tc[2]").as_deref(), Some("d"));
        let xml = slide(&output);
        assert_eq!(
            (
                xml.matches("b=\"1\"").count(),
                xml.matches("h=\"1\"").count()
            ),
            (1, rows)
        );
    }
}

#[test]
fn a_theme_text_color_does_not_take_the_cell_formatting_along() {
    let file = rewrite(&deck(), |xml| {
        let run = r#"<a:r><a:rPr sz="2000" b="1"><a:solidFill><a:schemeClr val="accent1"/></a:solidFill></a:rPr>"#;
        let cell =
            r#"<a:tcPr anchor="ctr"><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></a:tcPr>"#;
        xml.replacen("<a:r>", run, 1).replacen("<a:tcPr/>", cell, 1)
    });
    let (output, warnings) = replay_with_warnings(&file);
    assert_eq!(warnings.len(), 1, "{warnings:?}");
    assert!(warnings[0].contains("theme or system text colors in 1 table"));
    let xml = slide(&output);
    for kept in ["b=\"1\"", "sz=\"2000\"", "FF0000", "anchor=\"ctr\""] {
        assert_eq!(xml.matches(kept).count(), 1, "{kept}");
    }
}

#[test]
fn skipped_drawings_report_the_first_path_and_the_remaining_count() {
    let mut file = deck();
    for _ in 0..3 {
        file = file
            .add(
                SLIDE,
                NewNode::wire("picture")
                    .prop(Key::wire("src"), "data:image/png;base64,iVBORw0KGgo="),
            )
            .unwrap()
            .file;
    }
    let file = rewrite(&file, |xml| xml.replace("r:embed=\"", "r:embed=\"missing"));
    let dump = file.dump().unwrap();
    let warnings: Vec<_> = dump
        .warnings()
        .iter()
        .filter(|e| e.message().contains("picture"))
        .collect();
    assert_eq!(warnings.len(), 1);
    assert!(
        warnings[0].message().contains("/slide[1]/picture[1]")
            && warnings[0].message().contains("and 2 more")
    );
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
    messages(file.dump().unwrap().warnings())
}

#[test]
fn table_warnings_distinguish_lossless_omitted_and_changed_tables() {
    let plain = deck();
    assert!(table_warnings(&plain).is_empty());
    let file = plain
        .add(SLIDE, NewNode::wire("table").prop(Key::wire("data"), "x"))
        .unwrap()
        .file;
    let changed = rewrite(&file, |xml| xml.replace(">x<", ">1,234<"));
    assert!(table_warnings(&changed).is_empty());
    assert_eq!(
        replay(&changed)
            .get("/slide[1]/table[2]/tr[1]/tc[1]")
            .unwrap()
            .view()
            .text()
            .unwrap()
            .as_deref(),
        Some("1,234")
    );
    // A box behind the table needs the strings of the slide again.
    let boxed = file
        .add(
            SLIDE,
            NewNode::wire("shape")
                .prop(Key::wire("text"), "After")
                .prop(Key::wire("width"), "3in")
                .prop(Key::wire("height"), "1in"),
        )
        .unwrap()
        .file;
    let lost = rewrite(&boxed, |xml| {
        xml.replace(">x<", &format!(">{}<", "x".repeat(4 << 20)))
    });
    let warnings = table_warnings(&lost);
    assert_eq!(warnings.len(), 1, "{warnings:?}");
    assert!(
        warnings[0].contains("omitted 1 table") && warnings[0].contains("/slide[1]/table[2]"),
        "{warnings:?}"
    );
    let cell = "/slide[1]/table[1]/tr[1]/tc[1]";
    for (path, key, value) in [
        (cell, "bold", "true"),
        (cell, "fill", "FF0000"),
        (cell, "border.left", "1pt solid 0000FF"),
        (cell, "colspan", "2"),
        ("/slide[1]/table[1]/tr[1]", "height", "1in"),
    ] {
        let changed = plain
            .set(path, litchi_ops::props! {Key::wire(key)=>value})
            .unwrap();
        assert!(table_warnings(&changed).is_empty(), "{key}");
        let path = if key == "bold" {
            "/slide[1]/table[1]/tr[1]/tc[1]/paragraph[1]/run[1]"
        } else {
            path
        };
        let get = |file: &File| {
            file.get(path)
                .unwrap()
                .view()
                .format()
                .unwrap()
                .find(|p| p.key() == key)
                .unwrap()
                .to_string()
        };
        assert_eq!(get(&replay(&changed)), get(&changed), "{key}");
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
fn only_the_unsupported_custom_style_is_counted() {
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
    assert_eq!(warnings.len(), 1, "{warnings:?}");
    assert!(
        warnings[0].contains("custom style")
            && warnings[0].contains("2 tables")
            && warnings[0].contains(TABLE)
    );
    let output = replay(&changed);
    for index in 1..=2 {
        assert_eq!(
            output
                .get(format!("/slide[1]/table[{index}]/tr[1]/tc[1]/paragraph[1]/run[1]").as_str())
                .unwrap()
                .view()
                .format()
                .unwrap()
                .find(|p| p.key() == "bold")
                .unwrap()
                .to_string(),
            "true"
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
fn a_table_between_a_box_and_a_placeholder_keeps_its_order() {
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
        litchi_ops::ElementKind::Shape
    );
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
fn oversized_picture_description_keeps_its_frame() {
    let file = deck()
        .add(
            SLIDE,
            NewNode::wire("picture")
                .prop(Key::wire("src"), "data:image/png;base64,iVBORw0KGgo=")
                .prop(Key::wire("name"), "Photo")
                .prop(Key::wire("alt"), "Description"),
        )
        .unwrap()
        .file;
    let file = rewrite(&file, |xml| {
        xml.replace(
            r#"descr="Description""#,
            &format!("descr='{}'", "\"".repeat(11_000)),
        )
    });
    let dump = file.dump().unwrap();
    assert!(
        dump.warnings()
            .iter()
            .any(|warning| warning.property_wire() == Some("picture"))
    );
    let output = replay(&file);
    let restored = litchi_ops::open_bytes(output.to_bytes().unwrap()).unwrap();
    let picture = restored.get("/slide[1]/picture[1]").unwrap();
    assert_eq!(
        picture
            .view()
            .format()
            .unwrap()
            .find(|p| p.key() == "name")
            .unwrap()
            .to_string(),
        "Photo"
    );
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
            r#"<a:r><a:rPr dirty="0" lang="fr" cap="all"/>"#,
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
            "hidden",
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
        assert_eq!(
            replay(&source).get(TABLE).is_ok(),
            warning != "hidden",
            "{new}"
        );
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

#[test]
fn unsupported_cell_paint_and_mixed_paragraph_spacing_are_reported() {
    let file = deck();
    for (from, to) in [
        (
            "<a:tcPr/>",
            r#"<a:tcPr><a:lnL w="12700"><a:solidFill><a:schemeClr val="accent2"/></a:solidFill></a:lnL></a:tcPr>"#,
        ),
        ("<a:r>", r#"<a:r><a:rPr><a:noFill/></a:rPr>"#),
        (
            "<a:p>",
            r#"<a:p><a:pPr rtl="0"/><a:r><a:t>First</a:t></a:r></a:p><a:p><a:pPr rtl="1"><a:spcBef><a:spcPts val="1200"/></a:spcBef></a:pPr>"#,
        ),
    ] {
        let source = rewrite(&file, |xml| xml.replacen(from, to, 1));
        let warnings = table_warnings(&source);
        assert!(
            warnings
                .iter()
                .any(|w| w.contains("formatting") && w.contains(TABLE)),
            "{to}: {warnings:?}"
        );
        assert!(replay(&source).get(TABLE).is_ok());
    }
}

#[test]
fn each_table_paragraph_keeps_its_line_spacing() {
    let file = rewrite(&deck(), |xml| {
        xml.replacen("<a:p>",r#"<a:p><a:pPr><a:lnSpc><a:spcPct val="125000"/></a:lnSpc></a:pPr><a:r><a:t>First</a:t></a:r></a:p><a:p><a:pPr><a:lnSpc><a:spcPct val="175000"/></a:lnSpc></a:pPr>"#,1)
    });
    let restored = replay(&file);
    for n in 1..=2 {
        let path = format!("{TABLE}/tr[1]/tc[1]/paragraph[{n}]");
        let spacing = |doc: &File| {
            doc.get(path.as_str())
                .unwrap()
                .view()
                .format()
                .unwrap()
                .find(|p| p.key() == "lineSpacing")
                .unwrap()
                .to_string()
        };
        assert_eq!(spacing(&restored), spacing(&file));
    }
}

#[test]
fn a_long_typeface_does_not_invalidate_the_cell_text() {
    for n in [1024, 1025] {
        let file = rewrite(&deck(), |xml| {
            xml.replace(
                "<a:r><a:t>",
                &format!(
                    r#"<a:r><a:rPr><a:latin typeface="{}"/></a:rPr><a:t>"#,
                    "f".repeat(n)
                ),
            )
        });
        assert_eq!(
            file.dump()
                .unwrap()
                .warnings()
                .iter()
                .any(|e| e.message().contains("cell formatting")),
            n > 1024
        );
        let table = replay(&file);
        assert_eq!(
            table
                .get("/slide[1]/table[1]/tr[1]/tc[1]")
                .unwrap()
                .view()
                .text()
                .unwrap()
                .as_deref(),
            Some("a")
        );
    }
}

#[path = "pptx_dump_tables/limits.rs"]
mod limits;

#[test]
fn identical_run_marks_share_one_cell_assignment_only_when_every_cell_matches() {
    let source = deck()
        .add(
            SLIDE,
            NewNode::wire("table").prop(Key::wire("data"), "next"),
        )
        .unwrap()
        .file;
    let uniform = rewrite(&source, |xml| {
        xml.replace("<a:r>", r#"<a:r><a:rPr b="1"/>"#)
            .replace(r#"<a:rPr b="1"/><a:t>next"#, "<a:t>next")
    });
    let plain = rewrite(&uniform, |xml| {
        xml.replace(r#"<a:rPr b="1"/><a:t>d"#, "<a:t>d")
    });
    let different = rewrite(&uniform, |xml| {
        xml.replace(r#"<a:rPr b="1"/><a:t>d"#, r#"<a:rPr b="0"/><a:t>d"#)
    });
    for (file, all) in [(&uniform, true), (&plain, false), (&different, false)] {
        let dump = file.dump().unwrap();
        assert_eq!(dump.items().len() == 6, all);
        let output = replay(file);
        for (table, row, col) in [(1, 1, 1), (1, 1, 2), (1, 2, 1), (1, 2, 2), (2, 1, 1)] {
            let path = format!("{SLIDE}/table[{table}]/tr[{row}]/tc[{col}]/paragraph[1]/run[1]");
            let bold = output
                .get(&path)
                .unwrap()
                .view()
                .format()
                .unwrap()
                .find(|p| p.key() == "bold")
                .is_some_and(|p| p.to_string() == "true");
            assert_eq!(bold, table == 1 && (all || (row, col) != (2, 2)));
        }
    }
}

#[test]
fn every_segment_of_a_multiline_run_keeps_its_format() {
    for (first, second) in [("a\nb", "bye"), ("a", "b\nbye")] {
        let file = rewrite(&deck(), |xml| {
            xml.replacen("<a:r><a:t>a</a:t></a:r>",&format!(r#"<a:r><a:rPr b="1" sz="2000"/><a:t>{first}</a:t></a:r><a:r><a:rPr b="0" sz="2000"/><a:t>{second}</a:t></a:r>"#),1)
        });
        let output = replay(&file);
        for i in 1..=3 {
            let path = format!("{TABLE}/tr[1]/tc[1]/paragraph[1]/run[{i}]");
            let run = output.get(&path).unwrap();
            for (key, value) in [
                ("size", "20pt"),
                (
                    "bold",
                    if i == 1 || (i == 2 && first.contains('\n')) {
                        "true"
                    } else {
                        "false"
                    },
                ),
            ] {
                assert_eq!(
                    run.view()
                        .format()
                        .unwrap()
                        .find(|p| p.key() == key)
                        .map(|p| p.to_string())
                        .as_deref(),
                    Some(value),
                    "{path} {key}"
                );
            }
        }
    }
}
