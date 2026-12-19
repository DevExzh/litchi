//! Small producer variants with frozen opening, getter and display outcomes.
use super::*;
use std::io::{Cursor, Read, Write};

fn variant(name: &str, part: &str, change: impl FnOnce(&str) -> String) -> Vec<u8> {
    let path = Path::new(env!("CARGO_MANIFEST_DIR"))
        .join("../../test-data")
        .join(name);
    let mut input = zip::ZipArchive::new(std::fs::File::open(path).unwrap()).unwrap();
    let mut out = zip::ZipWriter::new(Cursor::new(Vec::new()));
    let mut replace = Some(change);
    for i in 0..input.len() {
        let mut file = input.by_index(i).unwrap();
        let mut bytes = Vec::new();
        file.read_to_end(&mut bytes).unwrap();
        if file.name().unwrap() == part {
            let new = replace.take().unwrap()(std::str::from_utf8(&bytes).unwrap());
            assert_ne!(bytes, new.as_bytes());
            bytes = new.into_bytes();
        }
        out.start_file(
            file.name().unwrap().into_owned(),
            zip::write::SimpleFileOptions::default(),
        )
        .unwrap();
        out.write_all(&bytes).unwrap();
    }
    assert!(replace.is_none());
    out.finish().unwrap().into_inner()
}

fn owners(bytes: &[u8]) -> impl Iterator<Item = File> + '_ {
    [SourceMode::Auto, SourceMode::Eager]
        .into_iter()
        .map(move |mode| {
            open_bytes_with(bytes.to_vec(), &OpenOptions::new().source_mode(mode)).unwrap()
        })
}

#[test]
fn slide_text_joins_styled_runs_and_keeps_cell_paragraphs() {
    let chart = include_bytes!("../../../../test-data/ooxml/pptx/line-chart.pptx");
    for file in owners(chart) {
        assert_eq!(file.text().unwrap(), "My Line Chart");
    }

    let table = include_bytes!("../../../../test-data/poi/test-data/slideshow/bug62513.pptx");
    for file in owners(table) {
        for (path, expected) in [
            ("/slide[12]/table[1]/tr[2]/tc[3]", "$36,553.39 "),
            (
                "/slide[12]/table[1]/tr[8]/tc[2]",
                "CNIA Rep Travel -\nANIA – Caring Conf =  \n$2551.85",
            ),
        ] {
            let cell = file.get(path).unwrap();
            assert_eq!(cell.view().text().unwrap().as_deref(), Some(expected));
        }
    }
}

#[test]
fn markdown_keeps_table_headers_and_rows_together() {
    let bytes = include_bytes!("../../../../test-data/ooxml/pptx/legacy-conversion/results.pptx");
    for file in owners(bytes) {
        let markdown = file.to_markdown().unwrap();
        assert!(markdown.contains("| North | South |\n"));
        assert!(markdown.contains("| 12 | 18 |\n"));
    }
}

fn display(file: &File, path: &str, key: &str) -> Option<String> {
    file.get(path)
        .unwrap()
        .view()
        .format()
        .unwrap()
        .find(|v| v.key() == key)
        .map(|v| v.to_string())
}

const SHAPES: &str = "ooxml/pptx/shapes.pptx";
const SLIDE: &str = "ppt/slides/slide1.xml";

#[test]
fn local_property_namespaces_keep_cell_padding_readable() {
    let path = "/slide[1]/table[1]/tr[1]/tc[1]";
    for prefix in ["q:", ""] {
        let declaration = if prefix.is_empty() {
            "xmlns"
        } else {
            "xmlns:q"
        };
        let deck = |suffix: &str| {
            variant(SHAPES, SLIDE, |s| {
                s.replacen("<a:tcPr/>",&format!(r#"<{prefix}tcPr {declaration}="http://schemas.openxmlformats.org/drawingml/2006/{suffix}" marL="25400"/>"#),1)
            })
        };
        let bytes = deck("ma&#x69;n");
        // The historical projection reports margins by local name. Matching
        // that value is a no-op. The cell's one property block is the
        // margin's owner however its binding reads: a new value changes it
        // in place and keeps its declaration.
        unchanged_display(&bytes, path, "padding.left", "2pt");
        let literal = deck("main");
        for file in owners(&bytes).chain(owners(&literal)) {
            let changed = file
                .set(
                    path,
                    litchi_ops::props! {litchi_ops::Key::wire("padding.left")=>"4pt"},
                )
                .unwrap();
            assert_eq!(
                display(&changed, path, "padding.left").as_deref(),
                Some("4pt")
            );
            let saved = changed.to_bytes().unwrap();
            let mut zip = zip::ZipArchive::new(Cursor::new(saved)).unwrap();
            let mut xml = String::new();
            zip.by_name(SLIDE)
                .unwrap()
                .read_to_string(&mut xml)
                .unwrap();
            assert_eq!(xml.matches(r#"marL="50800""#).count(), 1, "{xml}");
            assert!(
                xml.contains(&format!("<{prefix}tcPr {declaration}=")),
                "{xml}"
            );
        }
    }
}

fn unchanged_display(bytes: &[u8], path: &str, key: &str, expected: &str) {
    for file in owners(bytes) {
        assert_eq!(
            display(&file, path, key).as_deref(),
            Some(expected),
            "{path} {key}"
        );
        let out = file
            .set(
                path,
                litchi_ops::props! { litchi_ops::Key::wire(key)=>expected },
            )
            .unwrap();
        assert!(out.to_bytes().unwrap() == bytes);
    }
}

#[test]
fn scalar_display_and_reapplication_preserve_producer_precision() {
    let run = "/slide[1]/shape[1]/paragraph[1]/run[1]";
    for (raw, expected) in [
        ("-1", "0%"),
        ("2", "0%"),
        ("30123", "30.12%"),
        ("11111", "11.11%"),
        ("12345", "12.35%"),
        ("10005", "10.01%"),
        ("-5555", "-5.55%"),
        ("-2", "0%"),
        ("1", "0%"),
        ("12344", "12.34%"),
        ("50001", "50%"),
        ("-22222", "-22.22%"),
        ("80212", "80.21%"),
        ("10", "0.01%"),
        ("20000", "20%"),
    ] {
        let bytes = variant(SHAPES, SLIDE, |s| {
            s.replacen("<a:rPr ", &format!(r#"<a:rPr baseline="{raw}" "#), 1)
        });
        unchanged_display(&bytes, run, "baseline", expected);
    }
    let picture = "/slide[1]/picture[1]";
    for (raw, aggregate, edge) in [
        ("0.0001", "0", "0.0001"),
        ("1.2345", "1.234", "1.2345"),
        ("15.55555", "15.556", "15.55555"),
        ("-0.00002", "0", "-2E-05"),
        ("9.0001", "9", "9.0001"),
        ("2.888888", "2.889", "2.888888"),
        ("0.1", "0.1", "0.1"),
        ("0.12", "0.12", "0.12"),
        ("2.55", "2.55", "2.55"),
        ("7.003", "7.003", "7.003"),
    ] {
        let bytes = variant(SHAPES, SLIDE, |s| {
            s.replacen(
                "<a:stretch>",
                &format!(r#"<a:srcRect r="{raw}%"/><a:stretch>"#),
                1,
            )
        });
        unchanged_display(&bytes, picture, "crop", &format!("0,0,{aggregate},0"));
        unchanged_display(&bytes, picture, "cropRight", edge);
    }
    for raw in ["  rect ", " rect", "rect ", "rect", "\trect\t"] {
        let bytes = variant(SHAPES, SLIDE, |s| {
            s.replacen(
                r#"prst="rect""#,
                &format!(r#"prst="{}""#, raw.replace('r', "&#114;")),
                1,
            )
        });
        unchanged_display(
            &bytes,
            "/slide[1]/shape[1]",
            "geometry",
            &raw.replace('\t', " "),
        );
    }
}

#[test]
fn public_column_projection_retains_integer_admission() {
    for raw in ["1in", "1.234cm", "1.5pt", "2.5pt", "1.45mm"] {
        let bytes = variant(SHAPES, SLIDE, |s| {
            s.replacen(
                r#"<a:gridCol w="1574800""#,
                &format!(r#"<a:gridCol w="{raw}""#),
                1,
            )
        });
        for file in owners(&bytes) {
            let read = file
                .get("/slide[1]/table[1]/col[1]")
                .and_then(|node| node.view().format().map(|_| ()));
            assert_eq!(
                read.err().map(|e| e.code()),
                Some(litchi_ops::Code::CorruptFile)
            );
            assert!(display(&file, "/slide[1]/table[1]", "colWidths").is_some());
        }
    }
}

#[test]
fn smartart_navigation_uses_authored_model_identifiers() {
    let guid = "{A7EA3B7F-5B3F-4C63-9F69-E81A4AD882F8}";
    for (id, source, count) in [
        (" 0 ", "0", "0"),
        ("0", "0", "5"),
        ("-0", "0", "0"),
        ("+000", "0", "0"),
        ("&#48;", "0", "5"),
        ("0", " 0 ", "4"),
        ("0", "&#48;", "5"),
        (&format!(" {guid} "), guid, "0"),
        (guid, &format!(" {guid} "), "4"),
    ] {
        let bytes = variant("ooxml/pptx/SmartArt.pptx", "ppt/diagrams/data1.xml", |s| {
            s.replace(guid, if id.contains('{') { guid } else { "0" })
                .replacen(
                    &format!(r#"modelId="{}""#, if id.contains('{') { guid } else { "0" }),
                    &format!(r#"modelId="{id}""#),
                    1,
                )
                .replacen(
                    &format!(r#"srcId="{}""#, if id.contains('{') { guid } else { "0" }),
                    &format!(r#"srcId="{source}""#),
                    1,
                )
        });
        for file in owners(&bytes) {
            assert_eq!(
                display(&file, "/slide[1]/smartart[1]", "nodeCount").as_deref(),
                Some(count),
                "{id} {source}"
            );
        }
    }
}

#[test]
fn whitespace_in_slide_ids_keeps_opening_and_theme_error_classes() {
    use litchi_ops::Code;
    for (name, theme) in [
        (SHAPES, None),
        ("ooxml/pptx/sample.pptx", Some(Code::InvalidValue)),
        (
            "poi/test-data/slideshow/45545_Comment.pptx",
            Some(Code::InvalidValue),
        ),
    ] {
        let bytes = variant(name, "ppt/presentation.xml", |xml| {
            let mut xml = xml.to_owned();
            let tag = xml.find("<p:sldId ").unwrap();
            let first = tag + xml[tag..].find(" id=\"").unwrap() + 5;
            let end = first + xml[first..].find('"').unwrap();
            xml.insert(end, ' ');
            xml.insert(first, ' ');
            xml
        });
        let auto = open_bytes_with(
            bytes.clone(),
            &OpenOptions::new().source_mode(SourceMode::Auto),
        );
        assert_eq!(
            auto.err().map(|error| error.code()),
            Some(Code::CorruptFile),
            "{name}"
        );
        let eager =
            open_bytes_with(bytes, &OpenOptions::new().source_mode(SourceMode::Eager)).unwrap();
        assert!(eager.get("/").is_ok());
        assert_eq!(
            eager.get("/theme").err().map(|error| error.code()),
            theme,
            "{name}"
        );
    }
}

#[test]
fn shape_index_keeps_lexical_id_and_bounds_admission() {
    let bytes = variant(SHAPES, SLIDE, |xml| {
        let mut out = xml.to_string();
        let first = out.find("<p:sp>").unwrap();
        for token in ["<p:cNvPr id=\"", "<a:off x=\""] {
            let at = first + out[first..].find(token).unwrap() + token.len();
            out.insert(at, ' ');
        }
        out
    });
    let deck =
        pptx::SourceBackedPresentation::from_read_at(Arc::new(OwnedSource::new(bytes))).unwrap();
    let slide = deck.slides().next().unwrap();
    let scene = slide.scene().unwrap();
    let shape = scene.views().next().unwrap();
    assert_eq!(shape.id(), None);
    assert!(shape.bounds().is_none());
}

#[test]
fn scalar_read_errors_are_part_of_the_public_projection() {
    use litchi_ops::Code::{CorruptFile, InvalidValue};
    let shape = "/slide[1]/shape[1]";
    let run = "/slide[1]/shape[1]/paragraph[1]/run[1]";
    let para = "/slide[1]/shape[1]/paragraph[1]";
    let table = "/slide[1]/table[1]";
    let cell = "/slide[1]/table[1]/tr[1]/tc[1]";
    for (path, old, new, code) in [
        (shape, r#"wrap="square""#, r#"wrap="invalid""#, InvalidValue),
        (
            shape,
            "<p:spPr><a:xfrm>",
            r#"<p:spPr><a:xfrm flipH="invalid">"#,
            InvalidValue,
        ),
        (
            run,
            "<a:rPr ",
            r#"<a:rPr baseline="80.00001%" "#,
            InvalidValue,
        ),
        (run, "<a:rPr ", r#"<a:rPr b="bad" "#, InvalidValue),
        (
            para,
            "<a:p><a:r>",
            r#"<a:p><a:pPr lvl="-0"/><a:r>"#,
            InvalidValue,
        ),
        (
            para,
            "<a:p><a:r>",
            r#"<a:p><a:pPr><a:spcBef><a:spcPts val="-0"/></a:spcBef></a:pPr><a:r>"#,
            InvalidValue,
        ),
        (table, r#"bandRow="1""#, r#"bandRow=" true ""#, CorruptFile),
        (table, r#"bandRow="1""#, r#"bandRow="broken""#, CorruptFile),
        (cell, "<a:tcPr/>", r#"<a:tcPr marR="1.5pt"/>"#, CorruptFile),
        (
            cell,
            "<a:tcPr/>",
            r#"<a:tcPr marR="invalid"/>"#,
            CorruptFile,
        ),
    ] {
        let bytes = variant(SHAPES, SLIDE, |xml| xml.replacen(old, new, 1));
        for file in owners(&bytes) {
            let read = file.get(path).and_then(|n| n.view().format().map(|_| ()));
            assert_eq!(read.err().map(|e| e.code()), Some(code), "{path} {new}");
        }
    }
}

#[test]
fn font_bytes_and_chart_axis_ids_keep_their_original_numeric_admission() {
    use litchi_ops::Code::{CorruptFile, InvalidValue};
    let comments = "poi/test-data/slideshow/45545_Comment.pptx";
    let visual = "microsoft-office/powerpoint/powerpoint-visual-objects.pptx";
    for (src, part, path, element, attrs, expected) in [
        (
            comments,
            "ppt/slides/slide9.xml",
            "/slide[9]/shape[2]/paragraph[1]",
            "a:buFont",
            &["pitchFamily", "charset"][..],
            InvalidValue,
        ),
        (
            comments,
            "ppt/slides/slide3.xml",
            "/slide[3]/shape[5]/paragraph[1]/run[1]",
            "a:latin",
            &["pitchFamily", "charset"][..],
            InvalidValue,
        ),
        (
            visual,
            "ppt/charts/chart1.xml",
            "/slide[4]/chart[1]",
            "c:axId",
            &["val"][..],
            CorruptFile,
        ),
        (
            visual,
            "ppt/charts/chart1.xml",
            "/slide[4]/chart[1]",
            "c:crossAx",
            &["val"][..],
            CorruptFile,
        ),
    ] {
        for attr in attrs {
            let bytes = variant(src, part, |xml| {
                let mut output = xml.to_string();
                let tag = xml.find(&format!("<{element} ")).unwrap();
                let key = format!(" {attr}=\"");
                let start = tag + xml[tag..].find(&key).unwrap() + key.len();
                let end = start + xml[start..].find('"').unwrap();
                assert!(!xml[tag..end].contains('>'));
                output.replace_range(start..end, " 0 ");
                output
            });
            for file in owners(&bytes) {
                let read = file.get(path).and_then(|n| n.view().format().map(|_| ()));
                assert_eq!(
                    read.err().map(|e| e.code()),
                    Some(expected),
                    "{element} {attr}"
                );
            }
        }
    }
}

#[test]
fn existing_cell_projections_keep_local_names_and_raw_attribute_values() {
    use litchi_ops::Code::CorruptFile;
    let path = "/slide[1]/table[1]/tr[1]/tc[1]";
    for (properties, key, expected) in [
        (r#"<a:tcPr anchor="c&#116;r"/>"#, "valign", None),
        (r#"<a:tcPr anchor=" ctr "/>"#, "valign", None),
        (r#"<a:tcPr anchor="ctr"/>"#, "valign", Some("center")),
        (
            r#"<a:tcPr><a:solidFill><a:schemeClr val="accent&#49;"/></a:solidFill></a:tcPr>"#,
            "fill",
            None,
        ),
        (
            r#"<a:tcPr xmlns:a="urn:foreign" marL="25400"/>"#,
            "padding.left",
            Some("2pt"),
        ),
        (
            r#"<a:tcPr><a:solidFill><a:srgbClr xmlns:a="urn:foreign" val="FF0000"/></a:solidFill></a:tcPr>"#,
            "fill",
            Some("#FF0000"),
        ),
    ] {
        let bytes = variant(SHAPES, SLIDE, |s| s.replacen("<a:tcPr/>", properties, 1));
        for file in owners(&bytes) {
            assert_eq!(
                display(&file, path, key).as_deref(),
                expected,
                "{properties}"
            );
            if let Some(value) = expected {
                let applied = file
                    .set(path, litchi_ops::props! {litchi_ops::Key::wire(key)=>value})
                    .unwrap();
                assert!(applied.to_bytes().unwrap() == bytes);
            }
        }
    }
    for value in ["FF&#48;000", " FF0000 ", "FF00ZZ", "&#32;FF0000"] {
        let bytes = variant(SHAPES, SLIDE, |s| {
            s.replacen("<a:tcPr/>",&format!(r#"<a:tcPr marL="25400"><a:solidFill><a:srgbClr val="{value}"/></a:solidFill></a:tcPr>"#),1)
        });
        let deck =
            pptx::SourceBackedPresentation::from_read_at(Arc::new(OwnedSource::new(bytes.clone())))
                .unwrap();
        let slide = deck.slides().next().unwrap();
        let scene = slide.scene().unwrap();
        let handle = scene
            .roots()
            .find(|h| matches!(h.view(), Shape::Table(_)))
            .unwrap();
        let cell = handle.table().unwrap().cell(0, 0).unwrap().unwrap();
        assert!(matches!(cell.fill(), Err(pptx::Error::Invalid(_))));
        assert!(matches!(cell.properties(), Err(pptx::Error::Invalid(_))));
        for file in owners(&bytes) {
            let read = file.get(path).and_then(|n| n.view().format().map(|_| ()));
            assert_eq!(read.err().map(|e| e.code()), Some(CorruptFile), "{value}");
        }
    }
}

#[test]
fn table_dimensions_and_query_filters_include_publicly_enumerated_descendants() {
    const TABLE: &str = "/slide[1]/table[1]";
    for (close, extension, rows, cols) in [
        ("</a:tblPr>", r#"<a:tr h="1"><a:tc/></a:tr>"#, "3", "1"),
        ("</a:tblPr>", r#"<a:tr h="1"/>"#, "3", "0"),
        ("</a:tr>", "<a:tc/>", "2", "4"),
    ] {
        let bytes = variant(SHAPES, SLIDE, |xml| {
            xml.replacen(close,&format!(r#"<a:extLst><a:ext uri="urn:probe"><v:payload xmlns:v="urn:test">{extension}</v:payload></a:ext></a:extLst>{close}"#),1)
        });
        for file in owners(&bytes) {
            for (key, expect) in [("rows", rows), ("cols", cols)] {
                assert_eq!(display(&file, TABLE, key).as_deref(), Some(expect));
                let selector = format!("table[{key}={expect}]");
                assert!(
                    file.query(selector.as_str()).unwrap().any(|n| n
                        .unwrap()
                        .positional_path()
                        .to_string()
                        == TABLE)
                );
            }
        }
    }
}

#[test]
fn explicit_transform_defaults_are_absent_from_get_and_query() {
    const SHAPE: &str = "/slide[1]/shape[1]";
    for (attrs, key, spelling) in [
        (r#"rot="0""#, "rotation", "0"),
        (r#"flipH="0" flipV="false""#, "flipH", "false"),
        (r#"flipH="0" flipV="false""#, "flipV", "false"),
    ] {
        let bytes = variant(SHAPES, SLIDE, |s| {
            s.replacen("<p:spPr><a:xfrm>", &format!("<p:spPr><a:xfrm {attrs}>"), 1)
        });
        for file in owners(&bytes) {
            assert_eq!(display(&file, SHAPE, key), None);
            let filter = format!("shape[{key}={spelling}]");
            assert!(
                !file.query(filter.as_str()).unwrap().any(|n| n
                    .unwrap()
                    .positional_path()
                    .to_string()
                    == SHAPE)
            );
            let after = file
                .set(
                    SHAPE,
                    litchi_ops::props! {litchi_ops::Key::wire(key)=>spelling},
                )
                .unwrap();
            assert!(after.to_bytes().unwrap() == bytes);
        }
    }
}

#[test]
fn optional_descriptors_never_hide_the_original_node() {
    let table = "/slide[1]/table[1]";
    let cell = "/slide[1]/table[1]/tr[1]/tc[1]";
    let shape = "/slide[1]/shape[1]";
    for (path, key, needle, replacement, absent) in [
        (
            table,
            "rows",
            "<a:tblGrid>",
            "<a:tblGrid/><a:tblGrid>",
            "colWidths",
        ),
        (
            table,
            "rows",
            r#"<a:gridCol w=""#,
            r#"<a:gridCol w="&n;"#,
            "colWidths",
        ),
        (
            table,
            "cols",
            r#"<a:tr h=""#,
            r#"<a:tr h="&n;"#,
            "rowHeight",
        ),
        (
            cell,
            "padding.left",
            "<a:tcPr/>",
            r#"<a:tcPr marL="25400"><a:lnL w="&n;"/></a:tcPr>"#,
            "border.left",
        ),
        (
            shape,
            "name",
            "<a:spAutoFit/>",
            r#"<a:normAutofit fontScale="&n;"/>"#,
            "fontScale",
        ),
        (
            shape,
            "name",
            "<a:noFill/>",
            r#"<a:noFill/><a:ln cap="&n;"/>"#,
            "lineCap",
        ),
        (
            "/slide[1]/picture[1]",
            "name",
            "<a:blip ",
            r#"<a:blip cstate="&n;" "#,
            "compressionState",
        ),
    ] {
        let bytes = variant(SHAPES, SLIDE, |xml| xml.replacen(needle, replacement, 1));
        for file in owners(&bytes) {
            assert!(
                display(&file, path, key).is_some(),
                "{path}.{key} after {replacement}"
            );
            assert_eq!(display(&file, path, absent), None);
            if path == table && absent == "colWidths" {
                assert!(display(&file, table, "rowHeight").is_some());
            }
        }
    }
}

#[test]
fn smartart_unicode_order_addresses_the_same_point_for_get_set_and_batch() {
    use litchi_ops::{BatchItem, BatchMode, Key, Props};
    const DATA: &str = "ppt/diagrams/data1.xml";
    const NODE: &str = "/slide[1]/smartart[1]/node[1]";
    for order in [
        "4",
        " 4 ",
        "&#160;4",
        "4&#160;",
        "&#x2003;4&#x2003;",
        "\u{a0}4",
    ] {
        let bytes = variant("ooxml/pptx/SmartArt.pptx", DATA, |xml| {
            let mut xml = xml.replacen(r#"srcOrd="4""#, &format!(r#"srcOrd="{order}""#), 1);
            for (prefix, label) in [("EC0D1448", "First"), ("B6892F9D", "Fifth")] {
                let start = xml
                    .find(&format!(r#"<dgm:pt modelId="{{{prefix}"#))
                    .unwrap();
                let end = start + xml[start..].find("</dgm:pt>").unwrap();
                let point = xml[start..end]
                    .replace(r#"phldr="1""#, r#"phldr="0""#)
                    .replacen("<a:p>", &format!("<a:p><a:r><a:t>{label}</a:t></a:r>"), 1);
                xml.replace_range(start..end, &point);
            }
            xml
        });
        for file in owners(&bytes) {
            assert_eq!(
                file.get(NODE).unwrap().view().text().unwrap().as_deref(),
                Some("First"),
                "{order}"
            );
            let fields = Props::new().with(Key::wire("text"), "MOD");
            let direct = file.set(NODE, fields.clone()).unwrap();
            let mut item = BatchItem::new("set");
            item.path = Some(NODE.into());
            item.props = Some(fields);
            let batch = file.batch([item], BatchMode::Atomic).unwrap();
            for output in [&direct, batch.file()] {
                let mut archive =
                    zip::ZipArchive::new(Cursor::new(output.to_bytes().unwrap())).unwrap();
                let mut data = String::new();
                archive
                    .by_name(DATA)
                    .unwrap()
                    .read_to_string(&mut data)
                    .unwrap();
                let marked = data
                    .split("<dgm:pt ")
                    .filter(|point| point.contains(">MOD<"))
                    .collect::<Vec<_>>();
                assert_eq!(marked.len(), 1);
                assert!(marked[0].starts_with(r#"modelId="{EC0D1448-"#), "{order}");
                assert!(data.contains(">Fifth<"));
            }
            assert!(file.to_bytes().unwrap() == bytes);
        }
    }
}

#[test]
fn a_second_interpretation_of_the_smartart_parent_cannot_retarget_nodes() {
    let root = "{A7EA3B7F-5B3F-4C63-9F69-E81A4AD882F8}";
    let bytes = variant("ooxml/pptx/SmartArt.pptx", "ppt/diagrams/data1.xml", |s| {
        s.replacen(
            &format!(r#"srcId="{root}""#),
            &format!(r#"srcId=" {root} ""#),
            1,
        )
    });
    for file in owners(&bytes) {
        let err = file
            .set(
                "/slide[1]/smartart[1]/node[1]",
                litchi_ops::props! { litchi_ops::Key::wire("text")=>"MOD"},
            )
            .err()
            .unwrap();
        assert_eq!(err.code(), litchi_ops::Code::UnsupportedCapability);
        assert!(file.to_bytes().unwrap() == bytes);
    }
}

#[test]
fn native_table_style_ids_do_not_enter_the_getter_or_selector_domain() {
    let src = std::fs::read(
        Path::new(env!("CARGO_MANIFEST_DIR"))
            .join("../../test-data")
            .join(SHAPES),
    )
    .unwrap();
    let table = "/slide[1]/table[1]";
    for file in owners(&src) {
        let updated = file
            .set(
                table,
                litchi_ops::props! {litchi_ops::Key::wire("style")=>"medium2-accent2"},
            )
            .unwrap();
        for f in [&file, &updated] {
            assert_eq!(display(f, table, "style"), None);
            for selector in [
                "table[style]",
                "table[style=medium2-accent1]",
                "table[style=medium2-accent2]",
            ] {
                assert_eq!(f.query(selector).unwrap().count(), 0, "{selector}");
            }
        }
        let bytes = updated.to_bytes().unwrap();
        let repeated = updated
            .set(
                table,
                litchi_ops::props! {litchi_ops::Key::wire("style")=>"medium2-accent2"},
            )
            .unwrap();
        assert!(repeated.to_bytes().unwrap() == bytes);
    }
}

#[test]
fn transform_booleans_keep_unicode_trimming_and_error_behavior() {
    let path = "/slide[1]/shape[1]";
    for (input, want) in [
        ("&#160;true", Some("true")),
        ("1&#x202F;", Some("true")),
        ("\u{a0}true", Some("true")),
        ("&#x2002;1", Some("true")),
        ("&#x85;false", None),
        ("1&#x2009;", Some("true")),
        ("\t1\n", Some("true")),
    ] {
        for key in ["flipH", "flipV"] {
            let bytes = variant(SHAPES, SLIDE, |s| {
                s.replacen(
                    "<p:spPr><a:xfrm>",
                    &format!(r#"<p:spPr><a:xfrm {key}="{input}">"#),
                    1,
                )
            });
            for file in owners(&bytes) {
                assert_eq!(display(&file, path, key).as_deref(), want, "{input}");
                let selector = format!("shape[{key}=true]");
                assert_eq!(
                    file.query(selector.as_str()).unwrap().any(|v| v
                        .unwrap()
                        .positional_path()
                        .to_string()
                        == path),
                    want.is_some()
                );
            }
        }
    }
}
