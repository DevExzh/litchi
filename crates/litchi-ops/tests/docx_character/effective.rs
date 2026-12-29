//! Effective properties are read-only. Only the requested node or query predicate needs them.
use super::{RUN, assert_value, document, props, replay};

#[test]
fn style_sources_first_run_and_direct_overrides() {
    let file = document(
        r#"<w:p><w:pPr><w:pStyle w:val="Child"/></w:pPr><w:r><w:rPr><w:rStyle w:val="Face"/><w:rtl w:val="0"/></w:rPr><w:t>A</w:t></w:r><w:r><w:rPr><w:i w:val="0"/></w:rPr><w:t>B</w:t></w:r></w:p>"#,
        r#"<w:style w:type="paragraph" w:styleId="Base"><w:pPr><w:spacing w:line="360" w:before="120" w:after="180"/><w:jc w:val="center"/><w:bidi/></w:pPr><w:rPr><w:b/><w:i/><w:strike/><w:highlight w:val="yellow"/><w:color w:val="auto"/></w:rPr></w:style>
        <w:style w:type="paragraph" w:styleId="Child"><w:basedOn w:val="Base"/><w:rPr><w:rFonts w:eastAsia="SimSun"/></w:rPr></w:style>
        <w:style w:type="character" w:styleId="Face"><w:rPr><w:rFonts w:asciiTheme="majorAscii"/><w:b/><w:color w:val="010203" w:themeColor="accent1"/><w:u w:val="double"/></w:rPr></w:style>"#,
    );
    for path in ["/body/p[1]", RUN] {
        for (key, value) in [
            ("size", "11pt"),
            ("size.src", "/docDefaults"),
            ("font.ascii", "Calibri"),
            ("font.ascii.src", "/styles/Face"),
            ("font.eastAsia", "SimSun"),
            ("font.cs", "Calibri"),
            ("font.hAnsi", "Calibri"),
            ("bold", "false"),
            ("italic", "true"),
            ("italic.src", "/styles/Base"),
            ("underline", "double"),
            ("rtl", "false"),
            ("color", "#4F81BD"),
        ] {
            assert_value(&file, path, &format!("effective.{key}"), value);
        }
    }
    let run = file.get(RUN).unwrap();
    assert_eq!(
        run.get(litchi_ops::vocab::keys::effective::BOLD).unwrap(),
        Some(false)
    );
    assert_value(&file, RUN, "effective.rtl.src", RUN);
    assert!(
        !run.view_with(litchi_ops::node::ViewOptions::default().depth(0))
            .format()
            .unwrap()
            .any(|p| p.key().starts_with("effective."))
    );
    for (key, value) in [
        ("alignment", "center"),
        ("direction", "rtl"),
        ("lineSpacing", "1.5x"),
        ("spaceBefore", "6pt"),
        ("spaceAfter", "9pt"),
        ("strike", "true"),
        ("highlight", "yellow"),
    ] {
        assert_value(&file, "/styles/Child", &format!("effective.{key}"), value);
        assert_value(
            &file,
            "/styles/Child",
            &format!("effective.{key}.src"),
            "/styles/Base",
        );
    }
    let second = "/body/p[1]/r[2]";
    assert_value(&file, second, "italic", "false");
    assert_value(&file, second, "effective.color", "auto");
    assert!(
        !file
            .get(second)
            .unwrap()
            .view()
            .format()
            .unwrap()
            .any(|p| p.key().starts_with("effective.italic"))
    );
    for q in [
        "r[effective.bold=false][effective.italic=true]",
        "p[style=Child][effective.size=11pt]",
        "r[effective.color.src=/styles/Face]",
    ] {
        assert_eq!(
            file.query(q)
                .unwrap()
                .collect::<litchi_ops::Result<Vec<_>>>()
                .unwrap()
                .len(),
            1,
            "{q}"
        );
    }
    let plain = file.query("r").unwrap().next().unwrap().unwrap();
    assert!(
        !plain
            .view()
            .format()
            .unwrap()
            .any(|p| p.key().starts_with("effective."))
    );
    assert!(file.set(RUN, props(&[("effective.bold", "true")])).is_err());
}

#[test]
fn read_only_mark_and_pattern_values_do_not_enter_replay() {
    let file = document(
        r#"<w:p><w:pPr><w:rPr><w:kern w:val="28"/></w:rPr></w:pPr><w:r><w:rPr><w:shd w:val="pct15" w:fill="CCDDEE" w:color="FF0000"/></w:rPr><w:t>text</w:t></w:r></w:p><w:p><w:pPr><w:rPr><w:kern w:val="22"/></w:rPr></w:pPr></w:p>"#,
        "",
    );
    for doc in [&file, &replay(&file).0] {
        assert_value(doc, "/body/p[2]", "kern", "22");
        assert_value(doc, "/body/p[1]", "markRPr.kern", "28");
        assert_value(doc, RUN, "shading.val", "pct15");
        assert_value(doc, RUN, "shading.fill", "#CCDDEE");
        assert_value(doc, RUN, "shading.color", "#FF0000");
        assert_eq!(doc.query("p[kern]").unwrap().count(), 1);
    }
}

#[test]
fn table_regions_and_cyclic_style_chains_are_scoped() {
    let file = document(
        r#"
        <w:tbl><w:tblPr><w:tblStyle w:val="Grid"/><w:tblLook w:val="0420"/></w:tblPr>
          <w:tr><w:tc><w:p><w:r><w:t>A</w:t></w:r></w:p></w:tc></w:tr>
          <w:tr><w:tc><w:p><w:r><w:t>B</w:t></w:r></w:p></w:tc></w:tr>
        </w:tbl>
        <w:p><w:pPr><w:pStyle w:val="Loop"/></w:pPr><w:r><w:t>C</w:t></w:r></w:p>"#,
        r#"<w:style w:type="table" w:styleId="Grid"><w:rPr><w:sz w:val="30"/></w:rPr>
          <w:tblPr><w:tblStyleRowBandSize w:val="1"/></w:tblPr>
          <w:tblStylePr w:type="band1Horz"><w:rPr><w:color w:val="11AA77"/></w:rPr></w:tblStylePr>
          <w:tblStylePr w:type="firstRow"><w:rPr><w:b/></w:rPr></w:tblStylePr></w:style>
        <w:style w:type="paragraph" w:styleId="Loop"><w:basedOn w:val="Parent"/><w:rPr><w:b w:val="0"/></w:rPr></w:style>
        <w:style w:type="paragraph" w:styleId="Parent"><w:basedOn w:val="Loop"/><w:rPr><w:b/><w:i/></w:rPr></w:style>"#,
    );
    assert_value(
        &file,
        "/body/tbl[1]/tr[1]/tc[1]/p[1]",
        "effective.bold.src",
        "/styles/Grid",
    );
    assert_value(
        &file,
        "/body/tbl[1]/tr[2]/tc[1]/p[1]/r[1]",
        "effective.size",
        "15pt",
    );
    assert_value(
        &file,
        "/body/tbl[1]/tr[2]/tc[1]/p[1]/r[1]",
        "effective.color",
        "#11AA77",
    );
    assert_value(&file, RUN, "effective.italic.src", "/styles/Parent");
    assert_value(&file, RUN, "effective.bold", "false");
    let rows = file
        .query("r[effective.bold=true]")
        .unwrap()
        .map(|r| r.unwrap().view().path().to_string())
        .collect::<Vec<_>>();
    assert_eq!(rows, ["/body/tbl[1]/tr[1]/tc[1]/p[1]/r[1]"]);
}

#[test]
fn level_paragraph_properties_and_marker_fonts_have_different_scopes() {
    use litchi_docx::{
        numbering, properties,
        styles::catalog::{
            Catalog,
            effective::{Resolver, Source},
        },
    };
    use std::sync::Arc;
    let catalog=Catalog::from_xml(Arc::new(br#"<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
        <w:style w:type="paragraph" w:styleId="Body"><w:pPr><w:spacing w:before="120"/></w:pPr><w:rPr><w:sz w:val="30"/></w:rPr></w:style>
        <w:style w:type="paragraph" w:styleId="Listed"><w:basedOn w:val="Body"/><w:pPr><w:numPr><w:numId w:val="7"/></w:numPr></w:pPr></w:style>
    </w:styles>"#.to_vec())).unwrap();
    let numbers=numbering::catalog::Catalog::from_xml(Arc::new(br#"<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
        <w:abstractNum w:abstractNumId="8"><w:lvl w:ilvl="0"><w:pPr><w:spacing w:before="400" w:after="260"/></w:pPr><w:rPr><w:sz w:val="48"/></w:rPr></w:lvl></w:abstractNum>
        <w:num w:numId="7"><w:abstractNumId w:val="8"/></w:num>
    </w:numbering>"#.to_vec())).unwrap();
    let resolver = Resolver::new(Some(Arc::new(catalog)), None, None);
    let style = resolver.style("Listed", Some(&numbers)).unwrap();
    assert_eq!(
        style.size,
        Some((properties::HalfPoints(30), Source::Style("Body")))
    );
    assert_eq!(style.before, Some((400, Source::Level(8, 0))));
    assert_eq!(style.after, Some((260, Source::Level(8, 0))));
    let mut paragraph = properties::Paragraph::default();
    paragraph.style = Some("Body".into());
    paragraph.numbering.get_or_insert_default().id = Some(7);
    let text = resolver.resolve(&paragraph, None, None, Some(&numbers));
    assert_eq!(text.before, Some((400, Source::Level(8, 0))));
    paragraph.style = Some("Listed".into());
    paragraph.numbering.get_or_insert_default().id = Some(0);
    let unlisted = resolver.resolve(&paragraph, None, None, Some(&numbers));
    assert_eq!(unlisted.before, style.before);
}

#[test]
fn theme_luminance_and_direct_color_fallbacks() {
    let file = document(
        r#"<w:p><w:r><w:rPr><w:rStyle w:val="Shade"/></w:rPr><w:t>A</w:t></w:r><w:r><w:rPr><w:rStyle w:val="Tint"/></w:rPr><w:t>B</w:t></w:r></w:p>"#,
        r#"<w:style w:type="character" w:styleId="Shade"><w:rPr><w:color w:val="FFFFFF" w:themeColor="accent1" w:themeShade="80"/></w:rPr></w:style>
        <w:style w:type="character" w:styleId="Tint"><w:rPr><w:color w:val="FFFFFF" w:themeColor="accent1" w:themeTint="80"/></w:rPr></w:style>"#,
    );
    assert_value(&file, RUN, "effective.color", "#244061");
    assert_value(&file, "/body/p[1]/r[2]", "effective.color", "#A6BFDD");
}

#[test]
fn ambiguous_style_ids_do_not_emit_unusable_source_paths() {
    for id in ["Square[1]", "My Style [1]/x", "Has/Slash"] {
        let file = document(
            &format!(
                r#"<w:p><w:pPr><w:pStyle w:val="{id}"/></w:pPr><w:r><w:t>Z</w:t></w:r></w:p>"#
            ),
            &format!(
                r#"<w:style w:type="paragraph" w:styleId="{id}"><w:rPr><w:i/></w:rPr></w:style>"#
            ),
        );
        assert_value(&file, RUN, "effective.italic", "true");
        for path in [RUN, "/body/p[1]"] {
            assert!(
                !file
                    .get(path)
                    .unwrap()
                    .view()
                    .format()
                    .unwrap()
                    .any(|k| k.key() == "effective.italic.src")
            );
        }
    }
}

#[test]
fn writes_identify_read_only_formatting_and_preserve_unknown_key_diagnostics() {
    use litchi_ops::{Code, Key, NewNode};
    let file = document("<w:p><w:r><w:t>hello</w:t></w:r></w:p>", "");
    for (path, parent, kind, key) in [
        (RUN, "/body/p[1]", "run", "effective.italic"),
        ("/body/p[1]", "/body", "paragraph", "effective.size"),
        (
            "/styles/Normal",
            "/styles",
            "style",
            "effective.spaceBefore.src",
        ),
    ] {
        let mut new = NewNode::wire(kind).prop(Key::wire(key), "1");
        if kind == "style" {
            new = new.prop(Key::wire("id"), "Custom");
        }
        for err in [
            file.set(path, props(&[(key, "1")])).err().unwrap(),
            file.add(parent, new).err().unwrap(),
        ] {
            assert_eq!(err.code(), Code::UnsupportedProperty);
            assert_eq!(err.property_wire(), Some(key));
            assert!(err.message().contains("not writable"), "{path} {err}");
        }
    }
    let err = file
        .set("/body/p[1]", props(&[("kern", "22")]))
        .err()
        .unwrap();
    assert!(err.message().contains("not writable"));
    let err = file
        .set(RUN, props(&[("effective.noSuchKey", "22")]))
        .err()
        .unwrap();
    assert!(err.message().contains("no such property"));
}

#[test]
fn edge_columns_use_cells_in_each_row() {
    let cell = |span| {
        format!(
            r#"<w:tc><w:tcPr><w:gridSpan w:val="{span}"/></w:tcPr><w:p><w:r><w:t>X</w:t></w:r></w:p></w:tc>"#
        )
    };
    let (a, b, full) = (cell(1), cell(2), cell(3));
    let file = document(
        &format!(
            r#"<w:tbl><w:tblPr><w:tblStyle w:val="Edges"/><w:tblLook w:val="0580"/></w:tblPr>
        <w:tblGrid><w:gridCol/><w:gridCol/><w:gridCol/></w:tblGrid>
        <w:tr>{a}{b}</w:tr>
        <w:tr><w:trPr><w:gridBefore w:val="1"/></w:trPr>{a}{a}</w:tr>
        <w:tr><w:trPr><w:gridAfter w:val="1"/></w:trPr>{a}{a}</w:tr>
        <w:tr>{a}{a}{a}{a}</w:tr><w:tr>{full}</w:tr></w:tbl>"#
        ),
        r#"<w:style w:type="table" w:styleId="Edges">
          <w:tblStylePr w:type="firstCol"><w:rPr><w:color w:val="550000"/></w:rPr></w:tblStylePr>
          <w:tblStylePr w:type="lastCol"><w:rPr><w:color w:val="660000"/></w:rPr></w:tblStylePr></w:style>"#,
    );
    assert_value(
        &file,
        "/body/tbl[1]/tr[5]/tc[1]/p[1]/r[1]",
        "effective.color",
        "#550000",
    );
    for (row, last) in [(1, 2), (2, 2), (3, 2), (4, 4)] {
        for (col, color) in [(1, "#550000"), (last, "#660000")] {
            assert_value(
                &file,
                &format!("/body/tbl[1]/tr[{row}]/tc[{col}]/p[1]/r[1]"),
                "effective.color",
                color,
            );
        }
    }
}

#[test]
fn vertical_bands_count_cells_after_spans_and_grid_offsets() {
    let ordinary = "<w:tc><w:p><w:r><w:t>A</w:t></w:r></w:p></w:tc>";
    let merged = r#"<w:tc><w:tcPr><w:gridSpan w:val="2"/></w:tcPr><w:p><w:r><w:t>B</w:t></w:r></w:p></w:tc>"#;
    let file = document(
        &format!(
            r#"<w:tbl><w:tblPr><w:tblStyle w:val="Bands"/><w:tblLook w:val="0200"/></w:tblPr>
        <w:tr>{merged}{ordinary}{ordinary}</w:tr>
        <w:tr><w:trPr><w:gridBefore w:val="1"/></w:trPr>{ordinary}{ordinary}{ordinary}</w:tr>
        <w:tr><w:trPr><w:gridAfter w:val="1"/></w:trPr>{ordinary}{ordinary}{ordinary}</w:tr></w:tbl>"#
        ),
        r#"<w:style w:type="table" w:styleId="Bands"><w:tblPr><w:tblStyleColBandSize w:val="1"/></w:tblPr>
        <w:tblStylePr w:type="band1Vert"><w:rPr><w:color w:val="110000"/></w:rPr></w:tblStylePr>
        <w:tblStylePr w:type="band2Vert"><w:rPr><w:color w:val="220000"/></w:rPr></w:tblStylePr></w:style>"#,
    );
    for row in 1..=3 {
        for (col, color) in [(1, "#110000"), (2, "#220000"), (3, "#110000")] {
            assert_value(
                &file,
                &format!("/body/tbl[1]/tr[{row}]/tc[{col}]/p[1]"),
                "effective.color",
                color,
            );
        }
    }
}

#[test]
fn repeated_headers_precede_the_first_row_band() {
    let header = "<w:trPr><w:tblHeader/></w:trPr>";
    let row = |properties: &str| {
        format!("<w:tr>{properties}<w:tc><w:p><w:r><w:t>Y</w:t></w:r></w:p></w:tc></w:tr>")
    };
    let file = document(
        &format!(
            r#"<w:tbl><w:tblPr><w:tblStyle w:val="Bands"/><w:tblLook w:val="0420"/></w:tblPr>{}{}</w:tbl>"#,
            row(header).repeat(2),
            row("").repeat(3)
        ),
        r#"<w:style w:type="table" w:styleId="Bands"><w:tblPr><w:tblStyleRowBandSize w:val="1"/></w:tblPr>
        <w:tblStylePr w:type="firstRow"><w:rPr><w:color w:val="770000"/></w:rPr></w:tblStylePr>
        <w:tblStylePr w:type="band1Horz"><w:rPr><w:color w:val="330000"/></w:rPr></w:tblStylePr>
        <w:tblStylePr w:type="band2Horz"><w:rPr><w:color w:val="440000"/></w:rPr></w:tblStylePr></w:style>"#,
    );
    for (i, color) in ["#770000", "#770000", "#330000", "#440000", "#330000"]
        .iter()
        .enumerate()
    {
        assert_value(
            &file,
            &format!("/body/tbl[1]/tr[{}]/tc[1]/p[1]", i + 1),
            "effective.color",
            color,
        );
    }
}
