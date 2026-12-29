use super::{NAMESPACE, sample, with_parts};
use crate::compose::{self, Block, CellVerticalAlign, ShadingPattern};
use litchi_core::RGBColor;

fn table(style: &str, properties: &str, body: &str) -> (compose::Table, Vec<compose::Notice>) {
    let styles = format!(
        r#"<w:styles {NAMESPACE}><w:style w:type="table" w:styleId="Base">
        <w:tblPr><w:tblStyleRowBandSize w:val="1"/><w:tblStyleColBandSize w:val="1"/></w:tblPr>
        <w:tcPr><w:shd w:val="solid" w:color="FF0000" w:fill="0000FF"/></w:tcPr>
        </w:style><w:style w:type="table" w:styleId="Child" w:default="1">
        <w:basedOn w:val="Base"/>{style}</w:style></w:styles>"#
    );
    let doc = format!(
        r#"<w:document {NAMESPACE}><w:body><w:tbl><w:tblPr>{properties}</w:tblPr>{body}</w:tbl><w:p/></w:body></w:document>"#
    );
    let package = with_parts(
        &sample(),
        &[("/word/styles.xml", styles), ("/word/document.xml", doc)],
    );
    let (doc, notices) = compose::read(&package).unwrap();
    let Block::Table(t) = doc.body.into_iter().next().unwrap() else {
        panic!("missing table")
    };
    (t, notices)
}

#[test]
fn automatic_fill_clears_inherited_colour_without_adding_an_empty_cell_record() {
    let clear = r#"<w:tcPr><w:shd w:val="clear" w:fill="auto"/></w:tcPr>"#;
    let row = "<w:tr><w:tc><w:p/></w:tc></w:tr>";
    let (plain, _) = table(clear, "", row);
    assert_eq!(plain.rows[0].cells[0].props.shading, None);
    let background = r#"<w:shd w:val="clear" w:fill="00FF00"/>"#;
    let (painted, _) = table(clear, background, row);
    assert_eq!(
        painted.rows[0].cells[0]
            .props
            .shading
            .or(painted.props.shading),
        None
    );
}

#[test]
fn row_bands_columns_and_corners_override_inherited_cells() {
    let mut style = String::new();
    for (i, name) in [
        "band1Horz",
        "band2Horz",
        "band1Vert",
        "band2Vert",
        "firstCol",
        "lastCol",
        "firstRow",
        "lastRow",
        "nwCell",
        "neCell",
        "swCell",
        "seCell",
    ]
    .iter()
    .enumerate()
    .rev()
    {
        style += &format!(
            r#"<w:tblStylePr w:type="{name}"><w:tcPr><w:shd w:val="clear" w:fill="0000{i:02X}"/></w:tcPr></w:tblStylePr>"#
        );
    }
    let row = format!("<w:tr>{}</w:tr>", "<w:tc><w:p/></w:tc>".repeat(4));
    for (look, expected) in [
        (
            "01E0",
            [[8, 6, 6, 9], [4, 2, 3, 5], [4, 2, 3, 5], [10, 7, 7, 11]],
        ),
        ("0420", [[6; 4], [0; 4], [1; 4], [0; 4]]),
    ] {
        let (t, lost) = table(
            &style,
            &format!(r#"<w:tblLook w:val="{look}"/>"#),
            &row.repeat(4),
        );
        assert!(lost.is_empty(), "{lost:?}");
        for (row, want) in t.rows.iter().zip(expected) {
            for (cell, b) in row.cells.iter().zip(want) {
                assert_eq!(
                    cell.props.shading.unwrap().fill,
                    Some(RGBColor { r: 0, g: 0, b })
                );
            }
        }
    }
}

#[test]
fn exceptions_and_direct_cells_override_individual_style_properties() {
    let style = r#"<w:trPr/><w:tcPr><w:tcMar><w:left w:w="160"/><w:top w:w="80"/></w:tcMar><w:vAlign w:val="bottom"/></w:tcPr>
        <w:tblStylePr w:type="firstRow"><w:tcPr><w:tcBorders><w:bottom w:val="single" w:sz="8"/><w:insideV w:val="single" w:sz="16"/></w:tcBorders></w:tcPr></w:tblStylePr>"#;
    let body = r#"<w:tr><w:tblPrEx><w:tblCellMar><w:top w:w="60"/><w:bottom w:w="90"/></w:tblCellMar></w:tblPrEx>
        <w:tc><w:p/></w:tc><w:tc><w:tcPr><w:tcBorders><w:bottom w:val="nil"/></w:tcBorders>
        <w:shd w:val="clear" w:fill="00FF00"/><w:tcMar><w:left w:w="240"/></w:tcMar><w:vAlign w:val="top"/></w:tcPr><w:p/></w:tc></w:tr>"#;
    for name in ["", r#"<w:tblStyle w:val="Child"/>"#] {
        let (t, lost) = table(style, name, body);
        assert!(lost.is_empty(), "{lost:?}");
        let first = t.rows[0].cells[0].props;
        let last = t.rows[0].cells[1].props;
        assert_eq!(first.shading.unwrap().pattern, ShadingPattern(0));
        assert_eq!(first.shading.unwrap().fill.unwrap().r, 255);
        assert_eq!(last.shading.unwrap().fill.unwrap().g, 255);
        assert_eq!(first.borders.bottom.unwrap().width, 8);
        assert_eq!(last.borders.bottom.unwrap().width, 0);
        assert_eq!(first.borders.right.unwrap().width, 16);
        assert_eq!(last.borders.left, first.borders.right);
        assert_eq!(first.margins.left, Some(160));
        assert_eq!(last.margins.left, Some(240));
        assert_eq!(last.margins.top, Some(80));
        assert_eq!(last.margins.bottom, Some(90));
        assert_eq!(first.vertical_align, Some(CellVerticalAlign::Bottom));
        assert_eq!(last.vertical_align, Some(CellVerticalAlign::Top));
    }
}

#[test]
fn direct_run_and_cell_properties_override_the_active_region_only() {
    let style = r#"<w:tblStylePr w:type="firstRow"><w:rPr><w:b/><w:i/><w:color w:val="123456"/><w:sz w:val="36"/></w:rPr>
        <w:tcPr><w:shd w:val="pct25" w:color="FF00FF" w:fill="123456"/></w:tcPr></w:tblStylePr>"#;
    let body = r#"<w:tr><w:tc><w:tcPr><w:shd w:val="clear" w:fill="FF0000"/></w:tcPr><w:p>
        <w:r><w:rPr><w:b w:val="0"/><w:color w:val="auto"/><w:sz w:val="22"/></w:rPr><w:t>Own</w:t></w:r>
        <w:r><w:t>Styled</w:t></w:r></w:p></w:tc><w:tc><w:p/></w:tc></w:tr>"#;
    let (t, lost) = table(style, r#"<w:tblLook w:firstRow="1"/>"#, body);
    assert!(lost.is_empty(), "{lost:?}");
    let cells = &t.rows[0].cells;
    assert_eq!(cells[0].props.shading.unwrap().pattern, ShadingPattern(0));
    let pattern = cells[1].props.shading.unwrap();
    assert_ne!(pattern.pattern, ShadingPattern(0));
    assert_eq!(pattern.color.unwrap().b, 255);
    assert_eq!(pattern.fill.unwrap().b, 0x56);
    let Block::Paragraph(p) = &cells[0].blocks[0] else {
        panic!("missing paragraph")
    };
    let a = p.inlines[0].run_properties().unwrap();
    let b = p.inlines[1].run_properties().unwrap();
    assert_eq!(
        (a.bold, a.italic, a.size, a.color),
        (Some(false), Some(true), Some(22), Some(None))
    );
    assert_eq!(
        (b.bold, b.italic, b.size),
        (Some(true), Some(true), Some(36))
    );
    assert_eq!(b.color.flatten().unwrap().g, 0x34);
}

#[test]
fn repeating_headers_and_spans_use_the_physical_row_and_cell_positions() {
    let style = r#"<w:tblStylePr w:type="band1Horz"><w:tcPr><w:shd w:val="clear" w:fill="000011"/></w:tcPr></w:tblStylePr>
        <w:tblStylePr w:type="band2Horz"><w:tcPr><w:shd w:val="clear" w:fill="000022"/></w:tcPr></w:tblStylePr>
        <w:tblStylePr w:type="lastCol"><w:tcPr><w:shd w:val="clear" w:fill="000033"/></w:tcPr></w:tblStylePr>"#;
    let row = r#"<w:tr><w:trPr><w:tblHeader/></w:trPr><w:tc><w:p/></w:tc>
        <w:tc><w:tcPr><w:gridSpan w:val="2"/></w:tcPr><w:p/></w:tc></w:tr>"#;
    let body = row.repeat(3) + &row.replace("<w:tblHeader/>", "");
    let (t, lost) = table(style, r#"<w:tblLook w:val="0500"/>"#, &body);
    assert!(lost.is_empty(), "{lost:?}");
    for (row, blue) in t.rows.iter().zip([0x22, 0x22, 0x22, 0x11]) {
        let shade = |c: usize| row.cells[c].props.shading.unwrap().fill.unwrap().b;
        assert_eq!([shade(0), shade(1)], [blue, 0x33]);
    }
}

#[test]
fn only_the_active_unrepresented_format_has_a_finding() {
    let row = "<w:tr><w:tc><w:p/></w:tc></w:tr>";
    let style = r#"<w:trPr><w:jc w:val="left"/></w:trPr><w:tblStylePr w:type="firstRow"><w:tcPr/></w:tblStylePr>
        <w:tblStylePr w:type="lastRow"><w:tcPr><w:tcBorders><w:top w:val="unsupported"/></w:tcBorders></w:tcPr></w:tblStylePr>"#;
    let (_, off) = table(style, r#"<w:tblLook w:val="0620"/>"#, row);
    assert!(off.is_empty(), "{off:?}");
    let (_, on) = table(style, r#"<w:tblLook w:val="0640"/>"#, row);
    assert_eq!(on.len(), 1);
    assert_eq!(
        on[0].cause,
        compose::Cause::Property {
            name: "table style row and column formatting",
            count: 1
        }
    );
}

#[test]
fn word_rebuilds_the_region_stamps_and_keeps_cell_fill_above_row_defaults() {
    let style = r#"<w:tcPr><w:tcBorders><w:top w:val="single"/></w:tcBorders></w:tcPr>
        <w:tblStylePr w:type="firstRow"><w:tcPr><w:shd w:val="clear" w:fill="000011"/></w:tcPr></w:tblStylePr>
        <w:tblStylePr w:type="seCell"><w:tcPr><w:shd w:val="clear" w:fill="000022"/></w:tcPr></w:tblStylePr>"#;
    let look =
        r#"<w:tblLook w:val="0600" w:firstRow="1" w:firstColumn="1" w:noHBand="1" w:noVBand="1"/>"#;
    let row = r#"<w:tr><w:tblPrEx><w:shd w:val="clear" w:fill="000033"/></w:tblPrEx>
        <w:trPr><w:cnfStyle w:val="100000000000"/></w:trPr><w:tc><w:p/></w:tc>
        <w:tc><w:tcPr><w:cnfStyle w:val="001000000000"/></w:tcPr><w:p/></w:tc></w:tr>"#;
    let (t, lost) = table(style, look, &row.repeat(2));
    assert!(lost.is_empty(), "{lost:?}");
    assert!(t.rows[0].cells[0].props.borders.top.is_none());
    let blue: Vec<_> = t
        .rows
        .iter()
        .flat_map(|r| &r.cells)
        .map(|c| c.props.shading.unwrap().fill.unwrap().b)
        .collect();
    assert_eq!(blue, [0x11, 0x11, 0, 0x22]);
}

#[test]
fn row_exceptions_report_only_different_layout() {
    for (jc, spacing, count) in [
        ("center", 40, 0),
        ("right", 40, 1),
        ("center", 60, 1),
        ("left", 0, 2),
    ] {
        let body = format!(
            r#"<w:tr><w:tblPrEx><w:jc w:val="{jc}"/><w:tblCellSpacing w:w="{spacing}" w:type="dxa"/></w:tblPrEx><w:tc><w:p/></w:tc></w:tr>"#
        );
        let (_, lost) = table(
            "",
            r#"<w:jc w:val="center"/><w:tblCellSpacing w:w="40"/>"#,
            &body,
        );
        assert_eq!(lost.len(), count, "{jc} {spacing} {lost:?}");
    }
}

#[test]
fn whole_table_is_not_a_cell_region() {
    let style = r#"<w:tblStylePr w:type="wholeTable"><w:tblPr><w:tblBorders><w:top w:val="single"/></w:tblBorders></w:tblPr>
        <w:tcPr><w:shd w:val="clear" w:fill="CCFFCC"/></w:tcPr></w:tblStylePr>"#;
    let (t, lost) = table(style, "", "<w:tr><w:tc><w:p/></w:tc></w:tr>");
    assert!(lost.is_empty(), "{lost:?}");
    let props = t.rows[0].cells[0].props;
    assert!(props.borders.is_empty());
    assert_eq!(props.shading.unwrap().fill.unwrap().r, 255);
}

#[test]
fn table_runs_follow_style_toggles_and_normal_size() {
    let styles = format!(
        r#"<w:styles {NAMESPACE}>
        <w:style w:type="table" w:styleId="T"><w:rPr><w:b/></w:rPr><w:tblStylePr w:type="firstRow"><w:rPr><w:i/><w:sz w:val="44"/></w:rPr></w:tblStylePr></w:style>
        <w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:rPr><w:sz w:val="24"/></w:rPr></w:style>
        <w:style w:type="paragraph" w:styleId="P"><w:basedOn w:val="Normal"/><w:rPr><w:b/><w:i w:val="0"/></w:rPr></w:style>
        <w:style w:type="character" w:styleId="C"><w:rPr><w:i/></w:rPr></w:style></w:styles>"#
    );
    let doc = format!(
        r#"<w:document {NAMESPACE}><w:body><w:tbl><w:tblPr><w:tblStyle w:val="T"/></w:tblPr>
        <w:tr><w:tc><w:p><w:pPr><w:pStyle w:val="P"/></w:pPr>
        <w:r><w:t>A</w:t></w:r><w:r><w:rPr><w:rStyle w:val="C"/></w:rPr><w:t>B</w:t></w:r>
        <w:r><w:rPr><w:b/><w:sz w:val="18"/></w:rPr><w:t>C</w:t></w:r></w:p></w:tc></w:tr></w:tbl></w:body></w:document>"#
    );
    for (mode, size) in [(14, 44), (15, 24)] {
        let settings = format!(
            r#"<w:settings {NAMESPACE}><w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="{mode}"/></w:compat></w:settings>"#
        );
        let package = with_parts(
            &sample(),
            &[
                ("/word/styles.xml", styles.clone()),
                ("/word/document.xml", doc.clone()),
                ("/word/settings.xml", settings),
            ],
        );
        let (doc, lost) = compose::read(&package).unwrap();
        assert!(lost.is_empty(), "{lost:?}");
        let Block::Table(t) = &doc.body[0] else {
            panic!("table")
        };
        let Block::Paragraph(p) = &t.rows[0].cells[0].blocks[0] else {
            panic!("paragraph")
        };
        for (r, want) in
            p.inlines
                .iter()
                .zip([(false, true, size), (false, false, size), (true, true, 18)])
        {
            let r = r.run_properties().unwrap();
            assert_eq!(
                (r.bold, r.italic, r.size),
                (Some(want.0), Some(want.1), Some(want.2))
            );
        }
    }
}

#[test]
fn unresolved_style_values_are_reported_only_where_active() {
    for bad in [
        r#"<w:tcPr><w:shd w:val="clear" w:themeFill="accent2" w:fill="auto"/></w:tcPr>"#,
        r#"<w:tcPr><w:tcBorders><w:top w:val="single" w:themeColor="accent1"/></w:tcBorders></w:tcPr>"#,
        r#"<w:rPr><w:color w:themeColor="missing"/></w:rPr>"#,
        r#"<w:rPr><w:sz w:val="bad"/></w:rPr>"#,
        r#"<w:rPr><w:i w:val="bad"/></w:rPr>"#,
        r#"<w:tcPr><w:shd w:val="clear" w:fill="bad"/></w:tcPr>"#,
    ] {
        let style = format!(r#"<w:tblStylePr w:type="firstRow">{bad}</w:tblStylePr>"#);
        let row = "<w:tr><w:tc><w:p><w:r><w:t>X</w:t></w:r></w:p></w:tc></w:tr>";
        assert!(!table(&style, "", row).1.is_empty(), "{bad}");
        assert!(
            table(&style, r#"<w:tblLook w:val="0600"/>"#, row)
                .1
                .is_empty(),
            "{bad}"
        );
    }
}

#[test]
fn table_theme_colours_use_the_palette_instead_of_stale_literals() {
    let styles = format!(
        r#"<w:styles {NAMESPACE}><w:style w:type="table" w:styleId="T">
        <w:tblPr><w:tblBorders><w:top w:val="single" w:themeColor="accent2" w:color="auto"/></w:tblBorders></w:tblPr>
        <w:tblStylePr w:type="firstRow"><w:rPr><w:color w:themeColor="accent2"/></w:rPr>
        <w:tcPr><w:tcBorders><w:bottom w:val="single" w:themeColor="accent1" w:themeShade="BF" w:color="auto"/></w:tcBorders>
        <w:shd w:val="pct25" w:themeColor="accent1" w:themeTint="00" w:themeFill="accent2" w:fill="00FF00"/></w:tcPr></w:tblStylePr>
        </w:style></w:styles>"#
    );
    let doc = format!(
        r#"<w:document {NAMESPACE}><w:body><w:tbl><w:tblPr><w:tblStyle w:val="T"/></w:tblPr>
        <w:tr><w:tc><w:p><w:r><w:t>X</w:t></w:r></w:p></w:tc></w:tr></w:tbl></w:body></w:document>"#
    );
    let bytes = crate::Package::new().unwrap().to_bytes().unwrap();
    let mut pkg = litchi_opc::OpcPackage::from_bytes(&bytes, Default::default()).unwrap();
    let uri = |name| litchi_opc::PackURI::new(name).unwrap();
    pkg.replace_part_payloads(vec![
        (uri("/word/styles.xml"), styles.as_bytes().to_vec()),
        (uri("/word/document.xml"), doc.into_bytes()),
        (
            uri("/word/theme/theme1.xml"),
            include_bytes!("../../resources/theme/theme1.xml").to_vec(),
        ),
    ])
    .unwrap();
    let mut data = Vec::new();
    pkg.write_to(&mut data).unwrap();
    let (doc, lost) = compose::read(&crate::Package::from_bytes(&data).unwrap()).unwrap();
    assert!(lost.is_empty(), "{lost:?}");
    let Block::Table(t) = &doc.body[0] else {
        panic!("table")
    };
    let c = &t.rows[0].cells[0];
    let accent = RGBColor {
        r: 0xc0,
        g: 0x50,
        b: 0x4d,
    };
    assert_eq!(c.props.shading.unwrap().fill, Some(accent));
    assert_eq!(
        c.props.shading.unwrap().color,
        Some(RGBColor {
            r: 255,
            g: 255,
            b: 255
        })
    );
    assert_eq!(
        c.props.borders.bottom.unwrap().color,
        Some(RGBColor {
            r: 0x36,
            g: 0x5f,
            b: 0x91
        })
    );
    assert_eq!(
        doc.styles[0]
            .table
            .as_ref()
            .unwrap()
            .borders
            .top
            .unwrap()
            .color,
        Some(accent)
    );
    let Block::Paragraph(p) = &c.blocks[0] else {
        panic!("paragraph")
    };
    assert_eq!(
        p.inlines[0].run_properties().unwrap().color,
        Some(Some(accent))
    );
    for attr in ["themeTint", "themeFillShade", "themeShade"] {
        let invalid = match attr {
            "themeTint" => styles.replace(r#"w:themeTint="00""#, r#"w:themeTint="F""#),
            "themeShade" => styles.replace(r#"w:themeShade="BF""#, r#"w:themeShade="B""#),
            _ => styles.replace(
                r#"w:themeFill="accent2""#,
                r#"w:themeFill="accent2" w:themeFillShade="A""#,
            ),
        };
        pkg.replace_part_payloads(vec![(uri("/word/styles.xml"), invalid.into_bytes())])
            .unwrap();
        let mut altered = Vec::new();
        pkg.write_to(&mut altered).unwrap();
        let (_, lost) = compose::read(&crate::Package::from_bytes(&altered).unwrap()).unwrap();
        assert!(!lost.is_empty(), "{attr}");
    }
}

#[test]
fn only_circular_table_ancestry_is_reported() {
    let look = r#"<w:tblStylePr w:type="firstRow"><w:tcPr><w:shd w:val="clear" w:fill="00FF00"/></w:tcPr></w:tblStylePr>"#;
    let row = "<w:tr><w:tc><w:p/></w:tc></w:tr>";
    let (_, notices) = table(look, r#"<w:tblStyle w:val="Unknown"/>"#, row);
    assert!(notices.is_empty(), "{notices:?}");
    for (parent, reported) in [("Missing", false), ("A", true), ("B", true)] {
        let styles = format!(
            r#"<w:styles {NAMESPACE}><w:style w:type="table" w:styleId="A"><w:basedOn w:val="{parent}"/>{look}</w:style>
            <w:style w:type="table" w:styleId="B"><w:basedOn w:val="A"/></w:style></w:styles>"#
        );
        let doc = format!(
            r#"<w:document {NAMESPACE}><w:body><w:tbl><w:tblPr><w:tblStyle w:val="A"/></w:tblPr>{row}</w:tbl><w:p/></w:body></w:document>"#
        );
        let package = with_parts(
            &sample(),
            &[("/word/styles.xml", styles), ("/word/document.xml", doc)],
        );
        let (_, notices) = compose::read(&package).unwrap();
        assert_eq!(!notices.is_empty(), reported, "{parent}: {notices:?}");
    }
}

#[test]
fn matching_left_row_and_table_override_a_centered_style() {
    let (t, lost) = table(
        r#"<w:tblPr><w:jc w:val="center"/></w:tblPr>"#,
        r#"<w:jc w:val="left"/>"#,
        r#"<w:tr><w:tblPrEx><w:jc w:val="left"/></w:tblPrEx><w:tc><w:p/></w:tc></w:tr>"#,
    );
    assert!(lost.is_empty(), "{lost:?}");
    assert_eq!(t.props.alignment, Some(compose::TableAlignment::Left));
}

#[test]
fn conditional_whole_table_does_not_override_the_style_root() {
    let style = r#"<w:tblStylePr w:type="wholeTable"><w:rPr><w:b/><w:i/><w:sz w:val="40"/></w:rPr>
        <w:tcPr><w:tcMar><w:left w:w="520"/></w:tcMar><w:vAlign w:val="bottom"/></w:tcPr></w:tblStylePr>"#;
    let (t, lost) = table(
        style,
        "",
        "<w:tr><w:tc><w:p><w:r><w:t>X</w:t></w:r></w:p></w:tc></w:tr>",
    );
    assert!(lost.is_empty(), "{lost:?}");
    let cell = &t.rows[0].cells[0];
    assert_eq!(cell.props.vertical_align, None);
    assert!(cell.props.margins.is_empty());
    let Block::Paragraph(p) = &cell.blocks[0] else {
        panic!("paragraph")
    };
    let r = p.inlines[0].run_properties().unwrap();
    assert_eq!((r.bold, r.italic, r.size), (None, None, None));
}

#[test]
fn table_and_row_backgrounds_do_not_paint_unshaded_cells() {
    let style = r#"<w:style w:type="table" w:default="1" w:styleId="T"><w:tblPr><w:shd w:val="clear" w:fill="DD1100"/></w:tblPr></w:style>"#;
    let styles = format!(r#"<w:styles {NAMESPACE}>{style}</w:styles>"#);
    for (table_props, exception) in [
        (r#"<w:shd w:val="clear" w:fill="FF0000"/>"#, ""),
        (
            "",
            r#"<w:tblPrEx><w:shd w:val="clear" w:fill="00FF00"/></w:tblPrEx>"#,
        ),
    ] {
        let doc = format!(
            r#"<w:document {NAMESPACE}><w:body><w:tbl><w:tblPr>{table_props}</w:tblPr>
            <w:tr>{exception}<w:tc><w:p/></w:tc><w:tc><w:tcPr><w:shd w:val="clear" w:fill="0000FF"/></w:tcPr><w:p/></w:tc></w:tr>
            </w:tbl></w:body></w:document>"#
        );
        let package = with_parts(
            &sample(),
            &[
                ("/word/styles.xml", styles.clone()),
                ("/word/document.xml", doc),
            ],
        );
        let (doc, lost) = compose::read(&package).unwrap();
        assert!(lost.is_empty(), "{lost:?}");
        let Block::Table(t) = &doc.body[0] else {
            panic!("table")
        };
        let cells = &t.rows[0].cells;
        assert_eq!(doc.styles[0].table.as_ref().unwrap().shading, None);
        assert_eq!(cells[0].props.shading.or(t.props.shading), None);
        assert_eq!(cells[1].props.shading.unwrap().fill.unwrap().b, 255);
    }
}

#[test]
fn a_repeated_header_with_a_different_inner_edge_reports_the_loss() {
    let style = r#"<w:tblStylePr w:type="firstRow"><w:tcPr><w:tcBorders><w:bottom w:val="double" w:sz="12" w:color="FF0000"/></w:tcBorders></w:tcPr></w:tblStylePr>"#;
    let header = "<w:tr><w:trPr><w:tblHeader/></w:trPr><w:tc><w:p/></w:tc></w:tr>";
    let (_, single) = table(style, "", header);
    assert!(single.is_empty());
    let (_, repeated) = table(style, "", &header.repeat(2));
    assert_eq!(repeated.len(), 1);
    let edge = r#"<w:tcPr><w:tcBorders><w:bottom w:val="nil"/></w:tcBorders></w:tcPr>"#;
    let (_, direct) = table(
        style,
        "",
        &header.repeat(2).replace("<w:p/>", &format!("{edge}<w:p/>")),
    );
    assert!(direct.is_empty(), "{direct:?}");
}
