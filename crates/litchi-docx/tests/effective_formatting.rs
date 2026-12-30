//! Word text formatting over document defaults and table styles.
use litchi_docx::properties::{HexColor, Paragraph, Run, Table};
use litchi_docx::styles::catalog::{
    Catalog,
    effective::{Cell, Resolver, Source},
};
use std::sync::Arc;

const W: &str = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

fn resolver(defaults: &str, styles: &str, settings: &str) -> Resolver {
    let xml = format!(
        r#"<w:styles xmlns:w="{W}"><w:docDefaults><w:rPrDefault><w:rPr>{defaults}</w:rPr></w:rPrDefault></w:docDefaults>{styles}</w:styles>"#
    );
    let settings = format!(r#"<w:settings xmlns:w="{W}">{settings}</w:settings>"#);
    let styles = Catalog::from_xml(Arc::new(xml.into_bytes())).unwrap();
    Resolver::new(Some(Arc::new(styles)), None, Some(settings.as_bytes()))
}

fn table(look: &str) -> Table {
    litchi_docx::Table::new(format!(r#"<w:tbl xmlns:w="{W}"><w:tblPr><w:tblStyle w:val="T"/><w:tblLook w:val="{look}"/></w:tblPr></w:tbl>"#).into_bytes()).properties().unwrap()
}

#[test]
fn column_bands_win_at_intersections() {
    let r = resolver(
        "",
        r#"<w:style w:type="table" w:styleId="T">
        <w:tblPr><w:tblStyleRowBandSize w:val="1"/><w:tblStyleColBandSize w:val="1"/></w:tblPr>
        <w:tblStylePr w:type="band1Vert"><w:rPr><w:color w:val="110000"/></w:rPr></w:tblStylePr>
        <w:tblStylePr w:type="band2Vert"><w:rPr><w:color w:val="220000"/></w:rPr></w:tblStylePr>
        <w:tblStylePr w:type="band1Horz"><w:rPr><w:color w:val="330000"/></w:rPr></w:tblStylePr>
        <w:tblStylePr w:type="band2Horz"><w:rPr><w:color w:val="440000"/></w:rPr></w:tblStylePr>
    </w:style>"#,
        "",
    );
    for (look, offset) in [("0000", 0), ("01E0", 1)] {
        let t = table(look);
        for row in 0..2 {
            for (col, red) in [0x11, 0x22].into_iter().enumerate() {
                let cell = Cell {
                    table: &t,
                    headers: (false, 0),
                    row: (row + offset, 4),
                    column: (col + offset, 4),
                };
                assert_eq!(
                    r.resolve(&Paragraph::default(), None, Some(cell), None)
                        .color,
                    Some((HexColor::Rgb([red, 0, 0]), Source::Style("T")))
                );
            }
        }
    }
}

#[test]
fn truncated_ancestry_cannot_fabricate_a_default() {
    let mut styles = String::from(
        r#"<w:style w:type="paragraph" w:styleId="S0"><w:rPr><w:sz w:val="50"/></w:rPr></w:style>"#,
    );
    for i in 1..100 {
        styles.push_str(&format!(
            r#"<w:style w:type="paragraph" w:styleId="S{i}"><w:basedOn w:val="S{}"/></w:style>"#,
            i - 1
        ));
    }
    let r = resolver(r#"<w:sz w:val="20"/>"#, &styles, "");
    assert_eq!(r.style("S63", None).unwrap().size.unwrap().0.0, 50);
    for name in ["S64", "S99"] {
        assert!(r.style(name, None).is_none());
        let mut p = Paragraph::default();
        p.style = Some(name.into());
        assert_eq!(r.resolve(&p, None, None, None).size, None);
    }
}

#[test]
fn style_toggles_are_relative_to_document_defaults() {
    let on = "<w:i/><w:b/><w:strike/><w:caps/>";
    let off = r#"<w:i w:val="0"/><w:b w:val="0"/><w:strike w:val="0"/><w:caps w:val="0"/>"#;
    let r = resolver(
        on,
        &format!(
            r#"
        <w:style w:type="paragraph" w:styleId="P"><w:rPr>{on}</w:rPr></w:style>
        <w:style w:type="paragraph" w:styleId="N"><w:rPr>{off}</w:rPr></w:style>
        <w:style w:type="character" w:styleId="C"><w:rPr>{on}</w:rPr></w:style>
        <w:style w:type="character" w:styleId="D"><w:rPr>{off}</w:rPr></w:style>
        <w:style w:type="table" w:styleId="T"><w:rPr>{on}</w:rPr>
        <w:tblStylePr w:type="firstRow"><w:rPr>{off}</w:rPr></w:tblStylePr></w:style>"#
        ),
        "",
    );
    let t = table("0420");
    for (row, p, c, want) in [
        (None, "P", "", true),
        (None, "N", "", false),
        (None, "", "C", true),
        (Some(1), "", "", true),
        (Some(0), "", "", false),
        (Some(0), "N", "C", true),
        (None, "", "D", false),
    ] {
        let mut para = Paragraph::default();
        para.style = Some(p.into());
        let mut run = Run::default();
        run.style = Some(c.into());
        let cell = row.map(|n| Cell {
            table: &t,
            headers: (false, 0),
            row: (n, 2),
            column: (0, 1),
        });
        let x = r.resolve(&para, Some(&run), cell, None);
        for flag in [x.italic, x.bold, x.strike, x.caps] {
            assert_eq!(flag.map(|v| v.0), Some(want), "{row:?} {p} {c}");
        }
    }
}

#[test]
fn default_paragraph_sizes_yield_only_to_stated_table_sizes() {
    use litchi_docx::properties::HalfPoints;
    let compat = r#"<w:compat><w:compatSetting w:name="overrideTableStyleFontSizeAndJustification" w:uri="http://schemas.microsoft.com/office/word" w:val="1"/></w:compat>"#;
    let modern = r#"<w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat>"#;
    let legacy = modern.replace("15", "14");
    let t = table("0420");
    for (size, settings, yields) in [
        (20, "", false),
        (22, "", false),
        (24, "", true),
        (24, compat, false),
        (20, modern, false),
        (22, modern, false),
        (24, modern, false),
        (24, &legacy, true),
    ] {
        let r = resolver(
            r#"<w:sz w:val="20"/>"#,
            &format!(
                r#"
          <w:style w:type="paragraph" w:default="1" w:styleId="Body"><w:rPr><w:sz w:val="{size}"/></w:rPr></w:style>
          <w:style w:type="paragraph" w:styleId="Child"><w:basedOn w:val="Body"/></w:style>
          <w:style w:type="paragraph" w:styleId="Own"><w:basedOn w:val="Body"/><w:rPr><w:sz w:val="24"/></w:rPr></w:style>
          <w:style w:type="table" w:styleId="T"><w:rPr><w:sz w:val="40"/></w:rPr>
          <w:tblStylePr w:type="firstRow"><w:rPr><w:sz w:val="44"/></w:rPr></w:tblStylePr></w:style>"#
            ),
            settings,
        );
        for (row, expected) in [(0, 44), (1, 40)] {
            let cell = Cell {
                table: &t,
                headers: (false, 0),
                row: (row, 2),
                column: (0, 1),
            };
            let mut p = Paragraph::default();
            for id in [None, Some("Child"), Some("Own")] {
                p.style = id.map(str::to_owned);
                let (value, src) = if id == Some("Own") {
                    (24, "Own")
                } else if yields {
                    (expected, "T")
                } else {
                    (size, "Body")
                };
                assert_eq!(
                    r.resolve(&p, None, Some(cell), None).size,
                    Some((HalfPoints(value), Source::Style(src)))
                );
            }
        }
        assert_eq!(
            r.resolve(&Paragraph::default(), None, None, None).size,
            Some((HalfPoints(size), Source::Style("Body")))
        );
    }
}

#[test]
fn word_table_sizes_with_missing_compatibility_settings() {
    use litchi_docx::properties::HalfPoints;
    let legacy = r#"<w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="14"/></w:compat>"#;
    // Change one input at a time, as in the Word range measurements.
    let size = |points| {
        if points == 0 {
            String::new()
        } else {
            format!(r#"<w:sz w:val="{}"/>"#, points * 2)
        }
    };
    for (settings, normal, defaults, table_default, use_table) in [
        (None, 11, 0, 18, false),
        (Some(""), 11, 0, 18, false),
        (Some("<w:compat/>"), 11, 0, 18, false),
        (Some(legacy), 11, 0, 18, false),
        (Some(""), 12, 0, 18, true),
        (Some(""), 11, 10, 18, false),
        (Some(""), 0, 0, 18, true),
        (Some(""), 11, 0, 0, false),
    ] {
        let xml = format!(
            r#"<w:styles xmlns:w="{W}">
            <w:docDefaults><w:rPrDefault><w:rPr>{}</w:rPr></w:rPrDefault></w:docDefaults>
            <w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:rPr>{}</w:rPr></w:style>
            <w:style w:type="paragraph" w:styleId="Child"><w:basedOn w:val="Normal"/></w:style>
            <w:style w:type="character" w:styleId="C"><w:rPr><w:b/></w:rPr></w:style>
            <w:style w:type="table" w:default="1" w:styleId="TableNormal"><w:name w:val="Normal Table"/><w:rPr>{}</w:rPr></w:style>
            <w:style w:type="table" w:styleId="T"><w:rPr><w:sz w:val="40"/></w:rPr>
            <w:tblStylePr w:type="firstRow"><w:rPr><w:sz w:val="44"/></w:rPr></w:tblStylePr></w:style>
            </w:styles>"#,
            size(defaults),
            size(normal),
            size(table_default)
        );
        let styles = Catalog::from_xml(Arc::new(xml.into_bytes())).unwrap();
        let settings = settings.map(|s| format!(r#"<w:settings xmlns:w="{W}">{s}</w:settings>"#));
        let r = Resolver::new(
            Some(Arc::new(styles)),
            None,
            settings.as_deref().map(str::as_bytes),
        );
        let mut t = table("0620");
        let mut p = Paragraph::default();
        let mut c = Run::default();
        c.style = Some("C".into());
        let paragraph = (normal != 0).then_some((HalfPoints(normal * 2), Source::Style("Normal")));
        for (row, value) in [(0, 44), (1, 40)] {
            let cell = Cell {
                table: &t,
                headers: (false, 0),
                row: (row, 2),
                column: (0, 1),
            };
            let expected = if use_table {
                Some((HalfPoints(value), Source::Style("T")))
            } else {
                paragraph
            };
            for (style, run) in [(None, None), (Some("Child"), None), (None, Some(&c))] {
                p.style = style.map(str::to_owned);
                assert_eq!(r.resolve(&p, run, Some(cell), None).size, expected);
            }
        }
        // Word drops the font size on Normal Table. With neither a paragraph
        // nor a document size, its implicit 10 pt has no explicit source.
        t.style = Some("TableNormal".into());
        let cell = Cell {
            table: &t,
            headers: (false, 0),
            row: (0, 2),
            column: (0, 1),
        };
        assert_eq!(r.resolve(&p, None, Some(cell), None).size, paragraph);
    }
}

fn color(
    xml: &[u8],
    mapping: &str,
    slot: litchi_docx::color::Theme,
    shade: Option<u8>,
    tint: Option<u8>,
) -> HexColor {
    let settings =
        format!(r#"<w:settings xmlns:w="{W}"><w:clrSchemeMapping {mapping}/></w:settings>"#);
    let r = Resolver::new(None, Some(xml), Some(settings.as_bytes()));
    let mut run = Run::default();
    run.color = Some(litchi_docx::properties::Color {
        value: HexColor::Auto,
        theme: Some(slot),
        theme_shade: shade,
        theme_tint: tint,
    });
    r.resolve(&Paragraph::default(), Some(&run), None, None)
        .color
        .unwrap()
        .0
}
const THEME: &str = include_str!("../src/resources/theme/theme1.xml");

#[test]
fn logical_colors_follow_the_settings_map() {
    use litchi_docx::color::Theme as Key;
    // RGB values saved by Word. A mapping target is a physical slot even
    // when its own name is also remapped.
    let mapping = r#"w:t1="light1" w:bg1="dark1" w:t2="light2" w:bg2="dark2"
        w:accent1="accent2" w:accent2="accent1" w:accent3="accent4" w:accent4="accent5"
        w:accent5="accent6" w:accent6="followedHyperlink" w:hyperlink="accent3"
        w:followedHyperlink="hyperlink""#;
    for (slot, want) in [
        (Key::Text1, [255; 3]),
        (Key::Background1, [0; 3]),
        (Key::Text2, [0xee, 0xec, 0xe1]),
        (Key::Background2, [0x1f, 0x49, 0x7d]),
        (Key::Accent1, [0xc0, 0x50, 0x4d]),
        (Key::Accent2, [0x4f, 0x81, 0xbd]),
        (Key::Accent3, [0x80, 0x64, 0xa2]),
        (Key::Accent4, [0x4b, 0xac, 0xc6]),
        (Key::Accent5, [0xf7, 0x96, 0x46]),
        (Key::Accent6, [0x80, 0, 0x80]),
        (Key::Hyperlink, [0x9b, 0xbb, 0x59]),
        (Key::FollowedHyperlink, [0, 0, 255]),
        (Key::Dark1, [0; 3]),
        (Key::Light1, [255; 3]),
        (Key::Dark2, [0x1f, 0x49, 0x7d]),
        (Key::Light2, [0xee, 0xec, 0xe1]),
    ] {
        assert_eq!(
            color(THEME.as_bytes(), mapping, slot, None, None),
            HexColor::Rgb(want)
        );
    }
}

#[test]
fn fonts_and_colors_come_from_the_same_theme_elements() {
    let xml = THEME.replace(
        "</a:theme>",
        "<!-- Ignore the text fontScheme here. --></a:theme>",
    );
    let resolver = Resolver::new(None, Some(xml.as_bytes()), None);
    let mut run = Run::default();
    run.fonts.get_or_insert_default().ascii_theme =
        Some(litchi_docx::properties::ThemeFont::MajorAscii);
    run.color = Some(litchi_docx::properties::Color {
        value: HexColor::Auto,
        theme: Some(litchi_docx::color::Theme::Accent1),
        theme_shade: None,
        theme_tint: None,
    });
    let text = resolver.resolve(&Paragraph::default(), Some(&run), None, None);
    assert_eq!(text.fonts[0], Some(("Calibri", Source::Direct)));
    assert_eq!(
        text.color,
        Some((HexColor::Rgb([0x4f, 0x81, 0xbd]), Source::Direct))
    );
}

#[test]
fn transformed_colors_match_words_saved_rgb() {
    use litchi_docx::color::Theme::Accent1;
    for (rgb, shade, tint, expected) in [
        ("4F81BD", Some(0xbf), None, [0x36, 0x5f, 0x91]),
        ("4F81BD", Some(0x7f), None, [0x24, 0x3f, 0x60]),
        ("5B9BD5", Some(0xbf), None, [0x2e, 0x74, 0xb5]),
        ("ED7D31", Some(0xbf), None, [0xc4, 0x59, 0x11]),
        ("5B9BD5", None, Some(0x99), [0x9c, 0xc2, 0xe5]),
    ] {
        let theme = THEME.replace("4F81BD", rgb);
        assert_eq!(
            color(theme.as_bytes(), "", Accent1, shade, tint),
            HexColor::Rgb(expected)
        );
    }
}

#[test]
fn normal_table_discards_run_formatting_by_name_only() {
    use litchi_docx::properties::HalfPoints;
    let t = table("0600");
    let cell = Cell {
        table: &t,
        row: (0, 1),
        column: (0, 1),
        headers: (false, 0),
    };
    for (name, default, kept) in [
        ("Normal Table", 1, false),
        ("normal table", 0, false),
        ("Another Table", 1, true),
    ] {
        let r = resolver(
            "",
            &format!(
                r#"
            <w:style w:type="table" w:styleId="TN" w:default="{default}">
              <w:name w:val="{name}"/><w:rPr><w:b/><w:sz w:val="56"/></w:rPr>
            </w:style>
            <w:style w:type="table" w:styleId="T"><w:basedOn w:val="TN"/>
              <w:rPr><w:i/></w:rPr></w:style>"#
            ),
            "",
        );
        let result = r.resolve(&Paragraph::default(), None, Some(cell), None);
        assert_eq!(result.bold, kept.then_some((true, Source::Style("TN"))));
        assert_eq!(
            result.size,
            kept.then_some((HalfPoints(56), Source::Style("TN")))
        );
        assert_eq!(result.italic, Some((true, Source::Style("T"))));
    }
}

#[test]
fn named_table_look_switches_override_the_legacy_mask() {
    let r = resolver(
        "",
        r#"<w:style w:type="table" w:styleId="T"><w:tblStylePr w:type="firstRow"><w:rPr><w:b/></w:rPr></w:tblStylePr></w:style>"#,
        "",
    );
    for (mask, first, expected) in [("0600", 1, Some(true)), ("0620", 0, None)] {
        let t = table(&format!(r#"{mask}" w:firstRow="{first}"#));
        let cell = Cell {
            table: &t,
            row: (0, 2),
            column: (1, 3),
            headers: (false, 0),
        };
        assert_eq!(
            r.resolve(&Paragraph::default(), None, Some(cell), None)
                .bold
                .map(|x| x.0),
            expected
        );
    }
}

#[test]
fn whole_table_conditional_run_does_not_replace_the_root_run() {
    let r = resolver(
        "",
        r#"<w:style w:type="table" w:styleId="T">
        <w:rPr><w:color w:val="110000"/></w:rPr>
        <w:tblStylePr w:type="wholeTable"><w:rPr><w:b/><w:color w:val="FF0000"/></w:rPr></w:tblStylePr>
        </w:style>"#,
        "",
    );
    let t = table("0600");
    let p = Paragraph::default();
    let cell = Cell {
        table: &t,
        row: (1, 3),
        column: (1, 3),
        headers: (false, 0),
    };
    let text = r.resolve(&p, None, Some(cell), None);
    assert_eq!(text.bold, None);
    assert_eq!(text.color.map(|x| x.0), Some(HexColor::Rgb([0x11, 0, 0])));
}
