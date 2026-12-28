//! Word text formatting over document defaults and table styles.
use litchi_docx::properties::{HexColor, Paragraph, Table};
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
