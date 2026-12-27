//! Text data styles in documents saved by spreadsheet applications.
use super::{CellFormats, OFFICE, STYLE, XmlStreamLimits};
use crate::advanced::NUMBER;

fn document(body: &str) -> String {
    format!(
        r#"<o:document-content xmlns:o="{OFFICE}" xmlns:s="{STYLE}" xmlns:n="{NUMBER}"><o:automatic-styles>{body}</o:automatic-styles><o:body/></o:document-content>"#
    )
}

const CELL: &str = r#"<s:style s:name="c" s:family="table-cell" s:data-style-name="N"/>"#;

#[test]
fn only_one_unadorned_text_placeholder_means_text() -> Result<(), litchi_odf_common::Error> {
    for (contents, code) in [
        ("<n:text-content/>", Some("@")),
        ("\n  <n:text-content></n:text-content>\n", Some("@")),
        (
            "<n:text-content/><s:map s:condition='value()&gt;0' s:apply-style-name='P'/>",
            None,
        ),
        ("<n:text-content/><n:text> kg</n:text>", None),
        ("<n:text>/</n:text><n:text-content/>", None),
        ("<n:text-content/><n:text-content/>", None),
        ("<n:text-content><n:text/></n:text-content>", None),
        ("<s:text-content/>", None),
        ("<n:text-content/>extra", None),
        ("", None),
    ] {
        let xml = document(&format!(
            "<n:text-style s:name='N'>{contents}</n:text-style>{CELL}"
        ));
        let formats = CellFormats::parse(&xml, XmlStreamLimits::owner_default_value())?;
        assert_eq!(formats.number_format("c"), code, "{contents}");
    }
    Ok(())
}

#[test]
fn unrelated_text_styles_do_not_require_the_full_catalog() {
    let xml = document(&format!(
        r#"<n:text-style s:name="N1"><n:text-content/></n:text-style>{CELL}"#
    ));
    let formats = CellFormats::selected(&xml, None, XmlStreamLimits::owner_default_value(), "c");
    assert!(formats.is_some_and(|f| f.number_format("c").is_none()));
}

#[test]
fn point_lookup_skips_mixed_sections_and_finds_split_and_escaped_names() {
    let limits = XmlStreamLimits::owner_default_value();
    for extra in ["<n:text> kg</n:text>", "<s:map/>"] {
        let xml = document(&format!(
            "{CELL}<n:text-style s:name='N'><n:text-content/>{extra}</n:text-style>"
        ));
        assert!(CellFormats::selected(&xml, None, limits, "c").is_some());
    }
    for pad in 240..310 {
        let xml = document(&format!(
            "{CELL}{}<n:text-style s:name='&#78;'><n:text-content/></n:text-style>",
            " ".repeat(pad)
        ));
        assert!(CellFormats::selected(&xml, None, limits, "c").is_none());
    }
}

#[test]
fn calc_text_data_style_is_available_on_a_point_read() {
    let xml = document(&format!(
        r#"<number:text-style s:name="N"><number:text-content/></number:text-style>{CELL}"#
    ))
    .replace("xmlns:n=", "xmlns:number=");
    let formats = CellFormats::selected(&xml, None, XmlStreamLimits::owner_default_value(), "c");
    assert!(formats.is_some_and(|f| f.number_format("c") == Some("@")));
}
