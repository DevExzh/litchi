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
