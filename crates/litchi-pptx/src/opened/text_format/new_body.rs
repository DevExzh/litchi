//! The first text edit on an AutoShape supplies its optional p:txBody.
use super::{
    DML_NAMESPACE, Error, NamespaceResolver, Node, Preset, Result, STRICT_DML_NAMESPACE,
    TextProperties, child, drawing_children, element_attribute, rewrite_body, rewrite_body_text,
};
use litchi_core::edit::RefusalKind;

pub(super) fn create(
    shape: &[u8],
    kids: &[Node],
    properties: &TextProperties<'_>,
    scope: &NamespaceResolver,
) -> Result<Vec<u8>> {
    let mut preset = properties.geometry;
    if preset.is_none()
        && let Some(sp) = child(shape, kids, b"spPr")
        && let Some(geom) = child(
            shape,
            &drawing_children(shape, sp, Some(scope))?,
            b"prstGeom",
        )
    {
        preset = element_attribute(&shape[geom.span.clone()], b"prst")?
            .and_then(|v| v.trim().parse().ok());
    }
    if preset
        .is_some_and(|p| p == Preset::LineInv || super::super::transaction::connector_preset(p))
    {
        return Err(Error::refused(
            RefusalKind::UnsupportedProperty,
            "edit_line_text",
            "PowerPoint does not display text on a line. Add a text box beside it.",
        ));
    }
    // Bind both names here. A producer may use 'a' for PresentationML or
    // declare the drawing namespace only on a sibling.
    let (p, a) = if properties.strict {
        (
            "http://purl.oclc.org/ooxml/presentationml/main",
            STRICT_DML_NAMESPACE,
        )
    } else {
        (
            "http://schemas.openxmlformats.org/presentationml/2006/main",
            DML_NAMESPACE,
        )
    };
    // Keep an editable run even when the first assignment changes only
    // the frame. Later run formatting then also updates the paragraph mark.
    let body = format!(
        r#"<p:txBody xmlns:p="{p}" xmlns:a="{a}"><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t/></a:r><a:endParaRPr/></a:p></p:txBody>"#
    );
    match properties.text {
        Some(text) if !text.is_empty() => {
            rewrite_body_text(body.as_bytes(), text, properties, Some(scope))
        },
        _ => {
            let format = TextProperties {
                text: None,
                ..*properties
            };
            rewrite_body(body.as_bytes(), None, None, None, &format, Some(scope))
        },
    }
}
