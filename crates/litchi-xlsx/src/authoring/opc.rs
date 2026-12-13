//! Assembling OPC packages from authored parts, and XML text helpers shared
//! by the XLSX and XLSB writers.

use std::io::Write;

/// One relationship of a part or of the package.
#[derive(Debug, Clone)]
pub(super) struct Rel {
    pub(super) id: String,
    pub(super) kind: &'static str,
    pub(super) target: String,
    pub(super) external: bool,
}

/// One authored part.
#[derive(Debug, Clone)]
pub(super) struct PartSpec {
    /// The absolute part name, such as `/xl/workbook.xml`.
    pub(super) name: String,
    pub(super) content_type: &'static str,
    pub(super) data: std::sync::Arc<Vec<u8>>,
    pub(super) rels: Vec<Rel>,
}

pub(super) const REL_OFFICE_DOCUMENT: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument";
pub(super) const REL_CORE: &str =
    "http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties";
pub(super) const REL_APP: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties";
pub(super) const REL_WORKSHEET: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet";
pub(super) const REL_STYLES: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles";
pub(super) const REL_SHARED_STRINGS: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings";
pub(super) const REL_HYPERLINK: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink";
pub(super) const REL_EXTERNAL_LINK: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLink";
pub(super) const REL_EXTERNAL_LINK_PATH: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLinkPath";
pub(super) const REL_COMMENTS: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments";
pub(super) const REL_VML_DRAWING: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/vmlDrawing";

pub(super) const CT_CORE: &str = "application/vnd.openxmlformats-package.core-properties+xml";
pub(super) const CT_APP: &str =
    "application/vnd.openxmlformats-officedocument.extended-properties+xml";

/// Builds the package bytes through the typed OPC package writer.
///
/// Keeping package assembly in `litchi-opc` gives the generated workbook the
/// same relationship, content-type, ZIP and XML validation path as every
/// other OOXML writer. The result is reopened by the target leaf crate, which
/// validates the format-specific graph.
pub(super) fn build_to(
    mut output: impl Write,
    parts: Vec<PartSpec>,
    package_rels: &[Rel],
    audit_limits: xml_minifier::audit::Limits,
) -> std::io::Result<()> {
    let mut package = litchi_opc::OpcPackage::new();
    for part in parts {
        let partname = litchi_opc::PackURI::new(&part.name).map_err(std::io::Error::other)?;
        let mut authored = litchi_opc::part::PartFactory::load_shared(
            partname,
            part.content_type.to_owned(),
            part.data,
        )
        .map_err(std::io::Error::other)?;
        for relationship in part.rels {
            let mode = if relationship.external {
                litchi_opc::TargetMode::External
            } else {
                litchi_opc::TargetMode::Internal
            };
            authored
                .rels_mut()
                .try_add_relationship(
                    relationship.kind.to_owned(),
                    relationship.target,
                    relationship.id,
                    mode,
                )
                .map_err(std::io::Error::other)?;
        }
        package.add_part(authored);
    }
    for relationship in package_rels {
        let mode = if relationship.external {
            litchi_opc::TargetMode::External
        } else {
            litchi_opc::TargetMode::Internal
        };
        package
            .rels_mut()
            .try_add_relationship(
                relationship.kind.to_owned(),
                relationship.target.clone(),
                relationship.id.clone(),
                mode,
            )
            .map_err(std::io::Error::other)?;
    }
    litchi_opc::PackageWriter::write_to_with_xml_limits(&mut output, &package, audit_limits)
        .map_err(std::io::Error::other)
}

/// Escape ordinary XML without interpreting formula text as an Xstring.
pub(super) fn escape(text: &str) -> String {
    encode::<false>(text)
}

/// ST_Xstring fields have a second escape layer. A literal escape sequence
/// must encode its first underscore, including when sequences overlap.
pub(super) fn xstring(text: &str) -> String {
    encode::<true>(text)
}

fn encode<const XSTRING: bool>(text: &str) -> String {
    let mut out = String::with_capacity(text.len());
    for (index, c) in text.char_indices() {
        match c {
            '_' if XSTRING
                && crate::raw::strings::spreadsheet_escape_at(text.as_bytes(), index).is_some() =>
            {
                out.push_str("_x005F_")
            },
            '&' => out.push_str("&amp;"),
            '<' => out.push_str("&lt;"),
            '>' => out.push_str("&gt;"),
            '"' => out.push_str("&quot;"),
            '\r' => out.push_str("&#13;"),
            '\t' => out.push_str("&#9;"),
            '\n' => out.push_str("&#10;"),
            c if u32::from(c) < 0x20 || c == '\u{FFFE}' || c == '\u{FFFF}' => {
                out.push_str(&format!("_x{:04X}_", u32::from(c)));
            },
            c => out.push(c),
        }
    }
    out
}

/// A number as SpreadsheetML writes a cell value.
pub(super) fn push_number(out: &mut String, value: f64) {
    use std::fmt::Write as _;
    let magnitude = value.abs();
    if magnitude != 0.0 && !(1e-6..1e16).contains(&magnitude) {
        let _ = write!(out, "{value:E}");
    } else {
        let _ = write!(out, "{value}");
    }
}

/// Core properties XML of `metadata`.
pub(super) fn core_xml(metadata: &litchi_core::Metadata, open_document: bool) -> String {
    let mut xml = String::from(
        "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n<cp:coreProperties \
         xmlns:cp=\"http://schemas.openxmlformats.org/package/2006/metadata/core-properties\" \
         xmlns:dc=\"http://purl.org/dc/elements/1.1/\" xmlns:dcterms=\"http://purl.org/dc/terms/\" \
         xmlns:dcmitype=\"http://purl.org/dc/dcmitype/\" \
         xmlns:xsi=\"http://www.w3.org/2001/XMLSchema-instance\">",
    );
    let mut element = |tag: &str, value: Option<&str>| {
        if let Some(value) = value.filter(|value| !value.is_empty()) {
            xml.push_str(&format!("<{tag}>{}</{tag}>", escape(value)));
        }
    };
    element("dc:title", metadata.title.as_deref());
    element("dc:subject", metadata.subject.as_deref());
    element("dc:creator", metadata.author.as_deref());
    if open_document {
        element("dc:language", metadata.language.as_deref());
    }
    let keywords = metadata
        .keywords
        .join(if open_document { ", " } else { " " });
    element("cp:keywords", Some(&keywords));
    element("dc:description", metadata.description.as_deref());
    element("cp:lastModifiedBy", metadata.last_modified_by.as_deref());
    element("cp:category", metadata.category.as_deref());
    let stamp = |time: &litchi_core::metadata::Timestamp| {
        if open_document {
            time.to_string()
        } else {
            time.naive().format("%Y-%m-%dT%H:%M:%SZ").to_string()
        }
    };
    if let Some(created) = &metadata.created {
        xml.push_str(&format!(
            "<dcterms:created xsi:type=\"dcterms:W3CDTF\">{}</dcterms:created>",
            stamp(created)
        ));
    }
    if let Some(modified) = &metadata.modified {
        xml.push_str(&format!(
            "<dcterms:modified xsi:type=\"dcterms:W3CDTF\">{}</dcterms:modified>",
            stamp(modified)
        ));
    }
    xml.push_str("</cp:coreProperties>");
    xml
}

/// Extended (application) properties XML.
pub(super) fn app_xml(metadata: &litchi_core::Metadata) -> String {
    let mut xml = String::from(
        "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n<Properties \
         xmlns=\"http://schemas.openxmlformats.org/officeDocument/2006/extended-properties\" \
         xmlns:vt=\"http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes\">",
    );
    // A new workbook names litchi as its producer unless the caller set one.
    let application = metadata
        .application
        .as_deref()
        .unwrap_or(litchi_core::producer::NAME);
    xml.push_str(&format!(
        "<Application>{}</Application>",
        escape(application)
    ));
    if let Some(manager) = metadata.manager.as_deref() {
        xml.push_str(&format!("<Manager>{}</Manager>", escape(manager)));
    }
    if let Some(company) = metadata.company.as_deref() {
        xml.push_str(&format!("<Company>{}</Company>", escape(company)));
    }
    xml.push_str("</Properties>");
    xml
}
