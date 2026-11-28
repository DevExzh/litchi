//! Assembling OPC packages from authored parts, and XML text helpers shared
//! by the XLSX and XLSB writers.

use litchi_opc::{BlobPart, OpcPackage, PackURI, Part as _};

/// One relationship of a part or of the package.
#[derive(Debug, Clone)]
pub(crate) struct Rel {
    pub(crate) id: String,
    pub(crate) kind: &'static str,
    pub(crate) target: String,
    pub(crate) external: bool,
}

/// One authored part.
#[derive(Debug, Clone)]
pub(crate) struct PartSpec {
    /// The absolute part name, such as `/xl/workbook.xml`.
    pub(crate) name: String,
    pub(crate) content_type: &'static str,
    pub(crate) data: Vec<u8>,
    pub(crate) rels: Vec<Rel>,
}

pub(crate) const REL_OFFICE_DOCUMENT: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument";
pub(crate) const REL_CORE: &str =
    "http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties";
pub(crate) const REL_APP: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties";
pub(crate) const REL_WORKSHEET: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet";
pub(crate) const REL_STYLES: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles";
pub(crate) const REL_SHARED_STRINGS: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings";
pub(crate) const REL_HYPERLINK: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink";
pub(crate) const REL_EXTERNAL_LINK: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLink";
pub(crate) const REL_EXTERNAL_LINK_PATH: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLinkPath";
pub(crate) const REL_COMMENTS: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments";
pub(crate) const REL_VML_DRAWING: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/vmlDrawing";
pub(crate) const REL_THEME: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme";

pub(crate) const CT_CORE: &str = "application/vnd.openxmlformats-package.core-properties+xml";
pub(crate) const CT_APP: &str =
    "application/vnd.openxmlformats-officedocument.extended-properties+xml";

/// Builds the package bytes.
pub(crate) fn build(parts: Vec<PartSpec>, package_rels: &[Rel]) -> Result<Vec<u8>, litchi_opc::OpcError> {
    let mut package = OpcPackage::new();
    for spec in parts {
        let mut part = BlobPart::new(PackURI::new(spec.name).map_err(litchi_opc::OpcError::InvalidPackUri)?, spec.content_type.to_owned(), spec.data);
        for rel in spec.rels {
            part.rels_mut()
                .add_relationship(rel.kind.to_owned(), rel.target, rel.id, rel.external);
        }
        package.add_part(Box::new(part));
    }
    for rel in package_rels {
        package.rels_mut().add_relationship(
            rel.kind.to_owned(),
            rel.target.clone(),
            rel.id.clone(),
            rel.external,
        );
    }
    litchi_opc::PackageWriter::to_bytes(&package)
}

/// Escapes text for an XML element or attribute, dropping characters XML
/// 1.0 cannot hold and writing the rest as `_xHHHH_` escapes where
/// SpreadsheetML expects them.
pub(crate) fn escape(text: &str) -> String {
    let mut out = String::with_capacity(text.len());
    for c in text.chars() {
        match c {
            '&' => out.push_str("&amp;"),
            '<' => out.push_str("&lt;"),
            '>' => out.push_str("&gt;"),
            '"' => out.push_str("&quot;"),
            '\t' | '\n' | '\r' => out.push(c),
            c if u32::from(c) < 0x20 || c == '\u{FFFE}' || c == '\u{FFFF}' => {
                out.push_str(&format!("_x{:04X}_", u32::from(c)));
            },
            c => out.push(c),
        }
    }
    out
}

/// A number as SpreadsheetML writes a cell value.
pub(crate) fn number(value: f64) -> String {
    let magnitude = value.abs();
    if magnitude != 0.0 && !(1e-6..1e16).contains(&magnitude) {
        format!("{value:E}")
    } else {
        format!("{value}")
    }
}

/// Core properties XML of `metadata`.
pub(crate) fn core_xml(metadata: &litchi_core::Metadata) -> String {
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
    let keywords = metadata.keywords.join(" ");
    element("cp:keywords", Some(&keywords));
    element("dc:description", metadata.description.as_deref());
    element("cp:lastModifiedBy", metadata.last_modified_by.as_deref());
    element("cp:category", metadata.category.as_deref());
    let stamp = |time: &litchi_core::metadata::Timestamp| {
        time.naive().format("%Y-%m-%dT%H:%M:%SZ").to_string()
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
pub(crate) fn app_xml(metadata: &litchi_core::Metadata) -> String {
    let mut xml = String::from(
        "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n<Properties \
         xmlns=\"http://schemas.openxmlformats.org/officeDocument/2006/extended-properties\" \
         xmlns:vt=\"http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes\">\
         <Application>Microsoft Excel</Application>",
    );
    if let Some(manager) = metadata.manager.as_deref() {
        xml.push_str(&format!("<Manager>{}</Manager>", escape(manager)));
    }
    if let Some(company) = metadata.company.as_deref() {
        xml.push_str(&format!("<Company>{}</Company>", escape(company)));
    }
    xml.push_str("</Properties>");
    xml
}
