//! Assembling OPC packages from authored parts, and XML text helpers shared
//! by the XLSX and XLSB writers.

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

pub(crate) const CT_CORE: &str = "application/vnd.openxmlformats-package.core-properties+xml";
pub(crate) const CT_APP: &str =
    "application/vnd.openxmlformats-officedocument.extended-properties+xml";

/// Builds the package bytes: the parts, their relationship parts and the
/// content-type manifest, deflated into a ZIP archive.
///
/// The writer assembles the archive itself rather than through
/// `litchi-opc`, whose authored-XML audit bounds attributes per part well
/// below what a large worksheet holds; the result is reopened with the
/// target leaf crate, which validates it.
pub(crate) fn build(parts: Vec<PartSpec>, package_rels: &[Rel]) -> std::io::Result<Vec<u8>> {
    let mut manifest = String::from(
        "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n<Types \
         xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\">\
         <Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/>\
         <Default Extension=\"xml\" ContentType=\"application/xml\"/>",
    );
    for part in &parts {
        manifest.push_str(&format!(
            "<Override PartName=\"{}\" ContentType=\"{}\"/>",
            escape(&part.name),
            part.content_type
        ));
    }
    manifest.push_str("</Types>");
    let mut zip = Zip::default();
    zip.add("[Content_Types].xml", manifest.as_bytes())?;
    zip.add("_rels/.rels", rels_xml(package_rels).as_bytes())?;
    for part in &parts {
        let name = part.name.trim_start_matches('/');
        zip.add(name, &part.data)?;
        if !part.rels.is_empty() {
            let (folder, file) = name.rsplit_once('/').unwrap_or(("", name));
            let rels_name = if folder.is_empty() {
                format!("_rels/{file}.rels")
            } else {
                format!("{folder}/_rels/{file}.rels")
            };
            zip.add(&rels_name, rels_xml(&part.rels).as_bytes())?;
        }
    }
    zip.finish()
}

fn rels_xml(rels: &[Rel]) -> String {
    let mut xml = String::from(
        "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n<Relationships \
         xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">",
    );
    for rel in rels {
        xml.push_str(&format!(
            "<Relationship Id=\"{}\" Type=\"{}\" Target=\"{}\"{}/>",
            escape(&rel.id),
            rel.kind,
            escape(&rel.target),
            if rel.external {
                " TargetMode=\"External\""
            } else {
                ""
            }
        ));
    }
    xml.push_str("</Relationships>");
    xml
}

/// A minimal ZIP writer: deflated entries, no ZIP64.
#[derive(Default)]
struct Zip {
    data: Vec<u8>,
    central: Vec<u8>,
    count: u16,
}

fn crc32(data: &[u8]) -> u32 {
    let mut crc = 0xFFFF_FFFF_u32;
    for byte in data {
        crc ^= u32::from(*byte);
        for _ in 0..8 {
            let mask = (crc & 1).wrapping_neg();
            crc = (crc >> 1) ^ (0xEDB8_8320 & mask);
        }
    }
    !crc
}

impl Zip {
    fn add(&mut self, name: &str, data: &[u8]) -> std::io::Result<()> {
        use std::io::Write as _;
        let too_large = || std::io::Error::other("the package exceeds the ZIP32 limits");
        let mut encoder =
            flate2::write::DeflateEncoder::new(Vec::new(), flate2::Compression::default());
        encoder.write_all(data)?;
        let compressed = encoder.finish()?;
        let crc = crc32(data);
        let offset = u32::try_from(self.data.len()).map_err(|_| too_large())?;
        let size = u32::try_from(data.len()).map_err(|_| too_large())?;
        let packed = u32::try_from(compressed.len()).map_err(|_| too_large())?;
        let name_length = u16::try_from(name.len()).map_err(|_| too_large())?;
        let mut header = Vec::with_capacity(30 + name.len());
        header.extend_from_slice(&0x0403_4B50_u32.to_le_bytes());
        header.extend_from_slice(&20_u16.to_le_bytes());
        header.extend_from_slice(&0_u16.to_le_bytes());
        header.extend_from_slice(&8_u16.to_le_bytes());
        header.extend_from_slice(&0_u16.to_le_bytes());
        header.extend_from_slice(&0x0021_u16.to_le_bytes());
        header.extend_from_slice(&crc.to_le_bytes());
        header.extend_from_slice(&packed.to_le_bytes());
        header.extend_from_slice(&size.to_le_bytes());
        header.extend_from_slice(&name_length.to_le_bytes());
        header.extend_from_slice(&0_u16.to_le_bytes());
        header.extend_from_slice(name.as_bytes());
        self.data.extend_from_slice(&header);
        self.data.extend_from_slice(&compressed);
        let central = &mut self.central;
        central.extend_from_slice(&0x0201_4B50_u32.to_le_bytes());
        central.extend_from_slice(&20_u16.to_le_bytes());
        central.extend_from_slice(&20_u16.to_le_bytes());
        central.extend_from_slice(&0_u16.to_le_bytes());
        central.extend_from_slice(&8_u16.to_le_bytes());
        central.extend_from_slice(&0_u16.to_le_bytes());
        central.extend_from_slice(&0x0021_u16.to_le_bytes());
        central.extend_from_slice(&crc.to_le_bytes());
        central.extend_from_slice(&packed.to_le_bytes());
        central.extend_from_slice(&size.to_le_bytes());
        central.extend_from_slice(&name_length.to_le_bytes());
        // Extra and comment lengths, disk, internal attributes.
        central.extend_from_slice(&[0; 8]);
        // External attributes.
        central.extend_from_slice(&0_u32.to_le_bytes());
        central.extend_from_slice(&offset.to_le_bytes());
        central.extend_from_slice(name.as_bytes());
        self.count = self.count.checked_add(1).ok_or_else(too_large)?;
        Ok(())
    }

    fn finish(mut self) -> std::io::Result<Vec<u8>> {
        let too_large = || std::io::Error::other("the package exceeds the ZIP32 limits");
        let offset = u32::try_from(self.data.len()).map_err(|_| too_large())?;
        let size = u32::try_from(self.central.len()).map_err(|_| too_large())?;
        self.data.extend_from_slice(&self.central);
        self.data.extend_from_slice(&0x0605_4B50_u32.to_le_bytes());
        self.data.extend_from_slice(&[0; 4]);
        self.data.extend_from_slice(&self.count.to_le_bytes());
        self.data.extend_from_slice(&self.count.to_le_bytes());
        self.data.extend_from_slice(&size.to_le_bytes());
        self.data.extend_from_slice(&offset.to_le_bytes());
        self.data.extend_from_slice(&0_u16.to_le_bytes());
        Ok(self.data)
    }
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
