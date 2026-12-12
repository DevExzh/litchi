//! Writing an `OpenDocument` package under the conversion's output ceiling.
//!
//! [`write`] streams the package through `litchi-odf-common`'s
//! `PackageWriter` into the conversion's bounded sink: the `mimetype`
//! member first and stored (ODF 1.3 part 2, 3.3), then the members the
//! writer adds, then `META-INF/manifest.xml`, which the package writer
//! derives from the members. [`content_xml`] and [`StylesXml`] give the
//! document shells the format writers fill.

use litchi_core::FileFormat;
use litchi_odf_common::constants;
use litchi_odf_common::core::{PackageWriter, PackageWriterError, StreamingArchiveLimits};

use crate::convert::{LimitedOutput, write_limited};
use crate::error::{Error, Result};
use crate::options::Options;

/// The kind of an `OpenDocument` package a conversion writes.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum Kind {
    /// An `.odt` text document.
    Text,
    /// An `.ods` spreadsheet.
    Spreadsheet,
    /// An `.odp` presentation.
    Presentation,
}

impl Kind {
    /// The format of the package.
    pub(crate) const fn format(self) -> FileFormat {
        match self {
            Self::Text => FileFormat::Odt,
            Self::Spreadsheet => FileFormat::Ods,
            Self::Presentation => FileFormat::Odp,
        }
    }

    /// The content of the `mimetype` member.
    pub(crate) const fn mimetype(self) -> &'static str {
        match self {
            Self::Text => constants::ODF_TEXT,
            Self::Spreadsheet => constants::ODF_SPREADSHEET,
            Self::Presentation => constants::ODF_PRESENTATION,
        }
    }

    /// The child of `office:body` that holds the document content.
    pub(crate) const fn body_element(self) -> &'static str {
        match self {
            Self::Text => "office:text",
            Self::Spreadsheet => "office:spreadsheet",
            Self::Presentation => "office:presentation",
        }
    }
}

/// The namespace declarations of a content or styles document.
pub(crate) const NAMESPACES: &str = concat!(
    r#" xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0""#,
    r#" xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0""#,
    r#" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0""#,
    r#" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0""#,
    r#" xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0""#,
    r#" xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0""#,
    r#" xmlns:xlink="http://www.w3.org/1999/xlink""#,
    r#" xmlns:dc="http://purl.org/dc/elements/1.1/""#,
    r#" xmlns:meta="urn:oasis:names:tc:opendocument:xmlns:meta:1.0""#,
    r#" xmlns:number="urn:oasis:names:tc:opendocument:xmlns:datastyle:1.0""#,
    r#" xmlns:presentation="urn:oasis:names:tc:opendocument:xmlns:presentation:1.0""#,
    r#" xmlns:svg="urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0""#,
    r#" xmlns:chart="urn:oasis:names:tc:opendocument:xmlns:chart:1.0""#,
    r#" xmlns:dr3d="urn:oasis:names:tc:opendocument:xmlns:dr3d:1.0""#,
    r#" xmlns:math="http://www.w3.org/1998/Math/MathML""#,
    r#" xmlns:form="urn:oasis:names:tc:opendocument:xmlns:form:1.0""#,
    r#" xmlns:script="urn:oasis:names:tc:opendocument:xmlns:script:1.0""#,
    r#" xmlns:smil="urn:oasis:names:tc:opendocument:xmlns:smil-compatible:1.0""#,
    r#" xmlns:anim="urn:oasis:names:tc:opendocument:xmlns:animation:1.0""#,
    r#" xmlns:of="urn:oasis:names:tc:opendocument:xmlns:of:1.2""#,
    r#" office:version="1.3""#,
);

/// The XML declaration every part starts with.
const DECLARATION: &str = r#"<?xml version="1.0" encoding="UTF-8"?>"#;

/// The `content.xml` of a package of `kind`: the font declarations, the
/// automatic styles and the body content, each already serialized.
pub(crate) fn content_xml(
    kind: Kind,
    font_faces: &str,
    automatic_styles: &str,
    body: &str,
) -> String {
    let element = kind.body_element();
    let mut out = String::with_capacity(
        DECLARATION.len()
            + NAMESPACES.len()
            + font_faces.len()
            + automatic_styles.len()
            + body.len()
            + 256,
    );
    out.push_str(DECLARATION);
    out.push_str("<office:document-content");
    out.push_str(NAMESPACES);
    out.push('>');
    wrap(&mut out, "office:font-face-decls", font_faces);
    wrap(&mut out, "office:automatic-styles", automatic_styles);
    out.push_str("<office:body>");
    wrap(&mut out, element, body);
    out.push_str("</office:body></office:document-content>");
    out
}

/// Appends `<name>content</name>`, or `<name/>` for empty content.
fn wrap(out: &mut String, name: &str, content: &str) {
    out.push('<');
    out.push_str(name);
    if content.is_empty() {
        out.push_str("/>");
    } else {
        out.push('>');
        out.push_str(content);
        out.push_str("</");
        out.push_str(name);
        out.push('>');
    }
}

/// The sections of a `styles.xml`, each already serialized.
#[derive(Debug, Default, Clone)]
pub(crate) struct StylesXml {
    /// The content of `office:font-face-decls`.
    pub(crate) font_faces: String,
    /// The content of `office:styles`: the common styles.
    pub(crate) styles: String,
    /// The content of `office:automatic-styles`: page layouts and the
    /// automatic styles of the master pages.
    pub(crate) automatic_styles: String,
    /// The content of `office:master-styles`.
    pub(crate) master_styles: String,
}

impl StylesXml {
    /// The `styles.xml` document.
    pub(crate) fn to_xml(&self) -> String {
        let mut out = String::from(DECLARATION);
        out.push_str("<office:document-styles");
        out.push_str(NAMESPACES);
        out.push('>');
        wrap(&mut out, "office:font-face-decls", &self.font_faces);
        wrap(&mut out, "office:styles", &self.styles);
        wrap(&mut out, "office:automatic-styles", &self.automatic_styles);
        wrap(&mut out, "office:master-styles", &self.master_styles);
        out.push_str("</office:document-styles>");
        out
    }
}

/// An `OpenDocument` package being written; see [`write`].
pub(crate) struct Package<'sink> {
    kind: Kind,
    writer: PackageWriter<&'sink mut LimitedOutput>,
}

impl<'sink> Package<'sink> {
    /// The kind of the package.
    pub(crate) const fn kind(&self) -> Kind {
        self.kind
    }

    pub(crate) fn error(&self, error: PackageWriterError) -> Error {
        if let Some(limit) = error.xml_limit() {
            use litchi_odf_common::core::GeneratedXmlLimitResource as Resource;
            let kind = match limit.resource() {
                Resource::Bytes => crate::LimitKind::EntryBytes,
                Resource::Attributes => crate::LimitKind::XmlAttributes,
                _ => return Error::write(self.kind.format(), error.into_core_error()),
            };
            return Error::LimitExceeded {
                limit: kind,
                observed: limit.actual() as u64,
                maximum: limit.maximum() as u64,
            };
        }
        Error::write(self.kind.format(), error.into_core_error())
    }

    /// Adds the XML member `path`, such as `content.xml`. The package
    /// writer checks that it is well-formed before writing it.
    pub(crate) fn add_xml(&mut self, path: &str, xml: &[u8]) -> Result<()> {
        self.writer
            .add_authored_xml(path, xml, "text/xml")
            .map_err(|error| self.error(error))
    }

    /// Audits and streams successive XML elements into one package member,
    /// preserving a converter's typed refusal from inside the producer.
    pub(crate) fn generated_xml(
        &mut self,
        path: &str,
        envelope: litchi_odf_common::core::GeneratedXmlEnvelope,
        limits: litchi_odf_common::core::GeneratedXmlLimits,
        mut next: impl FnMut(&mut dyn std::io::Write) -> Result<bool>,
    ) -> Result<litchi_odf_common::core::GeneratedXmlReport> {
        let mut failure = None;
        let result = self.writer.add_generated_xml(
            path,
            "text/xml",
            envelope,
            limits,
            limits.max_bytes(),
            |sink| {
                next(sink).map_err(|e| {
                    failure = Some(e);
                    litchi_core::Error::InvalidFormat("cannot write generated XML element".into())
                })
            },
        );
        if let Some(error) = failure {
            return Err(error);
        }
        result.map_err(|e| self.error(e))
    }

    /// Adds the binary member `path`, such as `Pictures/1.png`, with its
    /// media type in the manifest.
    pub(crate) fn add_media(&mut self, path: &str, bytes: &[u8], media_type: &str) -> Result<()> {
        self.writer
            .add_file_with_media_type(path, bytes, media_type)
            .map_err(|error| Error::write(self.kind.format(), error))
    }

    /// The package writer, for members that are streamed rather than
    /// added whole.
    pub(crate) fn writer(&mut self) -> &mut PackageWriter<&'sink mut LimitedOutput> {
        &mut self.writer
    }
}

/// Writes a package of `kind` under the output ceiling of `options`: the
/// stored `mimetype` member, then the members `build` adds, then the
/// manifest.
///
/// # Errors
///
/// [`Error::LimitExceeded`] when the package outgrows the output ceiling,
/// [`Error::Write`] when the package writer refuses a member, and the
/// errors of `build`.
pub(crate) fn write(
    kind: Kind,
    options: &Options,
    build: impl FnOnce(&mut Package<'_>) -> Result<()>,
) -> Result<Vec<u8>> {
    write_limited(
        options,
        |sink| {
            let mut package = Package {
                kind,
                writer: PackageWriter::with_writer(sink, StreamingArchiveLimits::default()),
            };
            package
                .writer
                .set_mimetype_streaming(kind.mimetype())
                .map_err(|error| package.error(error))?;
            build(&mut package)?;
            let Package { kind, writer } = package;
            writer
                .finish_to_writer()
                .map(|_| ())
                .map_err(|error| Error::write(kind.format(), error.into_core_error()))
        },
        |error| error,
    )
}

/// Writes the package of `kind` with an empty body, the default styles
/// shell and `meta.xml` from `metadata`.
pub(crate) fn write_empty(
    kind: Kind,
    metadata: &litchi_core::Metadata,
    options: &Options,
) -> Result<Vec<u8>> {
    write(kind, options, |package| {
        package.add_xml("content.xml", content_xml(kind, "", "", "").as_bytes())?;
        package.add_xml("styles.xml", StylesXml::default().to_xml().as_bytes())?;
        package.add_xml("meta.xml", super::meta::meta_xml(metadata).as_bytes())
    })
}

/// A package of `kind` holding `body` and `automatic_styles` in its content,
/// for tests that feed hand-written parts to the readers. The members are
/// stored without the package writer, whose XML audit would refuse the
/// hostile nesting some tests need.
#[cfg(test)]
pub(crate) fn sample(kind: Kind, automatic_styles: &str, body: &str) -> Vec<u8> {
    sample_with_styles(kind, automatic_styles, body, &StylesXml::default())
}

#[cfg(test)]
pub(crate) fn sample_with_styles(
    kind: Kind,
    automatic_styles: &str,
    body: &str,
    styles: &StylesXml,
) -> Vec<u8> {
    fn crc32(bytes: &[u8]) -> u32 {
        !bytes.iter().fold(!0u32, |crc, &b| {
            (0..8).fold(crc ^ u32::from(b), |c, _| {
                (c >> 1) ^ (0xEDB8_8320 & 0u32.wrapping_sub(c & 1))
            })
        })
    }
    let manifest = format!(
        r#"<?xml version="1.0" encoding="UTF-8"?><manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0" manifest:version="1.3"><manifest:file-entry manifest:full-path="/" manifest:media-type="{}"/><manifest:file-entry manifest:full-path="content.xml" manifest:media-type="text/xml"/><manifest:file-entry manifest:full-path="styles.xml" manifest:media-type="text/xml"/></manifest:manifest>"#,
        kind.mimetype()
    );
    let members = [
        ("mimetype", kind.mimetype().as_bytes().to_vec()),
        (
            "content.xml",
            content_xml(kind, "", automatic_styles, body).into_bytes(),
        ),
        ("styles.xml", styles.to_xml().into_bytes()),
        ("META-INF/manifest.xml", manifest.into_bytes()),
    ];
    let mut out = Vec::new();
    let mut central = Vec::new();
    for (name, data) in &members {
        let offset = out.len() as u32;
        let crc = crc32(data);
        let header = |signature: u32, central: bool| {
            let mut h = signature.to_le_bytes().to_vec();
            if central {
                h.extend(20u16.to_le_bytes());
            }
            for v in [20u16, 0, 0, 0, 0] {
                h.extend(v.to_le_bytes());
            }
            for v in [crc, data.len() as u32, data.len() as u32] {
                h.extend(v.to_le_bytes());
            }
            h.extend((name.len() as u16).to_le_bytes());
            h.extend(0u16.to_le_bytes());
            if central {
                for v in [0u16, 0, 0] {
                    h.extend(v.to_le_bytes());
                }
                h.extend(0u32.to_le_bytes());
                h.extend(offset.to_le_bytes());
            }
            h.extend(name.as_bytes());
            h
        };
        out.extend(header(0x0403_4b50, false));
        out.extend(data);
        central.extend(header(0x0201_4b50, true));
    }
    let start = out.len() as u32;
    out.extend(&central);
    out.extend(0x0605_4b50u32.to_le_bytes());
    for v in [0u16, 0, members.len() as u16, members.len() as u16] {
        out.extend(v.to_le_bytes());
    }
    out.extend((central.len() as u32).to_le_bytes());
    out.extend(start.to_le_bytes());
    out.extend(0u16.to_le_bytes());
    out
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::error::LimitKind;

    const KINDS: [Kind; 3] = [Kind::Text, Kind::Spreadsheet, Kind::Presentation];

    fn kinds() -> impl Iterator<Item = Kind> {
        KINDS.into_iter().filter(|kind| match kind {
            Kind::Text => cfg!(feature = "odt"),
            Kind::Spreadsheet => cfg!(feature = "ods"),
            Kind::Presentation => cfg!(feature = "odp"),
        })
    }

    fn reopen(kind: Kind, bytes: &[u8]) {
        match kind {
            #[cfg(feature = "odt")]
            Kind::Text => {
                let package = litchi_odt::Package::from_bytes(bytes).unwrap();
                let document = package.document().unwrap();
                assert!(document.paragraphs().unwrap().is_empty());
            },
            #[cfg(feature = "ods")]
            Kind::Spreadsheet => {
                let package = litchi_ods::Package::from_bytes(bytes).unwrap();
                package.workbook().unwrap();
            },
            #[cfg(feature = "odp")]
            Kind::Presentation => {
                let package = litchi_odp::Package::from_bytes(bytes).unwrap();
                assert_eq!(package.presentation().unwrap().slide_count().unwrap(), 0);
            },
            #[allow(
                unreachable_patterns,
                reason = "reached only when a package kind's feature is disabled"
            )]
            _ => {},
        }
    }

    #[test]
    fn empty_packages_reopen_with_their_leaf_crates() {
        let metadata = litchi_core::Metadata {
            title: Some("Empty & converted".to_owned()),
            ..litchi_core::Metadata::default()
        };
        for kind in kinds() {
            let bytes = write_empty(kind, &metadata, &Options::new()).unwrap();
            // The stored `mimetype` member comes first (ODF 1.3 part 2, 3.3).
            assert_eq!(&bytes[..4], b"PK\x03\x04");
            assert_eq!(&bytes[8..10], [0, 0], "{kind:?}: mimetype is stored");
            assert_eq!(&bytes[30..38], b"mimetype");
            assert_eq!(
                &bytes[38..38 + kind.mimetype().len()],
                kind.mimetype().as_bytes()
            );
            assert_eq!(
                crate::detect::detect(&bytes),
                Some(kind.format()),
                "{kind:?}"
            );
            reopen(kind, &bytes);
        }
    }

    #[test]
    fn the_output_ceiling_stops_the_package() {
        for kind in kinds() {
            let options = Options::new().limits(crate::Limits::new().max_output_bytes(100));
            let error = write_empty(kind, &litchi_core::Metadata::default(), &options).unwrap_err();
            assert!(
                matches!(
                    error,
                    Error::LimitExceeded {
                        limit: LimitKind::OutputBytes,
                        maximum: 100,
                        ..
                    }
                ),
                "{kind:?}: {error}"
            );
        }
    }

    #[test]
    fn malformed_xml_is_refused_as_a_write_error() {
        for kind in kinds() {
            let error = write(kind, &Options::new(), |package| {
                package.add_xml("content.xml", b"<office:document-content>")
            })
            .unwrap_err();
            assert!(
                matches!(error, Error::Write { format, .. } if format == kind.format()),
                "{kind:?}: {error}"
            );
        }
    }

    #[test]
    fn shells_close_every_element() {
        let content = content_xml(Kind::Text, "", "<style:style/>", "<text:p/>");
        assert!(content.contains("<office:font-face-decls/>"));
        assert!(
            content.contains("<office:automatic-styles><style:style/></office:automatic-styles>")
        );
        assert!(content.ends_with("<office:body><office:text><text:p/></office:text></office:body></office:document-content>"));
        let styles = StylesXml {
            master_styles: "<style:master-page/>".to_owned(),
            ..StylesXml::default()
        }
        .to_xml();
        assert!(styles.contains("<office:styles/>"));
        assert!(styles.ends_with("<office:master-styles><style:master-page/></office:master-styles></office:document-styles>"));
    }
}
