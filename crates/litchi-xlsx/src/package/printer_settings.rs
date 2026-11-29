//! SpreadsheetML worksheet Printer Settings references and inert DEVMODE parts.

use crate::error::Result;
use crate::page_setup::parse_worksheet_page_setup_relationship_id;
use crate::part_edit::{Staged, family};
use litchi_core::xml::ReaderOrigin;
use litchi_opc::constants::content_type as ct;
use litchi_opc::{BlobPart, OpcPackage, PackURI, Part};
use quick_xml::events::Event;
use quick_xml::name::{Namespace, NamespaceResolver, QName, ResolveResult};
use quick_xml::reader::NsReader;

const SML: &str = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const STRICT_SML: &str = "http://purl.oclc.org/ooxml/spreadsheetml/main";
const REL: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const STRICT_REL: &str = "http://purl.oclc.org/ooxml/officeDocument/relationships";
pub(crate) const PRINTER_REL: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/printerSettings";
pub(crate) const STRICT_PRINTER_REL: &str =
    "http://purl.oclc.org/ooxml/officeDocument/relationships/printerSettings";
pub(crate) const PRINTER_CT: &str =
    "application/vnd.openxmlformats-officedocument.spreadsheetml.printerSettings";
const MAX_XML_BYTES: usize = 32 * 1024 * 1024;
pub(crate) const MAX_SETTINGS_BYTES: usize = 16 * 1024 * 1024;
const MAX_RELATIONSHIP_ID_BYTES: usize = 4096;
const MAX_DEPTH: usize = 256;

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum PrinterSettingsConformance {
    Transitional,
    Strict,
}

impl PrinterSettingsConformance {
    fn sml(self) -> &'static str {
        match self {
            Self::Transitional => SML,
            Self::Strict => STRICT_SML,
        }
    }
    fn rel(self) -> &'static str {
        match self {
            Self::Transitional => REL,
            Self::Strict => STRICT_REL,
        }
    }
    fn printer_rel(self) -> &'static str {
        match self {
            Self::Transitional => PRINTER_REL,
            Self::Strict => STRICT_PRINTER_REL,
        }
    }
}

#[derive(Debug, Clone, PartialEq, Eq)]
pub struct PrinterSettingsReference {
    pub relationship_id: String,
}

#[derive(Debug, Clone, PartialEq, Eq)]
pub struct PrinterSettingsResource {
    pub part_name: String,
    /// Complete DEVMODE structure, including driver-private bytes, retained inertly.
    pub data: Vec<u8>,
}

#[derive(Debug, Clone, PartialEq, Eq)]
pub struct PrinterSettings {
    pub reference: PrinterSettingsReference,
    pub resource: PrinterSettingsResource,
}

/// Parses the optional Printer Settings relationship reference from a worksheet.
pub fn parse_printer_settings_reference(xml: &[u8]) -> Result<Option<PrinterSettingsReference>> {
    if xml.len() > MAX_XML_BYTES {
        return Err(limit("worksheet XML bytes"));
    }
    let Some(id) = parse_worksheet_page_setup_relationship_id(xml)? else {
        return Ok(None);
    };
    validate_id(id.as_str())?;
    Ok(Some(PrinterSettingsReference {
        relationship_id: id.into_string(),
    }))
}

/// Deterministically writes a self-contained `pageSetup` reference fragment.
pub fn write_printer_settings_reference(
    reference: &PrinterSettingsReference,
    conformance: PrinterSettingsConformance,
) -> Result<Vec<u8>> {
    validate_id(&reference.relationship_id)?;
    let mut output = Vec::new();
    output.extend_from_slice(b"<x:pageSetup xmlns:x=\"");
    escape(&mut output, conformance.sml());
    output.extend_from_slice(b"\" xmlns:r=\"");
    escape(&mut output, conformance.rel());
    output.extend_from_slice(b"\" r:id=\"");
    escape(&mut output, &reference.relationship_id);
    output.extend_from_slice(b"\"/>");
    Ok(output)
}

/// Resolves and validates the Printer Settings part for one worksheet.
pub fn load_printer_settings(
    package: &OpcPackage,
    worksheet_name: &PackURI,
) -> Result<Option<PrinterSettings>> {
    if package
        .rels()
        .iter()
        .any(|relationship| is_printer_relationship(relationship.reltype()))
    {
        return Err(invalid(
            "package root cannot source a Printer Settings relationship",
        ));
    }
    let worksheet = package.get_part(worksheet_name)?;
    require_worksheet(worksheet)?;
    let reference = parse_printer_settings_reference(worksheet.blob())?;
    let mut relationships = worksheet
        .rels()
        .iter()
        .filter(|relationship| is_printer_relationship(relationship.reltype()));
    let relationship = relationships.next();
    if relationships.next().is_some() {
        return Err(invalid(
            "worksheet has multiple Printer Settings relationships",
        ));
    }
    match (reference, relationship) {
        (None, None) => Ok(None),
        (None, Some(_)) => Err(invalid(
            "worksheet has an unreferenced Printer Settings relationship",
        )),
        (Some(_), None) => Err(invalid(
            "pageSetup references a missing Printer Settings relationship",
        )),
        (Some(reference), Some(relationship)) => {
            if relationship.r_id() != reference.relationship_id {
                return Err(invalid(format!(
                    "pageSetup references '{}', but Printer Settings relationship is '{}'",
                    reference.relationship_id,
                    relationship.r_id()
                )));
            }
            if relationship.is_external() {
                return Err(invalid("Printer Settings relationship must be internal"));
            }
            let target = relationship.target_partname()?;
            validate_printer_settings_uri(&target)?;
            let part = package.get_part(&target)?;
            if part.content_type() != PRINTER_CT {
                return Err(invalid(format!(
                    "Printer Settings part '{target}' has invalid content type '{}'",
                    part.content_type()
                )));
            }
            if !part.rels().is_empty() {
                return Err(invalid(format!(
                    "Printer Settings part '{target}' has forbidden outbound relationships"
                )));
            }
            validate_settings_bytes(part.blob())?;
            Ok(Some(PrinterSettings {
                reference,
                resource: PrinterSettingsResource {
                    part_name: target.to_string(),
                    data: part.blob().to_vec(),
                },
            }))
        },
    }
}

/// Adds one inert Printer Settings part and its `pageSetup` reference to a worksheet.
pub(crate) fn store_printer_settings(
    package: &mut OpcPackage,
    worksheet_name: &PackURI,
    value: &PrinterSettings,
    conformance: PrinterSettingsConformance,
) -> Result<()> {
    validate_id(&value.reference.relationship_id)?;
    validate_settings_bytes(&value.resource.data)?;
    let resource_uri = PackURI::new(&value.resource.part_name).map_err(Error::Uri)?;
    validate_printer_settings_uri(&resource_uri)?;
    if load_printer_settings(package, worksheet_name)?.is_some() {
        return Err(invalid("worksheet already has Printer Settings"));
    }
    let worksheet = package.get_part(worksheet_name)?;
    require_worksheet(worksheet)?;
    if worksheet
        .rels()
        .get(&value.reference.relationship_id)
        .is_some()
    {
        return Err(invalid(format!(
            "worksheet relationship ID '{}' already exists",
            value.reference.relationship_id
        )));
    }
    // OPC part names conflict when they are ASCII-case-equivalent or when one
    // is a derived child of the other, not only when their spelling matches.
    // Preflight this before changing the worksheet so a rejected publication
    // leaves the package unchanged and retryable.
    package.validate_new_part_name(&resource_uri)?;
    let actual = worksheet_conformance(worksheet.blob())?;
    if actual != conformance {
        return Err(invalid(
            "requested conformance does not match worksheet namespace",
        ));
    }
    let updated = add_reference_to_worksheet(worksheet.blob(), &value.reference, conformance)?;
    let target = resource_uri.relative_ref(worksheet_name.base_uri());
    package.try_add_part(Box::new(BlobPart::new(
        resource_uri,
        PRINTER_CT.into(),
        value.resource.data.clone(),
    )))?;
    package.get_part_mut(worksheet_name)?.set_blob(updated);
    package
        .get_part_mut(worksheet_name)?
        .rels_mut()
        .add_relationship(
            conformance.printer_rel().into(),
            target,
            value.reference.relationship_id.clone(),
            false,
        );
    Ok(())
}

fn add_reference_to_worksheet(
    xml: &[u8],
    reference: &PrinterSettingsReference,
    conformance: PrinterSettingsConformance,
) -> Result<Vec<u8>> {
    let mut reader = NsReader::from_reader(xml);
    let origin = ReaderOrigin::of(xml);
    let later = [
        b"headerFooter".as_slice(),
        b"rowBreaks",
        b"colBreaks",
        b"customProperties",
        b"cellWatches",
        b"ignoredErrors",
        b"smartTags",
        b"drawing",
        b"legacyDrawing",
        b"legacyDrawingHF",
        b"picture",
        b"oleObjects",
        b"controls",
        b"webPublishItems",
        b"tableParts",
        b"extLst",
    ];
    let mut depth = 0usize;
    let mut root = false;
    let mut insert = None;
    let mut page_setup = None;
    loop {
        let start = origin
            .offset(reader.buffer_position())
            .ok_or_else(|| invalid("worksheet XML offset overflow"))?;
        let event = reader.read_event().map_err(xml_error)?.into_owned();
        let resolver = reader.resolver();
        let (namespace, event) = resolver.resolve_event(event);
        let end = origin
            .offset(reader.buffer_position())
            .ok_or_else(|| invalid("worksheet XML offset overflow"))?;
        match event {
            Event::Start(element) => {
                let core = exact(&namespace, conformance.sml());
                if depth == 0 {
                    if !core || element.local_name().as_ref() != b"worksheet" {
                        return Err(invalid(
                            "worksheet root does not match requested conformance",
                        ));
                    }
                    root = true;
                } else if depth == 1 && core && element.local_name().as_ref() == b"pageSetup" {
                    let prefix = relationship_attribute_prefix(resolver, conformance.rel())?;
                    if page_setup.replace((end - 1, false, prefix)).is_some() {
                        return Err(invalid("worksheet has multiple direct pageSetup elements"));
                    }
                } else if depth == 1 && core && later.contains(&element.local_name().as_ref()) {
                    insert.get_or_insert(start);
                }
                depth = depth
                    .checked_add(1)
                    .ok_or_else(|| limit("worksheet XML depth"))?;
                if depth > MAX_DEPTH {
                    return Err(limit("worksheet XML depth"));
                }
            },
            Event::Empty(element) => {
                let core = exact(&namespace, conformance.sml());
                if depth == 1 && core && element.local_name().as_ref() == b"pageSetup" {
                    let prefix = relationship_attribute_prefix(resolver, conformance.rel())?;
                    if page_setup.replace((end - 2, true, prefix)).is_some() {
                        return Err(invalid("worksheet has multiple direct pageSetup elements"));
                    }
                } else if depth == 1 && core && later.contains(&element.local_name().as_ref()) {
                    insert.get_or_insert(start);
                }
            },
            Event::End(element) => {
                if depth == 0 {
                    return Err(invalid("unexpected worksheet closing element"));
                }
                if depth == 1 && element.local_name().as_ref() == b"worksheet" {
                    insert.get_or_insert(start);
                }
                depth -= 1;
            },
            Event::DocType(_) | Event::PI(_) => {
                return Err(invalid("DTDs and processing instructions are rejected"));
            },
            Event::Eof => break,
            Event::Text(_)
            | Event::CData(_)
            | Event::Comment(_)
            | Event::Decl(_)
            | Event::GeneralRef(_) => {},
        }
    }
    if !root || depth != 0 {
        return Err(invalid("invalid worksheet XML"));
    }
    let mut addition = Vec::new();
    if let Some((position, empty, (prefix, declare))) = page_setup {
        if declare {
            addition.extend_from_slice(b" xmlns:");
            addition.extend_from_slice(&prefix);
            addition.extend_from_slice(b"=\"");
            escape(&mut addition, conformance.rel());
            addition.push(b'\"');
        }
        addition.push(b' ');
        addition.extend_from_slice(&prefix);
        addition.extend_from_slice(b":id=\"");
        escape(&mut addition, &reference.relationship_id);
        addition.push(b'\"');
        let length = xml
            .len()
            .checked_add(addition.len())
            .ok_or_else(|| limit("updated worksheet XML bytes"))?;
        if length > MAX_XML_BYTES {
            return Err(limit("updated worksheet XML bytes"));
        }
        let mut output = Vec::with_capacity(length);
        output.extend_from_slice(&xml[..position]);
        output.extend_from_slice(&addition);
        output.extend_from_slice(&xml[position..]);
        if empty && !output[position + addition.len()..].starts_with(b"/>") {
            return Err(invalid("invalid empty pageSetup serialization"));
        }
        return Ok(output);
    }
    let position = insert.ok_or_else(|| invalid("missing worksheet closing element"))?;
    addition = write_printer_settings_reference(reference, conformance)?;
    let length = xml
        .len()
        .checked_add(addition.len())
        .ok_or_else(|| limit("updated worksheet XML bytes"))?;
    if length > MAX_XML_BYTES {
        return Err(limit("updated worksheet XML bytes"));
    }
    let mut output = Vec::with_capacity(length);
    output.extend_from_slice(&xml[..position]);
    output.extend_from_slice(&addition);
    output.extend_from_slice(&xml[position..]);
    Ok(output)
}

/// Select an in-scope relationship prefix, or a deterministic fresh prefix.
///
/// Reusing a binding avoids duplicate `xmlns:r` attributes when the existing
/// `pageSetup` already declares the relationship namespace. If `r` is bound to
/// another namespace, a fresh `rN` prefix preserves that declaration.
fn relationship_attribute_prefix(
    resolver: &NamespaceResolver,
    relationship_namespace: &str,
) -> Result<(Vec<u8>, bool)> {
    let active_bindings = resolver.bindings().count();
    for index in 0..=active_bindings {
        let prefix = if index == 0 {
            b"r".to_vec()
        } else {
            format!("r{index}").into_bytes()
        };
        let mut qualified_name = Vec::with_capacity(prefix.len() + b":id".len());
        qualified_name.extend_from_slice(&prefix);
        qualified_name.extend_from_slice(b":id");
        match resolver.resolve_attribute(QName(&qualified_name)).0 {
            ResolveResult::Bound(Namespace(namespace))
                if namespace == relationship_namespace.as_bytes() =>
            {
                return Ok((prefix, false));
            },
            ResolveResult::Unknown(_) | ResolveResult::Unbound => {
                return Ok((prefix, true));
            },
            ResolveResult::Bound(_) => {},
        }
    }
    Err(limit("namespace prefixes"))
}

fn worksheet_conformance(xml: &[u8]) -> Result<PrinterSettingsConformance> {
    if xml.len() > MAX_XML_BYTES {
        return Err(limit("worksheet XML bytes"));
    }
    let mut reader = NsReader::from_reader(xml);
    loop {
        let (namespace, event) = reader.read_resolved_event().map_err(xml_error)?;
        match event {
            Event::Start(element) | Event::Empty(element)
                if element.local_name().as_ref() == b"worksheet" =>
            {
                return match namespace {
                    ResolveResult::Bound(Namespace(value)) if value == SML.as_bytes() => {
                        Ok(PrinterSettingsConformance::Transitional)
                    },
                    ResolveResult::Bound(Namespace(value)) if value == STRICT_SML.as_bytes() => {
                        Ok(PrinterSettingsConformance::Strict)
                    },
                    ResolveResult::Unbound
                    | ResolveResult::Bound(_)
                    | ResolveResult::Unknown(_) => Err(invalid("unsupported worksheet namespace")),
                };
            },
            Event::DocType(_) | Event::PI(_) => {
                return Err(invalid("DTDs and processing instructions are rejected"));
            },
            Event::Eof => return Err(invalid("missing worksheet root")),
            Event::Start(_)
            | Event::End(_)
            | Event::Empty(_)
            | Event::Text(_)
            | Event::CData(_)
            | Event::Comment(_)
            | Event::Decl(_)
            | Event::GeneralRef(_) => {},
        }
    }
}

fn require_worksheet(part: &dyn Part) -> Result<()> {
    if part.content_type() == ct::SML_WORKSHEET {
        Ok(())
    } else {
        Err(invalid(format!(
            "part '{}' is not a worksheet",
            part.partname()
        )))
    }
}
pub(crate) fn validate_settings_bytes(data: &[u8]) -> Result<()> {
    if data.is_empty() {
        Err(invalid("Printer Settings DEVMODE bytes cannot be empty"))
    } else if data.len() > MAX_SETTINGS_BYTES {
        Err(limit("DEVMODE bytes"))
    } else {
        Ok(())
    }
}
pub(crate) fn validate_printer_settings_uri(uri: &PackURI) -> Result<()> {
    let Some(name) = uri.as_str().strip_prefix("/xl/printerSettings/") else {
        return Err(invalid(format!(
            "Printer Settings part '{uri}' is outside /xl/printerSettings"
        )));
    };
    if name.is_empty() || name.contains('/') || !name.ends_with(".bin") {
        return Err(invalid(format!(
            "Printer Settings part '{uri}' must be a direct .bin child of /xl/printerSettings"
        )));
    }
    Ok(())
}
fn validate_id(id: &str) -> Result<()> {
    if id.len() > MAX_RELATIONSHIP_ID_BYTES {
        return Err(invalid("invalid Printer Settings relationship ID length"));
    }
    let mut bytes = id.bytes();
    let Some(first) = bytes.next() else {
        return Err(invalid("invalid Printer Settings relationship ID length"));
    };
    if !(first.is_ascii_alphabetic() || first == b'_')
        || !bytes.all(|byte| byte.is_ascii_alphanumeric() || matches!(byte, b'_' | b'-' | b'.'))
    {
        Err(invalid(format!(
            "invalid Printer Settings relationship ID '{id}'"
        )))
    } else {
        Ok(())
    }
}
pub(crate) fn is_printer_relationship(value: &str) -> bool {
    matches!(value, PRINTER_REL | STRICT_PRINTER_REL)
}
fn exact(namespace: &ResolveResult<'_>, value: &str) -> bool {
    matches!(namespace, ResolveResult::Bound(Namespace(namespace)) if { let bytes: &[u8] = namespace; bytes == value.as_bytes() })
}
fn escape(output: &mut Vec<u8>, value: &str) {
    for character in value.chars() {
        match character {
            '&' => output.extend_from_slice(b"&amp;"),
            '<' => output.extend_from_slice(b"&lt;"),
            '"' => output.extend_from_slice(b"&quot;"),
            '\t' => output.extend_from_slice(b"&#x9;"),
            '\n' => output.extend_from_slice(b"&#xA;"),
            '\r' => output.extend_from_slice(b"&#xD;"),
            _ => {
                let mut bytes = [0; 4];
                output.extend_from_slice(character.encode_utf8(&mut bytes).as_bytes());
            },
        }
    }
}
fn xml_error(error: impl std::fmt::Display) -> Error {
    Error::Invalid(error.to_string())
}
fn invalid(message: impl Into<String>) -> Error {
    Error::Invalid(message.into())
}
fn limit(name: &str) -> Error {
    invalid(format!("worksheet Printer Settings {name} limit exceeded"))
}

family!("Printer Settings");

pub use crate::opc::LimitKind;

/// A staged Printer Settings edit of one worksheet of a [`crate::Package`].
/// Dropping it discards it.
///
/// The DEVMODE payload stays inert: it is stored, never interpreted.
#[derive(Debug, Clone)]
pub struct Edit {
    staged: Staged,
    worksheet: PackURI,
}

impl crate::Package {
    /// Start a Printer Settings edit of one worksheet.
    ///
    /// # Errors
    ///
    /// Returns the encryption-policy error for a package whose mutations are
    /// refused, a `NotFound` refusal for a selector that matches no sheet,
    /// and [`Error::NotWorksheet`] for a chart or dialog sheet.
    pub fn edit_printer_settings<'a>(
        &self,
        sheet: impl Into<crate::workbook::Selector<'a>>,
    ) -> Result<Edit> {
        let staged = Staged::new(self, "edit_printer_settings")?;
        let worksheet = self.worksheet_part(sheet, "edit_printer_settings")?;
        Ok(Edit { staged, worksheet })
    }

    /// Apply a Printer Settings patch to a new package; this one is
    /// unchanged. An empty patch returns this package.
    ///
    /// # Errors
    ///
    /// Returns [`Error::PatchConflict`] when this package is not the patch's
    /// before state and [`Error::Signed`] for a changed patch of a signed
    /// workbook.
    pub fn apply_printer_settings(&self, patch: &Patch) -> Result<Commit> {
        Ok(Commit::new((
            patch.0.apply(self, "apply_printer_settings")?,
            patch.0.clone(),
        )))
    }
}

impl Edit {
    /// The staged Printer Settings of the worksheet, when present.
    ///
    /// # Errors
    ///
    /// Returns the validation errors of the worksheet's Printer Settings.
    pub fn printer_settings(&self) -> Result<Option<PrinterSettings>> {
        load_printer_settings(self.staged.opc(), &self.worksheet)
    }

    /// Add one inert Printer Settings part and its `pageSetup` reference to
    /// a worksheet that has none.
    ///
    /// # Errors
    ///
    /// Returns the validation errors and [`Error::Signed`] for a signed
    /// package.
    pub fn set(
        &mut self,
        value: &PrinterSettings,
        conformance: PrinterSettingsConformance,
    ) -> Result<()> {
        let worksheet = self.worksheet.clone();
        self.staged.update(|candidate| {
            crate::signature_policy::ensure_unsigned(candidate)?;
            store_printer_settings(candidate, &worksheet, value, conformance)
        })
    }

    /// Discard every staged change.
    pub fn reset(&mut self) {
        self.staged.reset();
    }

    /// Publish the staged graph to a new package. An unchanged edit returns
    /// the source package.
    ///
    /// # Errors
    ///
    /// Returns [`Error::Signed`] for a changed signed package and the
    /// workbook validation errors of the staged package.
    pub fn commit(self) -> Result<Commit> {
        Ok(Commit::new(self.staged.commit()?))
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    fn root() -> std::path::PathBuf {
        std::path::Path::new(env!("CARGO_MANIFEST_DIR")).join("../..")
    }
    fn package(conformance: PrinterSettingsConformance, page_setup: &str) -> (OpcPackage, PackURI) {
        let mut package = OpcPackage::new();
        let uri = PackURI::new("/xl/worksheets/sheet1.xml").unwrap();
        package.add_part(Box::new(BlobPart::new(uri.clone(), ct::SML_WORKSHEET.into(), format!("<x:worksheet xmlns:x=\"{}\"><x:sheetData/>{page_setup}<x:headerFooter/></x:worksheet>", conformance.sml()).into_bytes())));
        (package, uri)
    }
    fn value() -> PrinterSettings {
        PrinterSettings {
            reference: PrinterSettingsReference {
                relationship_id: "rIdPrinter".into(),
            },
            resource: PrinterSettingsResource {
                part_name: "/xl/printerSettings/printerSettings1.bin".into(),
                data: vec![0x44, 0x45, 0x56, 0x4d, 0x4f, 0x44, 0x45],
            },
        }
    }

    #[test]
    fn strict_reference_round_trip_and_mce_fallback() {
        let reference = PrinterSettingsReference {
            relationship_id: "rId9".into(),
        };
        let fragment =
            write_printer_settings_reference(&reference, PrinterSettingsConformance::Strict)
                .unwrap();
        let xml = [
            format!("<x:worksheet xmlns:x=\"{STRICT_SML}\">").as_bytes(),
            fragment.as_slice(),
            b"</x:worksheet>",
        ]
        .concat();
        assert_eq!(
            parse_printer_settings_reference(&xml).unwrap().unwrap(),
            reference
        );
        let mce = format!(
            r#"<x:worksheet xmlns:x="{SML}" xmlns:r="{REL}" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:f="urn:future"><mc:AlternateContent><mc:Choice Requires="f"><x:pageSetup r:id="future"/></mc:Choice><mc:Fallback><x:pageSetup r:id="fallback"/></mc:Fallback></mc:AlternateContent></x:worksheet>"#
        );
        assert_eq!(
            parse_printer_settings_reference(mce.as_bytes())
                .unwrap()
                .unwrap()
                .relationship_id,
            "fallback"
        );
    }

    #[test]
    fn loads_poi_and_libreoffice_reference_packages() {
        let poi = OpcPackage::open(
            root().join("test-data/poi/test-data/spreadsheet/sample.xlsx"),
            litchi_opc::SourceLimits::default(),
        )
        .unwrap();
        let settings =
            load_printer_settings(&poi, &PackURI::new("/xl/worksheets/sheet1.xml").unwrap())
                .unwrap()
                .unwrap();
        assert_eq!(settings.reference.relationship_id, "rId1");
        assert_eq!(settings.resource.data.len(), 2452);
        let libreoffice = OpcPackage::open(
            root().join(
                "test-data/libreoffice-core/sc/qa/unit/data/xlsx/tdf136721_letter_sized_paper.xlsx",
            ),
            litchi_opc::SourceLimits::default(),
        )
        .unwrap();
        let settings = load_printer_settings(
            &libreoffice,
            &PackURI::new("/xl/worksheets/sheet1.xml").unwrap(),
        )
        .unwrap()
        .unwrap();
        assert_eq!(settings.reference.relationship_id, "rId1");
        assert!(!settings.resource.data.is_empty());
    }

    #[test]
    fn strict_package_writer_preserves_page_setup_and_schema_order() {
        let (mut package, uri) = package(
            PrinterSettingsConformance::Strict,
            "<x:pageSetup orientation=\"landscape\"/>",
        );
        let expected = value();
        store_printer_settings(
            &mut package,
            &uri,
            &expected,
            PrinterSettingsConformance::Strict,
        )
        .unwrap();
        assert_eq!(
            load_printer_settings(&package, &uri).unwrap().unwrap(),
            expected
        );
        let xml = package.get_part(&uri).unwrap().blob();
        let text = std::str::from_utf8(xml).unwrap();
        assert!(text.contains("orientation=\"landscape\""));
        assert!(text.contains("r:id=\"rIdPrinter\""));
        assert!(text.find("pageSetup").unwrap() < text.find("headerFooter").unwrap());
    }

    #[test]
    fn package_route_stores_printer_settings_and_replays_its_patch() {
        let (mut package, uri) = package(
            PrinterSettingsConformance::Transitional,
            "<x:pageSetup orientation=\"landscape\"/>",
        );
        crate::record::adopt_worksheet(&mut package, &uri, false);
        let source = crate::Package::from_opc(package).unwrap();
        let mut edit = source.edit_printer_settings(0_usize).unwrap();
        assert!(edit.printer_settings().unwrap().is_none());
        edit.set(&value(), PrinterSettingsConformance::Transitional)
            .unwrap();
        assert_eq!(edit.printer_settings().unwrap(), Some(value()));
        let commit = edit.commit().unwrap();
        assert!(commit.diagnostics().changed());
        let after = commit.package();
        assert_eq!(
            load_printer_settings(after.opc(), &uri).unwrap(),
            Some(value())
        );
        let replayed = source.apply_printer_settings(commit.patch()).unwrap();
        assert_eq!(
            replayed.package().to_bytes().unwrap(),
            after.to_bytes().unwrap()
        );
        let restored = after
            .apply_printer_settings(&commit.patch().inverse())
            .unwrap();
        assert!(
            load_printer_settings(restored.package().opc(), &uri)
                .unwrap()
                .is_none()
        );
    }

    #[test]
    fn package_writer_inserts_missing_page_setup_deterministically() {
        let (mut package, uri) = package(PrinterSettingsConformance::Transitional, "");
        store_printer_settings(
            &mut package,
            &uri,
            &value(),
            PrinterSettingsConformance::Transitional,
        )
        .unwrap();
        let xml = std::str::from_utf8(package.get_part(&uri).unwrap().blob()).unwrap();
        assert!(xml.find("pageSetup").unwrap() < xml.find("headerFooter").unwrap());
    }

    #[test]
    fn rejects_case_equivalent_part_without_mutating_for_retry() {
        let (mut package, uri) = package(PrinterSettingsConformance::Transitional, "");
        let equivalent = PackURI::new("/XL/printerSettings/printerSettings1.bin").unwrap();
        package.add_part(Box::new(BlobPart::new(
            equivalent.clone(),
            PRINTER_CT.into(),
            vec![0x01],
        )));
        let original_xml = package.get_part(&uri).unwrap().blob().to_vec();
        let original_part_count = package.part_count();

        let error = store_printer_settings(
            &mut package,
            &uri,
            &value(),
            PrinterSettingsConformance::Transitional,
        )
        .unwrap_err();
        assert!(matches!(
            error,
            Error::Package(litchi_opc::error::OpcError::EquivalentPartNames { .. })
        ));
        assert_eq!(package.part_count(), original_part_count);
        assert_eq!(package.get_part(&uri).unwrap().blob(), original_xml);
        assert!(load_printer_settings(&package, &uri).unwrap().is_none());
        assert_eq!(package.get_part(&equivalent).unwrap().blob(), &[0x01]);

        assert!(package.remove_part(&equivalent));
        store_printer_settings(
            &mut package,
            &uri,
            &value(),
            PrinterSettingsConformance::Transitional,
        )
        .unwrap();
        assert!(load_printer_settings(&package, &uri).unwrap().is_some());
    }

    #[test]
    fn package_writer_reuses_or_avoids_existing_relationship_prefixes() {
        let existing = format!(r#"<x:pageSetup xmlns:r="{REL}" orientation="portrait"/>"#);
        let (mut existing_package, uri) =
            package(PrinterSettingsConformance::Transitional, &existing);
        store_printer_settings(
            &mut existing_package,
            &uri,
            &value(),
            PrinterSettingsConformance::Transitional,
        )
        .unwrap();
        let xml = std::str::from_utf8(existing_package.get_part(&uri).unwrap().blob()).unwrap();
        assert_eq!(xml.matches(&format!(r#"xmlns:r="{REL}""#)).count(), 1);
        assert!(xml.contains(r#" r:id="rIdPrinter""#));
        assert_eq!(
            parse_printer_settings_reference(xml.as_bytes())
                .unwrap()
                .unwrap()
                .relationship_id,
            "rIdPrinter"
        );

        let conflicting =
            r#"<x:pageSetup xmlns:r="urn:vendor" orientation="portrait"> </x:pageSetup>"#;
        let (mut package, uri) = package(PrinterSettingsConformance::Transitional, conflicting);
        store_printer_settings(
            &mut package,
            &uri,
            &value(),
            PrinterSettingsConformance::Transitional,
        )
        .unwrap();
        let xml = std::str::from_utf8(package.get_part(&uri).unwrap().blob()).unwrap();
        assert!(xml.contains(r#"xmlns:r="urn:vendor""#));
        assert!(xml.contains(&format!(r#"xmlns:r1="{REL}" r1:id="rIdPrinter""#)));
        assert_eq!(
            parse_printer_settings_reference(xml.as_bytes())
                .unwrap()
                .unwrap()
                .relationship_id,
            "rIdPrinter"
        );
    }

    #[test]
    fn rejects_malformed_references_caps_and_graphs() {
        for xml in [
            format!(
                r#"<worksheet xmlns="{SML}" xmlns:r="{REL}"><pageSetup r:id="9bad"/></worksheet>"#
            ),
            format!(r#"<worksheet xmlns="{SML}"><pageSetup><x/></pageSetup></worksheet>"#),
            format!(r#"<!DOCTYPE x><worksheet xmlns="{SML}"/>"#),
        ] {
            assert!(
                parse_printer_settings_reference(xml.as_bytes()).is_err(),
                "{xml}"
            );
        }
        assert!(parse_printer_settings_reference(&vec![b' '; MAX_XML_BYTES + 1]).is_err());
        let (mut external, uri) = package(
            PrinterSettingsConformance::Transitional,
            &format!("<x:pageSetup xmlns:r=\"{REL}\" r:id=\"rId1\"/>"),
        );
        external
            .get_part_mut(&uri)
            .unwrap()
            .rels_mut()
            .add_relationship(
                PRINTER_REL.into(),
                "https://invalid.example/settings".into(),
                "rId1".into(),
                true,
            );
        assert!(load_printer_settings(&external, &uri).is_err());
        let (mut outbound, uri) = package(PrinterSettingsConformance::Transitional, "");
        store_printer_settings(
            &mut outbound,
            &uri,
            &value(),
            PrinterSettingsConformance::Transitional,
        )
        .unwrap();
        outbound
            .get_part_mut(&PackURI::new("/xl/printerSettings/printerSettings1.bin").unwrap())
            .unwrap()
            .rels_mut()
            .add_relationship("urn:forbidden".into(), "x".into(), "rId1".into(), false);
        assert!(load_printer_settings(&outbound, &uri).is_err());
        let mut too_large = value();
        too_large.resource.data = vec![0; MAX_SETTINGS_BYTES + 1];
        let (mut package, uri) = package(PrinterSettingsConformance::Transitional, "");
        assert!(
            store_printer_settings(
                &mut package,
                &uri,
                &too_large,
                PrinterSettingsConformance::Transitional
            )
            .is_err()
        );
    }
}
