//! Projection needs one part from each distinct slide theme. PowerPoint
//! commonly repeats the same catalog and changes just the theme display name.
use super::{Error, Result, Theme, ThemeKind};
use litchi_ole_common::xml_attributes::BytesStartExt as _;
use litchi_opc::constants::content_type::{OFC_THEME, OFC_THEME_OVERRIDE};
use litchi_opc::{PackURI, phys_pkg::PhysPkgReader, pkgreader::PackageReader};
use quick_xml::events::Event;

pub(crate) struct Part {
    manifest: Vec<u8>,
    members: Vec<String>,
    name: PackURI,
    kind: ThemeKind,
    xml: Vec<u8>,
}

fn invalid(error: litchi_opc::OpcError) -> Error {
    Error::Corrupted(format!("theme package: {error}"))
}

impl Part {
    /// The declared content type of every member is unchanged if the whole
    /// manifest and member list match. Read the new part through the same
    /// bounded OPC reader even in that case.
    pub(crate) fn read(
        last: &mut Option<Self>,
        bytes: &[u8],
    ) -> Result<Option<(ThemeKind, Theme)>> {
        let archive =
            PhysPkgReader::new(bytes, litchi_opc::SourceLimits::default()).map_err(invalid)?;
        let manifest = archive.content_types_xml().map_err(invalid)?;
        let members = archive.member_names().map_err(invalid)?;
        if let Some(previous) = last
            && previous.manifest == manifest
            && previous.members == members
        {
            let xml = archive.blob_for(&previous.name).map_err(invalid)?;
            if previous.xml == xml || same_content(&previous.xml, &xml) {
                return Ok(None);
            }
            previous.xml = xml;
        } else {
            let package = PackageReader::from_phys_reader(&archive).map_err(invalid)?;
            let mut parts = package.iter_sparts().filter_map(|part| {
                let kind = match part.content_type.as_str() {
                    OFC_THEME => ThemeKind::Theme,
                    OFC_THEME_OVERRIDE => ThemeKind::ThemeOverride,
                    _ => return None,
                };
                Some((kind, part))
            });
            let Some((kind, part)) = parts.next().filter(|_| parts.next().is_none()) else {
                return Err(Error::Corrupted("expected one DrawingML theme part".into()));
            };
            *last = Some(Self {
                manifest,
                members,
                name: part.partname.clone(),
                kind,
                xml: part.blob().map_err(invalid)?.to_vec(),
            });
        }
        let current = last.as_ref().expect("resolved theme part");
        let (kind, theme) = super::read_part(&current.xml)?;
        if kind != current.kind {
            return Err(Error::Corrupted(
                "theme root does not match its content type".into(),
            ));
        }
        Ok(Some((kind, theme)))
    }
}

// The root's display name is not clrScheme/@name. Compare everything
// outside that one attribute value, including all namespace declarations.
fn same_content(a: &[u8], b: &[u8]) -> bool {
    fn split(xml: &[u8]) -> Option<(&[u8], &[u8])> {
        let mut reader = quick_xml::Reader::from_reader(xml);
        loop {
            match reader.read_event().ok()? {
                Event::Start(element) => {
                    for attr in element.checked_attributes() {
                        let attr = attr.ok()?;
                        if attr.key.as_ref() == b"name" {
                            let raw = attr.value.as_ref();
                            let start =
                                (raw.as_ptr() as usize).checked_sub(xml.as_ptr() as usize)?;
                            let at = start..start.checked_add(raw.len())?;
                            xml.get(at.clone())?;
                            return Some((&xml[..at.start], &xml[at.end..]));
                        }
                    }
                    return None;
                },
                Event::Decl(_) | Event::Text(_) => {},
                _ => return None,
            }
        }
    }
    split(a).is_some_and(|parts| Some(parts) == split(b))
}
