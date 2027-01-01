//! PowerPoint represents a custom layout either as a content layout on
//! the original master or as a separate composite master of the same design.
use super::{Error, Geometry, P, RecordType as T, Result, refuse, wire};
use crate::slide_order::{blank::find_nested, objects, read_payload_u32, visit_raw_records_mut};
use crate::text_interaction::TextType;

const COMPOSITE: u16 = T::RoundTripCompositeMasterId12Atom as u16;
const CONTENT: u16 = T::RoundTripContentMasterId12Atom as u16;
const ORIGINAL: u16 = T::RoundTripOriginalMainMasterId12Atom as u16;

fn unresolved() -> Error {
    refuse(
        "the destination has no unique matching PowerPoint layout. Choose another master or repair the layouts in PowerPoint",
    )
}

fn field(record: &[u8], kind: u16) -> Result<Option<&[u8]>> {
    let atom = find_nested(record, &[kind]).map_err(|_| unresolved())?;
    if let Some(atom) = atom
        && (wire::record_version(atom)? != 0
            || atom.len() != if kind == CONTENT { 16 } else { 12 }
            || kind != CONTENT && wire::record_instance(atom)? != 0)
    {
        return Err(unresolved());
    }
    Ok(atom)
}

pub(super) fn retarget(page: &mut Vec<u8>, master: &[u8], layout: Option<Geometry>) -> Result<()> {
    let content = field(page, CONTENT)?;
    let composite = field(page, COMPOSITE)?;
    let target = field(master, COMPOSITE)?;
    // A composite takes precedence in PowerPoint. Keep the content reference
    // (including its instance and reserved bits) so returning to the original
    // master can restore even a custom layout on a nominally Blank slide.
    if let Some(target) = target {
        if let Some(geometry) = layout {
            layout_instance(master, geometry)?;
        }
        if let Some(existing) = composite {
            let at = existing.as_ptr() as usize - page.as_ptr() as usize;
            page[at..at + target.len()].copy_from_slice(target);
        } else {
            let at = content.map_or(page.len(), |c| c.as_ptr() as usize - page.as_ptr() as usize);
            page.extend_from_slice(target);
            page[at..].rotate_right(target.len());
            let len = u32::try_from(page.len() - 8).map_err(|_| unresolved())?;
            page[4..8].copy_from_slice(&len.to_le_bytes());
        }
        return Ok(());
    }
    if composite.is_none() && content.is_none() {
        return Ok(());
    }
    let original = field(master, ORIGINAL)?.ok_or_else(unresolved)?;
    let id = read_payload_u32(original, 8)?;
    let replacement = if let (Some(content), None) = (content, layout) {
        let instance = u16::from_le_bytes([content[12], content[13]]);
        if id != read_payload_u32(content, 8)? || !has_layout(master, instance)? {
            return Err(unresolved());
        }
        None
    } else {
        // PowerPoint saves a slide originally on a composite without a
        // content reference. Use Title and Content unless a layout was
        // specified. An explicit geometry supersedes a dormant binding.
        let instance = layout_instance(master, layout.unwrap_or(Geometry::TitleBody))?;
        let mut data = id.to_le_bytes().to_vec();
        data.extend(u32::from(instance).to_le_bytes());
        Some(wire::encode(CONTENT, 0, 0, &data)?)
    };
    if let Some(changed) = objects::filter(page, &mut |child| {
        Ok(match wire::record_type(child)? {
            COMPOSITE if content.is_some() => Some(Vec::new()),
            COMPOSITE | CONTENT => replacement.clone(),
            _ => None,
        })
    })? {
        *page = changed;
    }
    Ok(())
}

fn has_layout(master: &[u8], instance: u16) -> Result<bool> {
    let mut found = false;
    for child in wire::children(master)? {
        let child = child?;
        if wire::record_type(child)? == T::RoundTripContentMasterInfo12Atom as u16
            && wire::record_instance(child)? == instance
        {
            if found {
                return Err(unresolved());
            }
            found = true;
        }
    }
    Ok(found)
}

fn layout_instance(master: &[u8], layout: Geometry) -> Result<u16> {
    let kind: &[u8] = match layout {
        Geometry::TitleSlide => b"title",
        Geometry::TitleBody => b"obj",
        Geometry::TitleOnly => b"titleOnly",
        Geometry::TwoColumns => b"twoObj",
        Geometry::Blank => b"blank",
        Geometry::VerticalTitleBody => b"vertTitleAndTx",
        _ => return Err(unresolved()),
    };
    let mut instance = None;
    for record in wire::children(master)? {
        let record = record?;
        if wire::record_type(record)? != T::RoundTripContentMasterInfo12Atom as u16 {
            continue;
        }
        let package = litchi_opc::OpcPackage::from_bytes(
            wire::payload(record)?,
            litchi_opc::SourceLimits::default(),
        )
        .map_err(|_| unresolved())?;
        for part in package.try_iter_parts() {
            let part = part.map_err(|_| unresolved())?;
            if part.content_type() == litchi_opc::constants::content_type::PML_SLIDE_LAYOUT
                && layout_matches(part.blob(), kind).map_err(|_| unresolved())?
                && instance.replace(wire::record_instance(record)?).is_some()
            {
                return Err(unresolved());
            }
        }
    }
    let instance = instance.ok_or_else(unresolved)?;
    if !has_layout(master, instance)? {
        return Err(unresolved());
    }
    Ok(instance)
}

fn layout_matches(data: &[u8], kind: &[u8]) -> std::result::Result<bool, String> {
    use crate::slide_round_trip::{PRESENTATIONML_NAMESPACE, validate_xml_with, xml_name};
    let mut found = false;
    validate_xml_with(data, |ns, element, depth, _| {
        if depth == 0 && xml_name(ns, element, PRESENTATIONML_NAMESPACE, b"sldLayout") {
            found = element
                .try_get_attribute("type")
                .map_err(|e| e.to_string())?
                .is_some_and(|attr| attr.value.as_ref() == kind);
        }
        Ok(())
    })?;
    Ok(found)
}

pub(super) fn role(from: Geometry, to: Geometry, kind: P) -> P {
    use Geometry::{TitleBody, TitleSlide};
    match (from, to, kind) {
        (TitleBody, TitleSlide, P::Title) => P::CenterTitle,
        (TitleBody, TitleSlide, P::Body) => P::SubTitle,
        (TitleSlide, TitleBody, P::CenterTitle) => P::Title,
        (TitleSlide, TitleBody, P::SubTitle) => P::Body,
        _ => kind,
    }
}

// A placeholder owns either a local text header or an explicit reference
// into its slide's outline. Keep the header in step with its new text style.
#[derive(Default)]
pub(super) struct Roles([Option<(TextType, TextType)>; 8]);

fn text_type(kind: P) -> TextType {
    match kind {
        P::Body => TextType::Body,
        P::SubTitle => TextType::CenterBody,
        _ => super::outline::title_role(kind),
    }
}

impl Roles {
    pub(super) fn change(
        &mut self,
        shape: &super::DrawingShape<'_>,
        page: &mut [u8],
        from: P,
        to: P,
    ) -> Result<()> {
        let roles = (text_type(from), text_type(to));
        if let Some(reference) = find_nested(shape.bytes, &[0xf00d, T::OutlineTextRefAtom as u16])?
        {
            let slot = self
                .0
                .get_mut(read_payload_u32(reference, 8)? as usize)
                .ok_or_else(unresolved)?;
            if slot.replace(roles).is_some() {
                return Err(unresolved());
            }
        } else if let Some(header) = find_nested(shape.bytes, &[0xf00d, T::TextHeaderAtom as u16])?
        {
            let at = shape.offset + (header.as_ptr() as usize - shape.bytes.as_ptr() as usize);
            retype(&mut page[at + 8..at + header.len()], roles)?;
        }
        Ok(())
    }

    pub(super) fn apply(mut self, doc: Option<&[u8]>, persist: u32) -> Result<Option<Vec<u8>>> {
        if self.0.iter().all(Option::is_none) {
            return Ok(None);
        }
        let mut doc = doc.ok_or_else(unresolved)?.to_vec();
        visit_raw_records_mut(&mut doc[8..], "document", |_, i, ty, list| {
            if i != 0 || ty != T::SlideListWithText as u16 {
                return Ok(());
            }
            let mut active = false;
            let mut index = 0;
            visit_raw_records_mut(list, "slide outline", |_, instance, ty, data| {
                if ty == T::SlidePersistAtom as u16 {
                    active = read_payload_u32(data, 0)? == persist;
                } else if active && ty == T::TextHeaderAtom as u16 {
                    if usize::from(instance) != index {
                        return Err(unresolved());
                    }
                    if let Some(pair) = self.0.get_mut(index).and_then(Option::take) {
                        retype(data, pair)?;
                    }
                    index += 1;
                }
                Ok(())
            })
        })?;
        if self.0.iter().any(Option::is_some) {
            return Err(unresolved());
        }
        Ok(Some(doc))
    }
}

fn retype(data: &mut [u8], (from, to): (TextType, TextType)) -> Result<()> {
    if data != from.value().to_le_bytes() {
        return Err(unresolved());
    }
    data.copy_from_slice(&to.value().to_le_bytes());
    Ok(())
}
