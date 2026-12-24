//! The headers a watermark needs: the first section gets the kinds it lacks,
//! and the headers made only for a watermark go with their references.
use super::super::stories;
use super::{Edit, invalid, placement};
use crate::Package;
use crate::document::{ElementPath, ElementStep, Result};
use crate::header_footer::Kind;
use crate::section::{Inventory, Ownership};
use litchi_core::Position;
use std::collections::BTreeSet;
use std::fmt::Write as _;
use std::sync::Arc;

/// The final section properties of a body that had none, added only to hold
/// the header references of a watermark. The unused `watermark` prefix tells
/// them from properties the document came with.
pub(in crate::document) fn implicit_section(word: &str) -> String {
    format!(
        r#"<w:sectPr xmlns:w="{word}" xmlns:watermark="{}"></w:sectPr>"#,
        super::shape::VML
    )
}

impl Edit<Package> {
    fn section_inventory(&self) -> Result<Inventory> {
        let snapshot = self.projected()?;
        let xml = snapshot.xml_bytes();
        let limits = self.package.semantic_limits().sections_value();
        Ok(Inventory::parse(xml, limits)?.bind_source_spans(xml, limits))
    }

    // Only the first section lacks a predecessor. Add missing kinds there,
    // leaving later inheritance and the title/even-page switches untouched.
    #[inline(never)]
    pub(super) fn add_watermark_headers(&mut self, strict: bool) -> Result<()> {
        let inventory = self.section_inventory()?;
        let first = inventory.sections().first().ok_or_else(invalid)?;
        let w = stories::word_namespace(strict);
        let r = stories::relationships_namespace(strict);
        let mut refs = String::new();
        for kind in [Kind::Primary, Kind::FirstPage, Kind::EvenPage] {
            if first.headers().iter().any(|found| found.kind == kind) {
                continue;
            }
            let (_, id) = self.stage_related_part(
                &format!("{r}/header"),
                ("", "header", ".xml"),
                false,
                litchi_opc::constants::content_type::WML_HEADER,
                placement::empty_header(strict).into_bytes(),
            )?;
            write!(
                refs,
                r#"<w:headerReference xmlns:w="{w}" xmlns:r="{r}" w:type="{}" r:id="{id}"/>"#,
                kind.to_xml()
            )
            .map_err(|_| invalid())?;
        }
        if refs.is_empty() {
            return Ok(());
        }
        if first.ownership() == Ownership::Implicit {
            let section = Arc::new(implicit_section(w).into_bytes());
            let tree = crate::part_scan::scan(&section, 1)?;
            let after = Arc::new(stories::insert_reference(&section, &tree, refs.as_bytes())?);
            let edit = self.inner_mut()?;
            edit.append_body_section(&section)?;
            edit.replace_body_section(&section, &after)?;
            return Ok(());
        }
        self.rewrite_section(&inventory, 0, &|section| {
            stories::insert_reference(
                section,
                &crate::part_scan::scan(section, 1)?,
                refs.as_bytes(),
            )
        })
    }

    /// Remove every reference to the headers `ids`, then the headers.
    #[inline(never)]
    pub(super) fn drop_watermark_headers(
        &mut self,
        ids: &BTreeSet<String>,
        strict: bool,
    ) -> Result<()> {
        loop {
            let inventory = self.section_inventory()?;
            let Some(index) = inventory.sections().iter().position(|section| {
                let mut headers = section.headers().iter();
                headers.any(|found| ids.contains(&found.relationship_id))
            }) else {
                break;
            };
            self.rewrite_section(&inventory, index, &|section| {
                let mut next = section.to_vec();
                for id in ids {
                    next = stories::without_references(&next, id)?;
                }
                Ok(next)
            })?;
        }
        let empty = implicit_section(stories::word_namespace(strict));
        let edit = self.inner_mut()?;
        if let Some((section, _)) = edit.body_section()?
            && section.as_slice() == empty.as_bytes()
        {
            edit.remove_watermark_section(&section)?;
        }
        self.drop_released_relationships(ids)
    }

    #[inline(never)]
    fn rewrite_section(
        &mut self,
        inventory: &Inventory,
        index: usize,
        change: &dyn Fn(&[u8]) -> Result<Vec<u8>>,
    ) -> Result<()> {
        let section = inventory.sections().get(index).ok_or_else(invalid)?;
        let (start, end) = inventory
            .source_span(section.position())
            .ok_or_else(invalid)?
            .range();
        let snapshot = self.projected()?;
        let before = snapshot.xml_bytes()[start..end].to_vec();
        let after = change(&before)?;
        if after == before {
            return Err(invalid());
        }
        if !matches!(section.ownership(), Ownership::Paragraph(_)) {
            self.inner_mut()?
                .replace_body_section(&Arc::new(before), &Arc::new(after))?;
            return Ok(());
        }
        let (position, offset) = (0..snapshot.paragraph_count())
            .map(Position::new)
            .find_map(|position| {
                let (at, len) = snapshot.paragraph_span(position)?;
                let at = at as usize;
                (at <= start && end <= at + len as usize).then_some((position, at))
            })
            .ok_or_else(invalid)?;
        let path = ElementPath::new([ElementStep::Paragraph(position)]);
        let edit = self.inner_mut()?;
        let paragraph = Arc::new(edit.element_xml(&path)?.to_vec());
        let next = crate::part_scan::splice(&paragraph, start - offset, end - offset, &after);
        edit.replace_element(&path, &paragraph, &Arc::new(next))?;
        Ok(())
    }
}
