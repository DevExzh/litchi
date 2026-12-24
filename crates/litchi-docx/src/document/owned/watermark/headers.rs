//! The headers a watermark needs: the first section gets the kinds it lacks,
//! and the headers made only for a watermark go with their references.
use super::super::stories;
use super::{Edit, invalid, placement};
use crate::Package;
use crate::document::{ElementPath, ElementStep, Result};
use crate::header_footer::Kind;
use crate::section::{Descriptor, Inventory, Ownership};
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
        let mut refs = String::new();
        for kind in [Kind::Primary, Kind::FirstPage, Kind::EvenPage] {
            if !first.headers().iter().any(|found| found.kind == kind) {
                self.add_watermark_header(kind, strict, &mut refs)?;
            }
        }
        if refs.is_empty() {
            return Ok(());
        }
        if first.ownership() == Ownership::Implicit {
            let word = stories::word_namespace(strict);
            let section = Arc::new(implicit_section(word).into_bytes());
            self.inner_mut()?.append_body_section(&section)?;
        }
        self.rewrite_section(&|_| true, &|section| {
            stories::insert_reference(
                section,
                &crate::part_scan::scan(section, 1)?,
                refs.as_bytes(),
            )
        })?;
        Ok(())
    }

    /// Stage an empty header and add its reference to `refs`.
    #[inline(never)]
    fn add_watermark_header(&mut self, kind: Kind, strict: bool, refs: &mut String) -> Result<()> {
        let w = stories::word_namespace(strict);
        let r = stories::relationships_namespace(strict);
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
        .map_err(|_| invalid())
    }

    /// Remove every reference to the headers `ids`, then the headers.
    #[inline(never)]
    pub(super) fn drop_watermark_headers(
        &mut self,
        ids: &BTreeSet<String>,
        strict: bool,
    ) -> Result<()> {
        let refers = |section: &Descriptor| {
            let mut headers = section.headers().iter();
            headers.any(|found| ids.contains(&found.relationship_id))
        };
        while self.rewrite_section(&refers, &|section| {
            let mut next = section.to_vec();
            for id in ids {
                next = stories::without_references(&next, id)?;
            }
            Ok(next)
        })? {}
        let empty = implicit_section(stories::word_namespace(strict));
        let edit = self.inner_mut()?;
        if let Some((section, _)) = edit.body_section()?
            && section.as_slice() == empty.as_bytes()
        {
            edit.remove_watermark_section(&section)?;
        }
        self.drop_released_relationships(ids)
    }

    /// Change the first section `wanted` accepts; false when there is none.
    #[inline(never)]
    fn rewrite_section(
        &mut self,
        wanted: &dyn Fn(&Descriptor) -> bool,
        change: &dyn Fn(&[u8]) -> Result<Vec<u8>>,
    ) -> Result<bool> {
        let inventory = self.section_inventory()?;
        let Some(section) = inventory.sections().iter().find(|s| wanted(s)) else {
            return Ok(false);
        };
        let (start, end) = inventory
            .source_span(section.position())
            .ok_or_else(invalid)?
            .range();
        let (step, offset) = if matches!(section.ownership(), Ownership::Paragraph(_)) {
            let snapshot = self.projected()?;
            (0..snapshot.paragraph_count())
                .map(Position::new)
                .find_map(|position| {
                    let (at, len) = snapshot.paragraph_span(position)?;
                    let at = at as usize;
                    (at <= start && end <= at + len as usize)
                        .then_some((ElementStep::Paragraph(position), at))
                })
                .ok_or_else(invalid)?
        } else {
            (ElementStep::SectionProperties(Position::new(0)), start)
        };
        let path = ElementPath::new([step]);
        let edit = self.inner_mut()?;
        let before = Arc::new(edit.element_xml(&path)?.to_vec());
        let (from, to) = (start - offset, end - offset);
        let old = before.get(from..to).ok_or_else(invalid)?;
        let new = change(old)?;
        if new == old {
            return Err(invalid());
        }
        let after = Arc::new(crate::part_scan::splice(&before, from, to, &new));
        edit.replace_element(&path, &before, &after)?;
        Ok(true)
    }
}
