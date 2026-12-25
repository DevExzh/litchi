//! The type of an existing `w:br` of a run.

use std::sync::Arc;

use litchi_core::Position;

use super::super::invalid;
use super::{Edit, ElementPath, Error, Refusal, Result, locate, not_found, refusal};
use crate::RunBreakType;
use crate::picture_spans::{attribute_named, with_attribute, without_attribute};

/// Whether a run holds a break that is not one of its own Word children. A
/// reader may count it among the breaks of the run. The content of Word
/// elements, such as a drawing with a text box, belongs to those.
fn has_inner_break(tree: &crate::part_scan::Tree, prefix: &[u8]) -> bool {
    let mut open = vec![0];
    while let Some(parent) = open.pop() {
        for index in tree.children(parent) {
            let element = &tree.elements[index];
            if *element.prefix == *prefix {
                if parent != 0 && element.is(b"br") {
                    return true;
                }
            } else if element.is(b"br") {
                return true;
            } else {
                open.push(index);
            }
        }
    }
    false
}

impl Edit {
    /// Give the break at `ordinal` among the breaks of the run at `run` the
    /// type `kind`, and return whether anything changed. Its other attributes
    /// stay as written.
    ///
    /// ```
    /// use litchi_core::Position;
    /// use litchi_docx::RunBreakType;
    /// use litchi_docx::document::{ElementPath, ElementStep, raw};
    ///
    /// let mut edit = raw::Tree::from_xml(
    ///     br#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:r><w:br/></w:r></w:p></w:body></w:document>"#
    ///         .to_vec(),
    ///     raw::Limits::default(),
    /// )?;
    /// let run = ElementPath::new([
    ///     ElementStep::Paragraph(Position::new(0)),
    ///     ElementStep::Run(Position::new(0)),
    /// ]);
    /// assert!(edit.set_break_type_at(&run, Position::new(0), RunBreakType::Page)?);
    /// assert!(!edit.set_break_type_at(&run, Position::new(0), RunBreakType::Page)?);
    /// assert!(String::from_utf8_lossy(&edit.to_bytes(raw::Limits::default())?)
    ///     .contains(r#"<w:br w:type="page"/>"#));
    /// # Ok::<(), Box<dyn std::error::Error>>(())
    /// ```
    ///
    /// # Errors
    ///
    /// Returns [`Refusal::RunNotFound`] for a missing run or break,
    /// [`Refusal::ComplexContent`] for a run that holds a break inside other
    /// markup, such as `mc:AlternateContent`, or a resource-limit error.
    pub fn set_break_type_at(
        &mut self,
        run: &ElementPath,
        ordinal: Position,
        kind: RunBreakType,
    ) -> Result<bool> {
        self.ensure_unmanaged("set_break_type_at")?;
        if run.steps().last().map(|step| step.local()) != Some(b"r".as_slice()) {
            return Err(not_found());
        }
        let located = locate(&self.projected, run.steps())?;
        let before = self.element_bytes(located)?;
        let tree = crate::part_scan::scan(&before, usize::MAX).map_err(Error::Document)?;
        let prefix = &tree.root().map_err(Error::Document)?.prefix;
        if has_inner_break(&tree, prefix) {
            return Err(refusal(Refusal::ComplexContent));
        }
        let element = tree
            .children(0)
            .map(|index| &tree.elements[index])
            .filter(|element| element.is(b"br") && element.prefix == *prefix)
            .nth(ordinal.get())
            .ok_or_else(|| refusal(Refusal::RunNotFound))?;
        let current = match element.attribute(b"type") {
            Some("page") => RunBreakType::Page,
            Some("column") => RunBreakType::Column,
            _ => RunBreakType::TextWrapping,
        };
        if current == kind {
            return Ok(false);
        }
        let range = element.start..element.tag_end;
        let tag = &before[range.clone()];
        let key = attribute_named(tag, "type").unwrap_or_else(|| {
            if prefix.is_empty() {
                "type".to_owned()
            } else {
                format!("{}:type", String::from_utf8_lossy(prefix))
            }
        });
        let tag = match kind {
            RunBreakType::Page => with_attribute(tag, &key, "page"),
            RunBreakType::Column => with_attribute(tag, &key, "column"),
            // Word states this type beside `w:clear` only.
            RunBreakType::TextWrapping if element.attribute(b"clear").is_some() => {
                with_attribute(tag, &key, "textWrapping")
            },
            RunBreakType::TextWrapping => without_attribute(tag, &key),
        }
        .ok_or_else(|| invalid("the break has an unreadable tag"))?;
        let mut after = before.as_ref().clone();
        after.splice(range, tag);
        self.replace_element(run, &before, &Arc::new(after))?;
        Ok(true)
    }
}
