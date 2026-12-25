//! The styles of Word that new notes and comments refer to.
//!
//! Word ignores a reference to a style the document does not define, so a
//! note mark would sit on the line like ordinary text. Word itself adds these
//! styles with the first note or comment.

use super::super::Result;
use super::Edit;
use crate::Package;
use crate::paragraph::{LineSpacingRule, ParagraphSpacing};
use crate::properties::{self, HalfPoints, VerticalAlign};
use crate::styles::Type;
use crate::styles::catalog::{Catalog, Flag, NewStyle, StyleChange};

/// A style by its identifier and the name Word knows it by.
#[derive(Clone, Copy)]
pub(super) struct Known {
    id: &'static str,
    name: &'static str,
    kind: Type,
    /// Half-points; zero for a superscript mark.
    size: u16,
}

pub(super) static FOOTNOTE: [Known; 2] = [
    known("FootnoteText", "footnote text", Type::Paragraph, 20),
    known(
        "FootnoteReference",
        "footnote reference",
        Type::Character,
        0,
    ),
];
pub(super) static ENDNOTE: [Known; 2] = [
    known("EndnoteText", "endnote text", Type::Paragraph, 20),
    known("EndnoteReference", "endnote reference", Type::Character, 0),
];
pub(super) static COMMENT: [Known; 2] = [
    known("CommentText", "annotation text", Type::Paragraph, 20),
    known(
        "CommentReference",
        "annotation reference",
        Type::Character,
        16,
    ),
];

const fn known(id: &'static str, name: &'static str, kind: Type, size: u16) -> Known {
    Known {
        id,
        name,
        kind,
        size,
    }
}

impl Edit<Package> {
    /// Add those of `styles` that the document lacks and return the
    /// identifiers to refer to: Word finds its styles by name, and localized
    /// documents use other identifiers.
    pub(super) fn known_styles(&mut self, styles: &[Known; 2]) -> Result<[String; 2]> {
        let mut ids = styles.map(|style| style.id.to_owned());
        let payload = self.styles_payload()?;
        if let Some(xml) = payload.as_ref().and_then(|v| std::str::from_utf8(v).ok())
            && styles
                .iter()
                .all(|style| xml.contains(&format!("styleId=\"{}\"", style.id)))
        {
            return Ok(ids);
        }
        for (style, id) in styles.iter().zip(&mut ids) {
            let new = match self.style_catalog() {
                Ok(Some(catalog)) => {
                    if catalog.get(style.id).is_some() {
                        continue;
                    }
                    let same = catalog.entries().iter().find(|entry| {
                        entry.kind() == Some(style.kind)
                            && entry
                                .name()
                                .is_some_and(|name| name.eq_ignore_ascii_case(style.name))
                    });
                    if let Some(entry) = same {
                        entry.id().clone_into(id);
                        continue;
                    }
                    style.definition(Some(&catalog))
                },
                Ok(None) => style.definition(None),
                // The note or comment itself does not need this part.
                Err(_) => return Ok(ids),
            };
            self.add_style(&new)?;
        }
        Ok(ids)
    }
}

impl Known {
    fn definition(self, catalog: Option<&Catalog>) -> NewStyle {
        let base = catalog.and_then(|catalog| {
            catalog
                .entries()
                .iter()
                .find(|entry| entry.is_default() && entry.kind() == Some(self.kind))
                .map(|entry| entry.id().to_owned())
        });
        let mut run = properties::Run::default();
        if self.size == 0 {
            run.vertical_align = Some(VerticalAlign::Superscript);
        } else {
            let size = HalfPoints(self.size.into());
            run.size = Some(size);
            run.size_complex_script = Some(size);
        }
        let mut change = StyleChange::default()
            .with_name(self.name)
            .with_based_on(base)
            .with_ui_priority(Some(99))
            .with_flag(Flag::SemiHidden, Some(true))
            .with_flag(Flag::UnhideWhenUsed, Some(true))
            .with_run(run);
        if self.kind == Type::Paragraph {
            let mut paragraph = properties::Paragraph::default();
            paragraph.spacing = Some(ParagraphSpacing {
                after: (self.id != "CommentText").then_some(0),
                line: Some(240),
                line_rule: Some(LineSpacingRule::Auto),
                ..ParagraphSpacing::default()
            });
            change = change.with_paragraph(paragraph);
        }
        NewStyle::new(self.id, self.kind).with_change(change)
    }
}
