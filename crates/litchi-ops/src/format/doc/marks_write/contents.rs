//! Tables of contents in the body of a DOC file.

use super::super::node::Item;
use super::super::spec::{self, Kind};
use super::super::{Doc, Node, WriteCommit, marks};
use super::{boolean, invalid, limit, text, top_path};
use crate::error::{Code, Error, Result};
use crate::format::toc::{TocSwitches, toc_instruction};
use crate::new_node::NewNode;
use crate::props::Props;
use crate::transaction::{LimitKind, SemanticLimits};
use litchi_core::FileFormat;
use litchi_core::selector::Path;
use litchi_doc::body_text::{CONTENTS_TITLE, FieldInsert, ParagraphValue, StyleUpdate};
use litchi_doc::parts::styles::StyleKind;

/// The result until the table is refreshed, as in DOCX.
pub(crate) const PLACEHOLDER: &str = "Update field to see table of contents";

#[derive(Default)]
struct Values {
    levels: Option<String>,
    hyperlinks: Option<bool>,
    page_numbers: Option<bool>,
    title: Option<String>,
}

fn parse(props: &Props<'_>, add: bool) -> Result<Values> {
    let mut values = Values::default();
    let mut seen = Vec::with_capacity(props.len());
    for (key, value) in props.iter() {
        let key = key.as_str();
        let known = spec::TOC_PROPS
            .iter()
            .find(|spec| spec.name.eq_ignore_ascii_case(key))
            .filter(|spec| {
                if add {
                    spec.access.add
                } else {
                    spec.access.set
                }
            })
            .filter(|spec| !seen.contains(&spec.name));
        let Some(known) = known else {
            return Err(super::super::edit::unsupported_property(
                key,
                "this property cannot be changed on a DOC table of contents",
            ));
        };
        seen.push(known.name);
        match known.name {
            "levels" => {
                let levels = text(value, key)?;
                if levels.is_empty() || !levels.chars().all(|c| c.is_ascii_digit() || c == '-') {
                    return Err(invalid("levels are a range such as 1-3", key));
                }
                values.levels = Some(levels.to_owned());
            },
            "hyperlinks" => values.hyperlinks = Some(boolean(value, key)?),
            "pageNumbers" => values.page_numbers = Some(boolean(value, key)?),
            _ => values.title = Some(text(value, key)?.to_owned()),
        }
    }
    Ok(values)
}

impl Doc {
    /// `add` of a table of contents: a paragraph with a `TOC` field, after
    /// its title if it has one.
    pub(super) fn add_toc(
        &self,
        parent: &Node<'_>,
        node: &NewNode<'_>,
        limits: &SemanticLimits,
    ) -> Result<Option<(WriteCommit, Path<'static>)>> {
        let name = node.kind_name();
        if !["toc", "tableofcontents"]
            .iter()
            .any(|kind| name.eq_ignore_ascii_case(kind))
        {
            return Ok(None);
        }
        if parent.element_kind() != Kind::Body {
            return Err(Error::new(
                Code::UnsupportedCapability,
                "a table of contents is added under the body",
            )
            .with_format(FileFormat::Doc));
        }
        let values = parse(node.props(), true)?;
        limit(LimitKind::Operations, 1, limits.max_operations())?;
        let instruction = TocSwitches {
            levels: values.levels.unwrap_or_else(|| "1-3".to_owned()),
            hyperlinks: values.hyperlinks.unwrap_or(true),
            page_numbers: values.page_numbers.unwrap_or(true),
        }
        .instruction();
        let title = values.title.filter(|title| !title.is_empty());
        limit(
            LimitKind::StagedBytes,
            instruction.len() + PLACEHOLDER.len() + title.as_ref().map_or(0, String::len),
            limits.max_staged_bytes(),
        )?;
        let place = self.new_paragraph(node.placement(), "")?;
        let mut edit = self.native_edit(limits)?;
        edit.insert_paragraph(place, "")?;
        let mut start = edit.body_paragraph_range(place.slot)?.start();
        edit.insert_field(start, &FieldInsert::new(instruction, PLACEHOLDER), &[])?;
        if let Some(title) = title {
            let mut styles = edit.styles()?;
            let sheet = styles.sheet();
            let known = sheet.styles().iter().position(|style| {
                style.as_ref().is_some_and(|style| {
                    style.kind == StyleKind::Paragraph
                        && style.name.eq_ignore_ascii_case(CONTENTS_TITLE)
                })
            });
            let index = match known {
                Some(index) => index as u16,
                None => {
                    let index = sheet.header().style_count;
                    let update = StyleUpdate {
                        create: Some(StyleKind::Paragraph),
                        name: Some(CONTENTS_TITLE),
                        based_on: sheet.get(0).map(|_| 0),
                        ..StyleUpdate::default()
                    };
                    styles.stage(index, &update)?;
                    index
                },
            };
            styles.finish()?;
            edit.insert_paragraph(place, &title)?;
            // The title is no heading, whatever paragraph it follows.
            edit.set_paragraph_values_with_style(
                place.slot,
                index,
                &[ParagraphValue::OutlineLevel(9)],
            )?;
            start = edit.body_paragraph_range(place.slot.next())?.start();
        }
        let commit = self.publish(edit, 1, limits)?;
        let index = marks::tocs(&commit.after)?
            .iter()
            .position(|field| field.field.start_cp == start)
            .ok_or_else(|| {
                Error::new(
                    Code::InternalError,
                    "the new DOC table of contents did not read back",
                )
            })?;
        Ok(Some((commit, top_path("toc", index))))
    }
}

/// `set` of the switches of a table of contents. Its entries stay until it
/// is refreshed.
pub(super) fn set(
    node: &Node<'_>,
    props: &Props<'_>,
    limits: &SemanticLimits,
) -> Result<WriteCommit> {
    let Item::Toc(field) = node.item() else {
        return Err(Error::new(Code::InternalError, "expected a DOC contents"));
    };
    let values = parse(props, false)?;
    let old = &field.instruction;
    let mut edit = node.doc.native_edit(limits)?;
    // Only a changed value changes the instruction.
    let read = |index| marks::toc_value(field, index);
    let changed = |index, value: Option<bool>| {
        value.filter(
            |&new| !matches!(read(index), Some(crate::node::Value::Bool(now)) if now == new),
        )
    };
    let levels = values.levels.filter(
        |new| !matches!(read(0), Some(crate::node::Value::Text(now)) if now == new.as_str()),
    );
    let (links, pages) = (
        changed(1, values.hyperlinks),
        changed(2, values.page_numbers),
    );
    if levels.is_some() || links.is_some() || pages.is_some() {
        let code = toc_instruction(old, levels.as_deref(), links, pages);
        limit(
            LimitKind::StagedBytes,
            code.len(),
            limits.max_staged_bytes(),
        )?;
        edit.set_field(field.field.start_cp, Some(&code), None)?;
    }
    node.doc.publish(edit, props.len(), limits)
}
