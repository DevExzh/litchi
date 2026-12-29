//! Headers and footers: a section's own story of each kind.

use super::super::marks_write::{self, field as fields};
use super::super::node::{Item, Story, story_type};
use super::super::spec::{self, Kind};
use super::run::unsupported;
use super::{Assignment, Doc, Node, Result, WriteCommit, limit, story_text};
use crate::format::field_code;
use crate::new_node::NewNode;
use crate::props::Props;
use crate::transaction::{LimitKind, SemanticLimits};
use crate::{Code, Error};
use litchi_core::selector::Path;
use litchi_core::{FileFormat, Position};
use litchi_doc::HeaderFooterType as Type;
use litchi_doc::body_text::{FieldInsert, StoryParagraph};

fn invalid(code: Code, message: &'static str) -> Error {
    Error::new(code, message).with_format(FileFormat::Doc)
}

const fn native_type(header: bool, name: &str) -> Type {
    match (header, name.as_bytes()) {
        (true, b"first") => Type::FirstPageHeader,
        (true, b"even") => Type::EvenPageHeader,
        (true, _) => Type::OddPageHeader,
        (false, b"first") => Type::FirstPageFooter,
        (false, b"even") => Type::EvenPageFooter,
        (false, _) => Type::OddPageFooter,
    }
}

const fn is_header(kind: Type) -> bool {
    matches!(
        kind,
        Type::FirstPageHeader | Type::EvenPageHeader | Type::OddPageHeader
    )
}

/// The headers (or footers) that have a story of their own, in the order
/// `/header[N]` counts them.
fn own(doc: &Doc, header: bool) -> Result<Vec<(Position, Type)>> {
    let mut own: Vec<_> = doc
        .reader()?
        .header_footer_slots()
        .iter()
        .filter(|slot| is_header(slot.kind()) == header)
        .filter_map(|slot| Some((slot.cp_range()?.start(), slot.section(), slot.kind())))
        .collect();
    own.sort_unstable_by_key(|&(start, ..)| start);
    Ok(own
        .into_iter()
        .map(|(_, section, kind)| (section, kind))
        .collect())
}

/// The index of the section and the type of each header (or footer).
pub(crate) fn slots(doc: &Doc, header: bool) -> Result<Vec<(usize, &'static str)>> {
    Ok(own(doc, header)?
        .into_iter()
        .map(|(section, kind)| (section.get(), story_type(kind)))
        .collect())
}

fn located(node: &Node<'_>) -> Result<(Position, Type)> {
    let index = node.own_position().map_or(0, Position::get);
    own(node.doc, node.element_kind() == Kind::Header)?
        .get(index)
        .copied()
        .ok_or_else(|| invalid(Code::PathNotFound, "the DOC header or footer is gone"))
}

/// Another header of the type is a duplicate name, as in DOCX. Name `key`
/// in every other refusal, so that the rest of a call can still apply.
fn refused(error: litchi_doc::package::edit::Error, key: &str) -> Error {
    use litchi_doc::body_text::{Error::Refused, Refusal};
    if matches!(
        &error,
        litchi_doc::package::edit::Error::Body(Refused(Refusal::HeaderFooterExists))
    ) {
        return invalid(
            Code::DuplicateName,
            "the section already has a header or footer of that type",
        );
    }
    story_text::named(error.into(), key)
}

/// Split the kind and the field from the text and formatting.
fn split<'a, 'v>(
    props: &'a Props<'v>,
    add: bool,
) -> Result<(Props<'a>, Option<&'static str>, Option<&'static str>)> {
    let (mut rest, mut kind, mut field) = (Props::new(), None, None);
    for (key, value) in props.iter() {
        let name = key.as_str();
        let Some(spec) = spec::STORY_PROPS.iter().find(|spec| {
            key.eq_ignore_ascii_case(spec.name)
                && if add {
                    spec.access.add
                } else {
                    spec.access.set
                }
        }) else {
            return Err(unsupported(
                name,
                "DOC headers and footers do not have this property",
            ));
        };
        match spec.name {
            "type" => {
                kind = Some(marks_write::token(value, spec.ty, "type").map_err(|_| {
                    marks_write::invalid("a header type is default, first or even", "type")
                })?);
            },
            "field" => field = Some(marks_write::token(value, spec.ty, "field")?),
            _ => rest.push(key.clone(), value.reborrow()),
        }
    }
    Ok((rest, kind, field))
}

pub(in crate::format::doc) fn set(
    node: &Node<'_>,
    props: &Props<'_>,
    limits: &SemanticLimits,
) -> Result<WriteCommit> {
    let doc = node.doc;
    let Item::Story { story, .. } = node.item() else {
        return Err(invalid(Code::InternalError, "a DOC header has no story"));
    };
    let Story::HeaderFooter(story) = story.as_ref() else {
        return Err(invalid(Code::InternalError, "a DOC header has no story"));
    };
    let (rest, kind, _) = split(props, false)?;
    let mut assignment = Assignment::parse(&rest, false)?;
    assignment.paragraph_overrides();
    limit(LimitKind::Operations, props.len(), limits.max_operations())?;
    let paragraphs = story_text::content(&story.paragraphs, true);
    let first = paragraphs
        .first()
        .ok_or_else(|| invalid(Code::InternalError, "a DOC header has no paragraph"))?;
    let mut edit = doc.native_edit(limits)?;
    for (i, paragraph) in paragraphs.iter().enumerate() {
        story_text::format(doc, &mut edit, paragraph, &assignment, &rest, i == 0)?;
    }
    story_text::layout(&mut edit, first, &assignment, None, &rest)?;
    if let Some(text) = &assignment.text {
        limit(
            LimitKind::StagedBytes,
            text.len(),
            limits.max_staged_bytes(),
        )?;
        if node.text()?.as_deref() != Some(text.as_str()) {
            if paragraphs[1..]
                .iter()
                .any(|p| p.text().is_ok_and(|text| !text.is_empty()))
            {
                return Err(unsupported(
                    "text",
                    "the DOC header or footer has text in several paragraphs; set the text of one of them",
                ));
            }
            story_text::replace(node, &mut edit, first, text, &rest)?;
        }
    }
    if let Some(name) = kind {
        let (section, from) = located(node)?;
        if name != story_type(from) {
            edit.set_header_footer_kind(section, from, native_type(is_header(from), name))
                .map_err(|e| refused(e, "type"))?;
        }
    }
    doc.publish(edit, props.len(), limits)
}

impl Doc {
    /// `add` of a header or footer to the last section, or to the section
    /// that is the parent.
    pub(in crate::format::doc) fn add_header(
        &self,
        parent: &Node<'_>,
        node: &NewNode<'_>,
        limits: &SemanticLimits,
    ) -> Result<Option<(WriteCommit, Path<'static>)>> {
        let header = node.kind_name().eq_ignore_ascii_case("header");
        if !header && !node.kind_name().eq_ignore_ascii_case("footer") {
            return Ok(None);
        }
        let section = match parent.element_kind() {
            Kind::Document | Kind::Body => {
                Position::new(self.reader()?.sections().len().saturating_sub(1))
            },
            Kind::Section => parent.own_position().unwrap_or(Position::new(0)),
            _ => {
                return Err(invalid(
                    Code::UnsupportedCapability,
                    "headers and footers are added under the document root or a section",
                ));
            },
        };
        let props = node.props();
        limit(LimitKind::Operations, 1, limits.max_operations())?;
        let (rest, kind, field) = split(props, true)?;
        let mut assignment = Assignment::parse(&rest, false)?;
        assignment.paragraph_overrides();
        let kind = native_type(header, kind.unwrap_or("default"));
        let field = field
            .map(|name| {
                let instruction = field_code::story_instruction(name);
                let result = fields::result(self, &instruction)?.unwrap_or_else(|| {
                    // As DOCX: a page number until an application lays the
                    // pages out.
                    if matches!(name, "page" | "numpages") {
                        "1".to_owned()
                    } else {
                        String::new()
                    }
                });
                Ok::<_, Error>(FieldInsert::new(instruction, result))
            })
            .transpose()?;
        let mut content = StoryParagraph::default();
        content.text = assignment.text.as_deref().unwrap_or_default();
        content.field = field.as_ref();
        let characters: Vec<_> = assignment.formats.iter().map(|f| f.value(false)).collect();
        content.characters = &characters;
        content.layout = &assignment.layout;
        limit(
            LimitKind::StagedBytes,
            content.text.len(),
            limits.max_staged_bytes(),
        )?;
        let mut edit = self.native_edit(limits)?;
        story_text::fonts(&mut edit, &assignment.formats)?;
        edit.add_header_footer(section, kind, &content)
            .map_err(|e| refused(e, props.iter().next().map_or("type", |(k, _)| k.as_str())))?;
        let commit = self.publish(edit, 1, limits)?;
        let index = own(&commit.after, header)?
            .iter()
            .position(|&at| at == (section, kind))
            .ok_or_else(|| invalid(Code::InternalError, "the new DOC header is missing"))?;
        let path = marks_write::top_path(if header { "header" } else { "footer" }, index);
        Ok(Some((commit, path)))
    }
}

pub(in crate::format::doc) fn remove(
    node: &Node<'_>,
    limits: &SemanticLimits,
) -> Result<WriteCommit> {
    let (section, kind) = located(node)?;
    limit(LimitKind::Operations, 1, limits.max_operations())?;
    let mut edit = node.doc.native_edit(limits)?;
    edit.remove_header_footer(section, kind)?;
    node.doc.publish(edit, 1, limits)
}
