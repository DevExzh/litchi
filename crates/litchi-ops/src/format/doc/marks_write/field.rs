//! Fields in every story of a DOC file.

use super::super::edit::story_text;
use super::super::node::Item;
use super::super::spec::{self, Kind};
use super::super::{Doc, Node, WriteCommit};
use super::{boolean, limit, text, token};
use crate::error::{Code, Error, Result};
use crate::format::field_code::instruction::{
    FieldValues, canonical, instruction_key, keyword, unsupported,
};
use crate::format::field_code::{FIELD_TYPES, picture};
use crate::new_node::NewNode;
use crate::props::Props;
use crate::refresh::{Instruction, word_field};
use crate::transaction::{LimitKind, SemanticLimits};
use litchi_core::selector::Path;
use litchi_core::{FileFormat, Position};
use litchi_doc::CpRange;
use litchi_doc::body_text::{CharacterValue, FieldInsert};
use std::collections::HashMap;

fn error(code: Code, message: &'static str) -> Error {
    Error::new(code, message).with_format(FileFormat::Doc)
}

#[derive(Default)]
struct Values {
    field: FieldValues,
    text: Option<String>,
    locked: bool,
    align: Option<CharacterValue<'static>>,
}

fn parse(props: &Props<'_>, add: bool) -> Result<Values> {
    let mut values = Values::default();
    let mut seen = Vec::with_capacity(props.len());
    for (key, value) in props.iter() {
        let key = key.as_str();
        let name = canonical(key);
        let known = spec::FIELD_PROPS.iter().any(|spec| {
            spec.name == name
                && if add {
                    spec.access.add
                } else {
                    spec.access.set
                }
        });
        // Several names on `add` are the operands of different field types.
        if !known || seen.contains(&name) && !(add && name == "name") {
            return Err(unsupported(props, name).with_format(FileFormat::Doc));
        }
        seen.push(name);
        let own = || text(value, key).map(str::to_owned);
        let filled = || {
            own().and_then(|text| {
                if text.is_empty() {
                    return Err(super::invalid("a DOC field value cannot be empty", key));
                }
                Ok(text)
            })
        };
        let out = &mut values.field;
        match name {
            "fieldType" => out.field_type = Some(filled()?),
            "instruction" => out.instruction = Some(filled()?),
            "id" => out.id = Some(filled()?),
            "name" => out.field_name = Some(own()?),
            "format" => out.format = Some(picture(own()?)),
            "hyperlink" => out.hyperlink = Some(boolean(value, key)?),
            "expression" => out.expression = Some(own()?),
            "trueText" => out.true_text = Some(own()?),
            "falseText" => out.false_text = Some(own()?),
            "text" => values.text = Some(own()?),
            "fldLock" => values.locked = boolean(value, key)?,
            "superscript" | "subscript" => {
                let on = boolean(value, key)?;
                values.align = Some(match name {
                    "superscript" if on => CharacterValue::Superscript,
                    "subscript" if on => CharacterValue::Subscript,
                    _ => CharacterValue::Baseline,
                });
            },
            _ => {
                let ty = crate::value::ValueType::Token(&spec::VERT_ALIGN);
                values.align = Some(match token(value, ty, key)? {
                    "superscript" => CharacterValue::Superscript,
                    "subscript" => CharacterValue::Subscript,
                    _ => CharacterValue::Baseline,
                });
            },
        }
    }
    Ok(values)
}

/// The field type that an element name such as `pagenum` stands for.
fn shortcut(kind: &str) -> Option<&'static str> {
    FIELD_TYPES
        .iter()
        .map(|(name, _)| *name)
        // `section` and `hyperlink` are elements of their own.
        .filter(|name| !matches!(*name, "section" | "hyperlink"))
        .find(|name| kind.eq_ignore_ascii_case(name))
}

fn coded(error: Error) -> Error {
    error.with_format(FileFormat::Doc)
}

impl Doc {
    /// `add` of a field, or of an element named after a field type, under a
    /// paragraph of any story or, in a new paragraph, under the body. The
    /// path is that of the run with the result, as DOCX returns it.
    pub(super) fn add_field(
        &self,
        parent: &Node<'_>,
        node: &NewNode<'_>,
        limits: &SemanticLimits,
    ) -> Result<Option<(WriteCommit, Path<'static>)>> {
        let kind = shortcut(node.kind_name());
        if kind.is_none() && !node.kind_name().eq_ignore_ascii_case("field") {
            return Ok(None);
        }
        let props = node.props();
        let values = parse(props, true)?;
        if values.field.field_type.is_none() && kind.is_none() && values.field.instruction.is_none()
        {
            return Err(error(
                Code::MissingProperty,
                "a field needs its fieldType or instruction",
            )
            .with_property_wire("fieldType"));
        }
        let (instruction, result) = values.field.code(props, None, kind).map_err(coded)?;
        let shown = match values.text {
            Some(text) => text,
            None => self::result(self, &instruction)?
                .or(result)
                .unwrap_or_default(),
        };
        limit(LimitKind::Operations, 1, limits.max_operations())?;
        limit(
            LimitKind::StagedBytes,
            instruction.len() + shown.len(),
            limits.max_staged_bytes(),
        )?;
        let units = |text: &str| text.encode_utf16().count();
        // The run of the result, or of the separator of an empty result.
        let offset = units(&instruction) + 1 + usize::from(!shown.is_empty());
        let mut field = FieldInsert::new(instruction, shown);
        field.locked = values.locked;
        let format: Vec<_> = values.align.into_iter().collect();
        let mut edit = self.native_edit(limits)?;
        let path;
        let at = match parent.element_kind() {
            Kind::Paragraph => {
                path = None;
                story_text::run_place(self, parent, node.placement())?
            },
            Kind::Body => {
                let (mut view, mut slot) = self.new_paragraph_slot(node.placement())?;
                edit.insert_paragraph(slot, "")?;
                if view.get() == self.body_paragraph_count()? && self.fills_section(" ")? {
                    slot = Position::new(slot.get() - 1);
                    view = Position::new(view.get() - 1);
                    edit.remove_paragraph(slot)?;
                }
                path = Some(view);
                edit.body_paragraph_range(slot)?.end()
            },
            _ => {
                return Err(error(
                    Code::UnsupportedCapability,
                    "a field is added under a paragraph or the body",
                ));
            },
        };
        let key = props.iter().next().map_or("fieldType", |(k, _)| k.as_str());
        edit.insert_field(at, &field, &format)
            .map_err(|e| story_text::placed(e, key))?;
        let commit = self.publish(edit, 1, limits)?;
        let shown = u32::try_from(offset)
            .ok()
            .and_then(|offset| at.checked_add(offset))
            .and_then(|at| CpRange::new(at, at))
            .ok_or_else(|| error(Code::InvalidValue, "the DOC field is too long"))?;
        let path = match path {
            None => story_text::saved_run(&commit.after, parent, shown)?,
            Some(view) => {
                let paragraph = Node::paragraph(&commit.after, view);
                story_text::saved_run(&commit.after, &paragraph, shown)?
            },
        };
        Ok(Some((commit, path)))
    }
}

/// Insert a hyperlink whose text has the formatting `look`. Without a color,
/// an underline or a style it also has the usual look of a link, as in DOCX.
pub(super) fn insert_link(
    doc: &Doc,
    edit: &mut litchi_doc::Edit<'static>,
    at: u32,
    instruction: &str,
    text: &str,
    look: &Props<'_>,
) -> Result<()> {
    let formats = story_text::run_formats(doc, look)?;
    story_text::fonts(edit, &formats)?;
    let mut values: Vec<_> = formats.iter().map(|format| format.value(false)).collect();
    if !values.iter().any(|value| {
        matches!(
            value,
            CharacterValue::Color(_) | CharacterValue::Underline(_) | CharacterValue::Style(_)
        )
    }) {
        values.push(CharacterValue::Color(Some([0x05, 0x63, 0xC1])));
        values.push(CharacterValue::Underline(
            litchi_doc::parts::chp::UnderlineStyle::Single,
        ));
    }
    let key = look.iter().next().map_or("url", |(key, _)| key.as_str());
    let field = FieldInsert::new(format!(" {instruction} "), text);
    edit.insert_field(at, &field, &values)
        .map_err(|e| story_text::placed(e, key))
}

/// `set` of a field of the main story.
pub(super) fn set(
    node: &Node<'_>,
    props: &Props<'_>,
    limits: &SemanticLimits,
) -> Result<WriteCommit> {
    let Item::Field(field) = node.item() else {
        return Err(error(Code::InternalError, "a DOC field node has no field"));
    };
    let values = parse(props, false)?;
    let mut code = None;
    if let Some(key) = instruction_key(props) {
        let (new, _) = values
            .field
            .code(props, Some(&field.instruction), None)
            .map_err(coded)?;
        if new.trim() != field.instruction.trim() {
            code = Some((key, new));
        }
    }
    let shown = values.text.as_deref().filter(|text| {
        super::super::marks::result_text(field.result.as_deref().unwrap_or_default()) != *text
    });
    let bytes = code.as_ref().map_or(0, |(_, code)| code.len()) + shown.map_or(0, str::len);
    limit(LimitKind::StagedBytes, bytes, limits.max_staged_bytes())?;
    let doc = node.doc;
    let mut edit = doc.native_edit(limits)?;
    let start = field.field.start_cp;
    if let Some(shown) = shown {
        edit.set_field(start, None, Some(shown))
            .map_err(|e| story_text::named(e.into(), "text"))?;
    }
    if let Some((key, code)) = code {
        edit.set_field(start, Some(&code), None)
            .map_err(|e| story_text::named(e.into(), key))?;
    }
    doc.publish(edit, props.len(), limits)
}

/// The result of a new field, when litchi knows it without a page layout,
/// a clock or other fields.
pub(in crate::format::doc) fn result(doc: &Doc, instruction: &str) -> Result<Option<String>> {
    let parsed = Instruction::parse(instruction);
    let Some(kind) = super::super::marks::keyword(instruction) else {
        return Ok(None);
    };
    if kind == "SEQ" || keyword(instruction).is_empty() {
        return Ok(None);
    }
    let metadata = doc.metadata()?.unwrap_or_default();
    let reader = doc.reader()?;
    let bookmark = |name: &str| {
        let bookmark = reader
            .bookmarks()
            .ok()?
            .into_iter()
            .find(|b| b.name.eq_ignore_ascii_case(name))?;
        let range = CpRange::new(bookmark.start, bookmark.end)?;
        Some(super::super::marks::result_text(reader.text_in_range(range)).into_owned())
    };
    let counts = || super::super::refresh::story_counts(doc);
    Ok(word_field(
        &kind,
        &parsed,
        &metadata,
        None,
        &mut HashMap::new(),
        bookmark,
        counts,
    )
    .ok())
}
