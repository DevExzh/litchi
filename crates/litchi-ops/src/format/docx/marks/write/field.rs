//! OfficeCLI field types, instructions and cached results.

use super::{
    Code, Commit, Docx, DocxEditor, ElementPath, ElementStep, Error, Kind, MarkValues, NewNode,
    Node, Operation, Path, Position, Props, Result, WorkEdit, admit_mark, element_path, error,
    path_with, refusal,
};

use crate::format::docx::marks::{
    MarkSetter as S, PropSpec, add_only, read, read_add, rsa, write_only,
};
use crate::format::docx::setters::character::ALIGN;
use crate::registry::{Alias, Constraint, Table};
use crate::value::ValueType;
use litchi_docx::document::fields::Fields;

const fn alias(name: &'static str, entry: usize) -> Alias {
    Alias { name, entry }
}

pub(in crate::format::docx) static FIELD_REGISTRY: Table<S, 16, 9> = Table::new(
    [
        rsa(
            "fieldType",
            ValueType::Text,
            S::FieldType,
            Constraint::NotEmpty,
        ),
        rsa(
            "instruction",
            ValueType::Text,
            S::FieldInstruction,
            Constraint::NotEmpty,
        ),
        read_add("fldLock", ValueType::Bool, S::FieldLock),
        read("evaluated", ValueType::Bool),
        write_only("text", ValueType::Text, S::FieldText),
        rsa("name", ValueType::Text, S::FieldName, Constraint::NotEmpty),
        rsa("id", ValueType::Text, S::FieldId, Constraint::NotEmpty),
        rsa("format", ValueType::Text, S::FieldFormat, Constraint::None),
        write_only("hyperlink", ValueType::Bool, S::FieldHyperlink),
        write_only("expression", ValueType::Text, S::FieldExpression),
        write_only("trueText", ValueType::Text, S::FieldTrueText),
        write_only("falseText", ValueType::Text, S::FieldFalseText),
        add_only("vertAlign", ValueType::Token(&ALIGN), S::FieldAlign),
        add_only("superscript", ValueType::Bool, S::FieldAlign),
        add_only("subscript", ValueType::Bool, S::FieldAlign),
        write_only("bookmarkName", ValueType::Text, S::FieldName),
    ],
    [
        alias("type", 0),
        alias("instr", 1),
        alias("code", 1),
        alias("fieldName", 5),
        alias("bookmark", 5),
        alias("styleName", 5),
        alias("propertyName", 5),
        alias("identifier", 6),
        alias("condition", 9),
    ],
);
pub(in crate::format::docx) const FIELD_PROPS: &[PropSpec] = &FIELD_REGISTRY.readable();

use crate::format::field_code::instruction::{instruction_key, unsupported as refused};
pub(in crate::format::docx) use crate::format::field_code::instruction::{keyword, operand};

pub(super) fn unsupported(props: &Props<'_>, name: &str) -> Error {
    refused(props, name).with_format(litchi_core::FileFormat::Docx)
}

impl MarkValues {
    pub(super) fn changed_code(
        &self,
        props: &Props<'_>,
        old: &str,
        index: &Fields,
        position: usize,
    ) -> Result<Option<String>> {
        let Some(key) = instruction_key(props) else {
            return Ok(None);
        };
        let nested = if !index.accepts_instruction(position) && self.field.instruction.is_none() {
            index.nested_instruction(position)
        } else {
            None
        };
        let source = nested.as_deref().unwrap_or(old);
        let (new, _) = self
            .field
            .code(props, Some(source), None)
            .map_err(|e| e.with_format(litchi_core::FileFormat::Docx))?;
        if new.trim() == source.trim() {
            return Ok(None);
        }
        if !index.accepts_instruction(position)
            && (nested.is_none() || !index.accepts_nested_instruction(position, &new))
        {
            return Err(error(
                Code::UnsupportedProperty,
                "the edit would replace a nested field or incomplete instruction",
            )
            .with_property_wire(key));
        }
        Ok(Some(new))
    }
}

impl Docx {
    /// `add` of a field: under a paragraph (of the body, a header, a footer
    /// or a note) before a run, or under the body in a new paragraph. The
    /// path returned is the field's result run, as OfficeCLI returns it.
    pub(super) fn add_field(
        &self,
        editor: DocxEditor,
        parent: &Node<'_>,
        shortcut: Option<&'static str>,
        node: &NewNode<'_>,
    ) -> Result<(Commit, Path<'static>)> {
        let values = admit_mark(&FIELD_REGISTRY, node.props(), Operation::Add)?;
        if values.field.field_type.is_none()
            && shortcut.is_none()
            && values.field.instruction.is_none()
        {
            return Err(error(
                Code::MissingProperty,
                "a field needs its fieldType or instruction",
            )
            .with_property_wire("fieldType"));
        }
        let (instruction, result) = values
            .field
            .code(node.props(), None, shortcut)
            .map_err(|e| e.with_format(litchi_core::FileFormat::Docx))?;
        let result = values.text.clone().or(result);
        // The result run follows the begin, instruction and separate runs;
        // without a result, the separate run is the last before the end.
        let offset = if result.as_deref().is_some_and(|result| !result.is_empty()) {
            3
        } else {
            2
        };
        match parent.element_kind() {
            Kind::Paragraph => {
                let (at, ordinal) =
                    crate::format::docx::nested::inline_anchor(self, parent, node.placement())?;
                let story = super::super::super::element::story_path(parent)?;
                let path = match &story {
                    Some((_, path)) => path.clone(),
                    None => element_path(parent)?,
                };
                let mut edit = self.eager_work(editor)?;
                let WorkEdit::Eager(eager) = &mut edit else {
                    return Err(refusal("fields need the owning package editor"));
                };
                match &story {
                    // A header, footer or note paragraph.
                    Some((key, _)) => {
                        eager.edit_story(
                            super::super::super::story::target(key),
                            |story| -> Result<Position> {
                                Ok(story.insert_anchored_field(
                                    &path,
                                    at,
                                    &instruction,
                                    result.as_deref(),
                                    values.options,
                                )?)
                            },
                        )?;
                    },
                    None => {
                        eager
                            .insert_anchored_field(
                                &path,
                                at,
                                &instruction,
                                result.as_deref(),
                                values.options,
                            )
                            .map_err(Error::from)?;
                    },
                }
                let commit = edit.commit(self)?;
                Ok((
                    commit,
                    path_with(parent, Some((Kind::Run, Position::new(ordinal + offset)))),
                ))
            },
            Kind::Body => {
                let mut edit = self.eager_work(editor)?;
                let anchor =
                    super::super::super::structure::body_anchor(self, node.placement(), false)?;
                let position =
                    edit.insert_paragraph(anchor, &litchi_docx::document::NewParagraph::new())?;
                let WorkEdit::Eager(eager) = &mut edit else {
                    return Err(refusal("fields need the owning package editor"));
                };
                eager
                    .insert_formatted_field_at(
                        &ElementPath::new([ElementStep::Paragraph(position)]),
                        None,
                        &instruction,
                        result.as_deref(),
                        values.options,
                    )
                    .map_err(Error::from)?;
                let commit = edit.commit(self)?;
                let paragraph = super::super::super::story::body_paragraph(self, anchor)?;
                Ok((
                    commit,
                    super::super::super::structure::run_path(paragraph, Position::new(offset)),
                ))
            },
            _ => Err(error(
                Code::UnsupportedCapability,
                "a field is added under a paragraph or the body",
            )),
        }
    }
}

impl Docx {
    /// Independent fields keep their ordinal. Nested fields can contribute
    /// to their parent's result or instruction and need a fresh index.
    pub(crate) fn set_field_group(
        &self,
        items: &[(usize, &Props<'_>)],
        budget: usize,
    ) -> Option<(Commit, Vec<bool>)> {
        use litchi_docx::document::fields::Update;
        let mut seen = std::collections::HashSet::with_capacity(items.len());
        if items.iter().any(|(i, _)| !seen.insert(*i)) {
            return None;
        }
        drop(seen);
        let editor = self.edit_with_snapshot_budget(budget).ok()?;
        let mut edit = self.eager_work(editor).ok()?;
        let WorkEdit::Eager(eager) = &mut edit else {
            return None;
        };
        let document = super::super::fields(self).ok()?;
        let index = eager.fields().ok()?;
        if document.len() != index.fields().len()
            || index.fields().iter().any(|field| field.parent().is_some())
        {
            return None;
        }
        let mut updates = Vec::with_capacity(items.len());
        let mut changed = Vec::with_capacity(items.len());
        for &(field, props) in items {
            let old = document.get(field)?;
            if old.instruction().trim() != index.fields()[field].instruction().trim() {
                return None;
            }
            let values = admit_mark(&FIELD_REGISTRY, props, Operation::Set).ok()?;
            let start = updates.len();
            if let Some(instruction) = values
                .changed_code(props, old.instruction(), &index, field)
                .ok()?
            {
                updates.push(Update::Instruction { field, instruction });
            }
            if let Some(text) = values.text {
                if !index.accepts_text(field) {
                    return None;
                }
                if text != old.result().unwrap_or_default() {
                    updates.push(Update::Text { field, text });
                }
            }
            changed.push(updates.len() != start);
        }
        if eager.refresh_fields(&index, &updates).ok()?.fields() != updates.len() {
            return None;
        }
        drop(updates);
        drop(index);
        Some((edit.commit(self).ok()?, changed))
    }
}
