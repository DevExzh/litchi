//! OfficeCLI field types, instructions and cached results.

use super::{
    Code, Commit, Docx, DocxEditor, ElementPath, ElementStep, Error, Kind, MarkValues, NewNode,
    Node, Operation, Path, PathStep, Position, Predicate, Props, Result, WorkEdit, admit_mark,
    element_path, error, path_with, refusal,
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

fn canonical(key: &str) -> &str {
    if key.eq_ignore_ascii_case("bookmarkName") {
        return "name";
    }
    FIELD_REGISTRY
        .lookup(key)
        .map_or(key, |(_, entry)| entry.spec.name)
}

mod instruction;
mod tokens;
pub(super) use instruction::unsupported;
pub(in crate::format::docx) use instruction::{keyword, operand};

pub(super) fn picture(format: String) -> String {
    let text = format.trim();
    match text
        .strip_prefix("\\@")
        .or_else(|| text.strip_prefix("\\#"))
    {
        Some(arg) => tokens::decoded(arg.trim()).into_owned(),
        None => format,
    }
}

/// OfficeCLI's field types and the instruction word each writes.
pub(super) static FIELD_TYPES: &[(&str, &str)] = &[
    ("page", "PAGE"),
    ("pagenum", "PAGE"),
    ("pagenumber", "PAGE"),
    ("numpages", "NUMPAGES"),
    ("section", "SECTION"),
    ("sectionpages", "SECTIONPAGES"),
    ("date", "DATE"),
    ("createdate", "CREATEDATE"),
    ("savedate", "SAVEDATE"),
    ("printdate", "PRINTDATE"),
    ("time", "TIME"),
    ("edittime", "EDITTIME"),
    ("author", "AUTHOR"),
    ("lastsavedby", "LASTSAVEDBY"),
    ("title", "TITLE"),
    ("subject", "SUBJECT"),
    ("filename", "FILENAME"),
    ("numwords", "NUMWORDS"),
    ("numchars", "NUMCHARS"),
    ("revnum", "REVNUM"),
    ("template", "TEMPLATE"),
    ("keywords", "KEYWORDS"),
    ("comments", "COMMENTS"),
    ("doccomments", "COMMENTS"),
    ("mergefield", "MERGEFIELD"),
    ("hyperlink", "HYPERLINK"),
    ("ref", "REF"),
    ("pageref", "PAGEREF"),
    ("noteref", "NOTEREF"),
    ("seq", "SEQ"),
    ("styleref", "STYLEREF"),
    ("docproperty", "DOCPROPERTY"),
    ("if", "IF"),
];

/// The instruction word of field type `kind`.
fn field_word(kind: &str) -> Option<&'static str> {
    FIELD_TYPES
        .iter()
        .find(|(name, _)| name.eq_ignore_ascii_case(kind.trim()))
        .map(|(_, word)| *word)
}

/// The instruction and cached result OfficeCLI writes for a typed field;
/// a field of the date family gets no result (Litchi never reads the
/// clock), which `refresh` computes.
fn typed_field(values: &MarkValues, kind: &str) -> Result<(String, Option<String>)> {
    let input = values.id.as_deref().or(values.field_name.as_deref());
    let plain = input.map(tokens::decoded);
    let name = plain.as_deref();
    let format = values.format.as_deref();
    let word = field_word(kind).ok_or_else(|| {
        error(Code::InvalidValue, "unknown field type")
            .with_property_wire("fieldType")
            .with_suggestion("give the field's instruction instead")
    })?;
    let named = |quoted: bool| -> Result<String> {
        let name = name.filter(|name| !name.trim().is_empty()).ok_or_else(|| {
            error(Code::MissingProperty, "this field type needs a name").with_property_wire("name")
        })?;
        Ok(tokens::named(name, quoted || input != Some(name)))
    };
    let shown = || format!("«{}»", name.unwrap_or_default());
    Ok(match word {
        "DATE" | "CREATEDATE" | "SAVEDATE" | "PRINTDATE" | "TIME" => (
            match format.filter(|format| !format.is_empty()) {
                Some(format) => format!(" {word} \\@ {} ", tokens::quoted(format)),
                None => format!(" {word} "),
            },
            None,
        ),
        "PAGE" | "NUMPAGES" | "SECTION" | "SECTIONPAGES" => {
            (format!(" {word} "), Some("1".to_owned()))
        },
        "MERGEFIELD" => {
            let name = named(false)?;
            let shown = shown();
            (format!(" {word} {name} "), Some(shown))
        },
        "REF" | "NOTEREF" | "PAGEREF" => {
            let name = named(false)?;
            let shown = if word == "PAGEREF" {
                "1".to_owned()
            } else {
                shown()
            };
            let switch = if values.hyperlink == Some(true) {
                " \\h"
            } else {
                ""
            };
            (format!(" {word} {name}{switch} "), Some(shown))
        },
        "IF" => {
            let expression = values
                .expression
                .as_deref()
                .filter(|expression| !expression.trim().is_empty())
                .ok_or_else(|| {
                    error(Code::MissingProperty, "an IF field needs its expression")
                        .with_property_wire("expression")
                })?;
            let quote = |text: Option<&str>| tokens::quoted(text.unwrap_or_default());
            (
                format!(
                    " IF {expression} {} {} ",
                    quote(values.true_text.as_deref()),
                    quote(values.false_text.as_deref())
                ),
                None,
            )
        },
        "HYPERLINK" => (
            format!(" HYPERLINK {} ", named(true)?),
            name.map(str::to_owned),
        ),
        "SEQ" => (format!(" {word} {} ", named(false)?), None),
        "STYLEREF" | "DOCPROPERTY" => {
            let name = named(true)?;
            let shown = shown();
            (format!(" {word} {name} "), Some(shown))
        },
        _ => (format!(" {word} "), None),
    })
}

/// An instruction as OfficeCLI writes a raw one: with a leading and a
/// trailing space.
pub(super) fn spaced(instruction: &str) -> String {
    let mut out = String::with_capacity(instruction.len() + 2);
    if !instruction.starts_with(' ') {
        out.push(' ');
    }
    out.push_str(instruction);
    if !instruction.ends_with(' ') {
        out.push(' ');
    }
    out
}

impl MarkValues {
    pub(super) fn changed_code(
        &self,
        props: &Props<'_>,
        old: &str,
        index: &Fields,
        position: usize,
    ) -> Result<Option<String>> {
        let Some(key) = instruction::instruction_key(props) else {
            return Ok(None);
        };
        let nested = if !index.accepts_instruction(position) && self.instruction.is_none() {
            index.nested_instruction(position)
        } else {
            None
        };
        let source = nested.as_deref().unwrap_or(old);
        let (new, _) = self.code(props, Some(source), None)?;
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
        if values.field_type.is_none() && shortcut.is_none() && values.instruction.is_none() {
            return Err(error(
                Code::MissingProperty,
                "a field needs its fieldType or instruction",
            )
            .with_property_wire("fieldType"));
        }
        let (instruction, result) = values.code(node.props(), None, shortcut)?;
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
                let (at, ordinal) = self.mark_run_slot(parent, node)?;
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
                                Ok(story.insert_formatted_field_at(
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
                            .insert_formatted_field_at(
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
                let paragraph = path_with(parent, Some((Kind::Paragraph, position)));
                let mut steps = paragraph.steps().to_vec();
                steps.push(
                    PathStep::new(Kind::Run.step_name())
                        .with(Predicate::Index(Position::new(offset))),
                );
                Ok((commit, Path::from_steps(steps)))
            },
            _ => Err(error(
                Code::UnsupportedCapability,
                "a field is added under a paragraph or the body",
            )),
        }
    }
}
