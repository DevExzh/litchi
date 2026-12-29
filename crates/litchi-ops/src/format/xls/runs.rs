//! Run children of BIFF8 shared-string cells.

use super::feature_write::native;
use super::features::{Data, Feature};
use super::node::{CellState, Item, Node};
use super::spec::{CellSetter, Kind};
use super::write::{self, WriteCommit};
use super::{Nav, Xls};
use crate::error::{Code, Error, Result};
pub(crate) use crate::format::workbook::runs::RUN_WRITE_TABLE as TABLE;
use crate::format::workbook::runs::RunSetter as K;
use crate::node::{Value, spec::PropSpec};
use crate::registry::{Access, Constraint, Operation};
use crate::transaction::SemanticLimits;
use crate::value::{Color, Length, Scalar};
use crate::{NewNode, Placement, PropValue, Props};
use litchi_core::Position;
use litchi_core::selector::{CellRef, Path, Predicate, Step};
use litchi_core::sheet::CellValue;
use litchi_xls::cell_values::Reference;
use litchi_xls::sheet_features::edit::{CellAppearance, FontChange, RunEdit};
use litchi_xls::{Font, FontEscapement};
use std::borrow::Cow;

mod cell;
pub(crate) use cell::ReplayFonts;
pub(super) use cell::{Runs, json, publish};

// BIFF exposes text as a property as well as the node text and allows
// font heights through 8191 twips.
pub(super) static PROPS: &[PropSpec] = &{
    let mut props = TABLE.readable();
    props[K::Text as usize].access.get = true;
    props[K::Size as usize].admission.constraint = Constraint::None;
    props[K::Size as usize].admission.clear = false;
    props[K::Font as usize].admission.clear = false;
    props[K::Font as usize].admission.constraint = Constraint::None;
    props[K::Color as usize].admission.clear = false;
    props
};

#[derive(Clone)]
pub(crate) struct Run {
    pub(super) at: CellRef,
    pub(super) text: String,
    font: Option<Font>,
    color: Option<Color>,
}

impl Run {
    pub(super) fn reference(&self) -> Result<Reference> {
        Ok(Reference::new(self.at.row(), self.at.column())?)
    }

    pub(super) fn value(&self, index: usize) -> Option<Value<'_>> {
        let Access::SetAndAdd(key) = TABLE.access(index)? else {
            return None;
        };
        if key == K::Text {
            return Some(Value::Text(Cow::Borrowed(&self.text)));
        }
        font_value(self.font.as_ref()?, self.color, key)
    }
}

fn font_value(f: &Font, color: Option<Color>, key: K) -> Option<Value<'_>> {
    match key {
        K::Text => None,
        K::Bold => f.is_bold().then_some(Value::Bool(true)),
        K::Italic => f.is_italic().then_some(Value::Bool(true)),
        K::Strike => f.is_struck_out().then_some(Value::Bool(true)),
        K::Underline => super::style::underline(f.underline()),
        K::Superscript => {
            (f.escapement() == FontEscapement::Superscript).then_some(Value::Bool(true))
        },
        K::Subscript => (f.escapement() == FontEscapement::Subscript).then_some(Value::Bool(true)),
        K::Font => Some(Value::Text(Cow::Borrowed(f.name()))),
        K::Size => Some(Value::Length(Length::from_emu(
            i64::from(f.height_twips()) * 635,
        ))),
        K::Color => color.map(Value::Color),
    }
}

pub(super) fn spans<'a>(node: &'a Node<'_>) -> Result<Vec<(&'a str, u16)>> {
    let CellState::Stored(cell) = node.cell_state()? else {
        return Ok(Vec::new());
    };
    let CellValue::String(text) = cell.value else {
        return Ok(Vec::new());
    };
    cell_spans(node.file(), cell, text)
}

fn cell_spans<'a>(
    file: &Xls,
    cell: super::node::CellFields<'_>,
    text: &'a str,
) -> Result<Vec<(&'a str, u16)>> {
    let book = file.owner();
    if let Some(source) = book.source_workbook() {
        // The node checks the source at the end of the enclosing read.
        return Ok(source.retained_string_runs(cell.sst, text, cell.xf)?);
    }
    let reader = book.reader_ref()?;
    let Some(props) = reader
        .shared_string_properties(cell.sst)
        .filter(|p| !p.formatting_runs.is_empty())
    else {
        return Ok(Vec::new());
    };
    let base = reader
        .formatting()
        .effective_extended_format(cell.xf)
        .map_or(0, |xf| xf.font_index());
    Ok(props.text_runs(text, base).unwrap_or_default())
}

pub(super) fn list(node: &Node<'_>) -> Result<Vec<Feature>> {
    let spans = spans(node)?;
    if spans.is_empty() {
        return Ok(Vec::new());
    }
    let Some(at) = node.cell_ref() else {
        return Ok(Vec::new());
    };
    let styles = super::node::styles(node.file())?;
    Ok(spans
        .into_iter()
        .enumerate()
        .map(|(index, (text, id))| {
            let font = styles.font(id);
            let color = font
                .and_then(|f| styles.palette.color(f.color_index()))
                .map(|c| Color::rgb(c.red(), c.green(), c.blue()));
            Feature {
                kind: Kind::Run,
                index: index as u32,
                data: Data::Run(Box::new(Run {
                    at,
                    text: text.to_owned(),
                    font: font.cloned(),
                    color,
                })),
            }
        })
        .collect())
}

fn admit(
    props: &Props<'_>,
    op: Operation,
    limits: &SemanticLimits,
) -> Result<(Option<String>, FontChange)> {
    let mut text = None;
    let mut change = CellAppearance::default();
    let mut seen = [false; 10];
    for (key, value) in props.iter() {
        let name = key.as_str();
        let (i, entry) = TABLE
            .resolve(name)
            .map_err(|e| e.with_property_wire(name))?;
        let mut entry = *entry;
        entry.constraint = PROPS[i].admission.constraint;
        entry.clear = PROPS[i].admission.clear;
        if !entry.clear && i != K::Text as usize && matches!(value, PropValue::Null) {
            return Err(Error::new(
                Code::UnsupportedProperty,
                "an XLS run needs an explicit font value",
            )
            .with_property_wire(name));
        }
        entry
            .prepare(op, value, |key, scalar| {
                if std::mem::replace(&mut seen[i], true)
                    || seen[K::Superscript as usize] && seen[K::Subscript as usize]
                {
                    return Err(Error::new(
                        Code::UnsupportedProperty,
                        "duplicate or conflicting XLS run properties",
                    ));
                }
                let setter = match key {
                    K::Text => {
                        let Some(Scalar::Text(s)) = scalar else {
                            return Err(Error::new(Code::InvalidValue, "a run needs text"));
                        };
                        if s.is_empty() {
                            return Err(Error::new(Code::InvalidValue, "a BIFF8 run needs nonempty text"));
                        }
                        write::validate_cell_text(s)?;
                        text = Some(s.to_owned());
                        return Ok(());
                    },
                    K::Superscript => CellSetter::Superscript,
                    K::Subscript => CellSetter::Subscript,
                    K::Bold => CellSetter::Bold,
                    K::Italic => CellSetter::Italic,
                    K::Strike => CellSetter::Strike,
                    K::Underline => CellSetter::Underline,
                    K::Size if !write::exact_font_size(value) => {
                        let code = match scalar {
                            Some(Scalar::Length(n)) if (1.0..=409.55).contains(&n.points()) => {
                                Code::UnsupportedProperty
                            },
                            _ => Code::InvalidValue,
                        };
                        return Err(Error::new(code, "XLS size must be in whole twips"));
                    },
                    K::Size => CellSetter::FontSize,
                    K::Color if super::style::rgb(scalar).is_none() => {
                        return Err(Error::new(
                            Code::UnsupportedProperty,
                            "an XLS run needs a palette color",
                        ));
                    },
                    K::Color => CellSetter::FontColor,
                    K::Font if matches!(scalar, Some(Scalar::Text(s)) if s.encode_utf16().count() > 31) => {
                        return Err(Error::new(
                            Code::UnsupportedProperty,
                            "an XLS font name holds at most 31 UTF-16 units",
                        ));
                    },
                    K::Font => CellSetter::FontName,
                };
                let value = match scalar {
                    Some(Scalar::Token("none")) | None if key == K::Underline => None,
                    None => Some(Scalar::Bool(false)),
                    _ => scalar,
                };
                write::stage_format(&mut change, setter, value)
            })
            .map_err(|e| e.with_property_wire(name))?;
    }
    let bytes = size_of::<Run>()
        + text.as_ref().map_or(0, String::len)
        + change.font.name.as_ref().map_or(0, String::len);
    if bytes > limits.max_staged_bytes() {
        return Err(write::staged_limit(bytes, limits.max_staged_bytes()));
    }
    Ok((text, change.font))
}

fn refusal(err: litchi_xls::sheet_features::edit::Error, props: &Props<'_>) -> Error {
    let error = native(err);
    let failed = if error.message().contains("font color is outside") {
        Some(K::Color)
    } else if error.message().contains("phonetic text") {
        Some(K::Text)
    } else {
        None
    };
    if let Some((key, _)) = props.iter().find(|(k, _)| {
        let Some((i, _)) = TABLE.lookup(k.as_str()) else {
            return false;
        };
        match failed {
            Some(key) => i == key as usize,
            None => error.code() == Code::UnsupportedCapability && i != K::Text as usize,
        }
    }) {
        return Error::new(Code::UnsupportedProperty, error.message().to_owned())
            .with_property_wire(key.as_str());
    }
    error
}

pub(super) fn set(
    file: &Xls,
    sheet: usize,
    run: &Run,
    index: usize,
    props: &Props<'_>,
    limits: &SemanticLimits,
) -> Result<WriteCommit> {
    let (text, font) = admit(props, Operation::Set, limits)?;
    let mut edit = file.feature_edit(limits.max_snapshot_bytes())?;
    edit.edit_text_run(
        sheet,
        run.reference()?,
        RunEdit::Set {
            index,
            text: text.as_deref(),
            font: &font,
        },
    )
    .map_err(|e| refusal(e, props))?;
    let commit = file.publish_features(edit.commit().map_err(native)?, limits)?;
    if text.is_none() {
        return Ok(commit);
    }
    let key = props
        .iter()
        .find(|(k, _)| k.eq_ignore_ascii_case("text"))
        .map_or("text", |(k, _)| k.as_str());
    commit.follow_table_cell(sheet, run.reference()?, Some(key), limits)
}

pub(super) fn add(
    file: &Xls,
    parent: &Node<'_>,
    node: &NewNode<'_>,
    limits: &SemanticLimits,
) -> Result<(WriteCommit, Path<'static>)> {
    let (Item::Cell(cell), Some(at)) = (parent.item(), parent.cell_ref()) else {
        return Err(Error::new(
            Code::UnsupportedType,
            "add an XLS run under a cell",
        ));
    };
    let sheet = parent.sheet_position();
    let invalid = || Error::new(Code::InvalidArgument, "place a run within its parent cell");
    let index = match node.placement() {
        None | Some(Placement::End) => None,
        Some(Placement::Start) => Some(0),
        Some(Placement::Position(index)) => Some(index.get()),
        Some(Placement::Before(path) | Placement::After(path)) => {
            let anchor = crate::path::resolve::get(&Nav::new(file), path)?;
            let Item::Feature(feature) = anchor.item() else {
                return Err(invalid());
            };
            if sheet != anchor.sheet_position()
                || !matches!(&feature.data, Data::Run(run) if run.at == at)
            {
                return Err(invalid());
            }
            Some(
                feature.index as usize
                    + usize::from(matches!(node.placement(), Some(Placement::After(_)))),
            )
        },
        Some(Placement::Into(..)) => return Err(invalid()),
    };
    let (text, font) = admit(node.props(), Operation::Add, limits)?;
    let text =
        text.ok_or_else(|| Error::new(Code::InvalidArgument, "adding a run requires text"))?;
    let mut edit = file.feature_edit(limits.max_snapshot_bytes())?;
    let reference = Reference::new(at.row(), at.column())?;
    let placed = edit
        .edit_text_run(
            sheet,
            reference,
            RunEdit::Insert {
                index,
                text: &text,
                font: &font,
            },
        )
        .map_err(|e| refusal(e, node.props()))?;
    let path = Path::from_steps([
        Step::new("sheet").with(Predicate::Index(Position::new(sheet))),
        Step::new(cell.label().as_str().to_owned()),
        Step::new("run").with(Predicate::Index(Position::new(placed))),
    ]);
    Ok((
        file.publish_features(edit.commit().map_err(native)?, limits)?
            .follow_table_cell(sheet, reference, Some("text"), limits)?,
        path,
    ))
}
