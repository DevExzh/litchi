//! Run children of BIFF8 shared-string cells.

use super::feature_write::native;
use super::features::{Data, Feature};
use super::node::{CellState, Item, Node};
use super::spec::{CellSetter, Kind};
use super::write::{self, WriteCommit};
use super::{Nav, Xls};
use crate::error::{Code, Error, Result};
use crate::node::{Value, spec::PropSpec};
use crate::registry::{Access, Alias, Constraint, Entry, Operation, Table};
use crate::transaction::SemanticLimits;
use crate::value::{Color, ColorContext, Length, LengthSpec, Scalar, ValueType};
use crate::{NewNode, Placement, Props};
use litchi_core::Position;
use litchi_core::selector::{CellRef, Path, Predicate, Step};
use litchi_core::sheet::CellValue;
use litchi_xls::cell_values::Reference;
use litchi_xls::sheet_features::edit::{CellAppearance, FontChange, RunEdit};
use litchi_xls::{Font, FontEscapement};
use std::borrow::Cow;

const fn prop(name: &'static str, ty: ValueType) -> Entry<&'static str> {
    Entry {
        spec: PropSpec::new(name, ty),
        access: Access::SetAndAdd(name),
        constraint: Constraint::None,
        clear: matches!(ty, ValueType::Bool),
    }
}

pub(crate) const TABLE: Table<&str, 8, 7> = Table::new(
    [
        prop("text", ValueType::Text),
        prop("bold", ValueType::Bool),
        prop("italic", ValueType::Bool),
        prop("superscript", ValueType::Bool),
        prop("subscript", ValueType::Bool),
        prop("size", ValueType::Length(LengthSpec::FONT_SIZE)),
        prop("color", ValueType::Color(ColorContext::Spreadsheet)),
        prop("font", ValueType::Text),
    ],
    [
        Alias {
            name: "font.bold",
            entry: 1,
        },
        Alias {
            name: "font.italic",
            entry: 2,
        },
        Alias {
            name: "font.size",
            entry: 5,
        },
        Alias {
            name: "fontsize",
            entry: 5,
        },
        Alias {
            name: "font.color",
            entry: 6,
        },
        Alias {
            name: "font.name",
            entry: 7,
        },
        Alias {
            name: "fontname",
            entry: 7,
        },
    ],
);
pub(super) const PROPS: &[PropSpec] = &TABLE.readable();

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
        let key = PROPS.get(index)?.name;
        if key == "text" {
            return Some(Value::Text(Cow::Borrowed(&self.text)));
        }
        let f = self.font.as_ref()?;
        Some(match key {
            "bold" => return f.is_bold().then_some(Value::Bool(true)),
            "italic" => return f.is_italic().then_some(Value::Bool(true)),
            "superscript" => {
                return (f.escapement() == FontEscapement::Superscript)
                    .then_some(Value::Bool(true));
            },
            "subscript" => {
                return (f.escapement() == FontEscapement::Subscript).then_some(Value::Bool(true));
            },
            "font" => Value::Text(Cow::Borrowed(f.name())),
            "size" => Value::Length(Length::from_emu(i64::from(f.height_twips()) * 635)),
            "color" => Value::Color(self.color?),
            _ => return None,
        })
    }
}

pub(super) fn spans<'a>(node: &'a Node<'_>) -> Result<Vec<(&'a str, u16)>> {
    let CellState::Stored(cell) = node.cell_state()? else {
        return Ok(Vec::new());
    };
    let CellValue::String(text) = cell.value else {
        return Ok(Vec::new());
    };
    let book = node.file().owner();
    if let Some(source) = book.source_workbook() {
        return Ok(source.shared_string_runs(cell.sst, text, cell.xf)?);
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
                .and_then(|f| styles.palette().color(f.color_index()))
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
    for (key, value) in props.iter() {
        let (_, entry) = TABLE.resolve(key.as_str())?;
        if entry.spec.name == "size" && !write::exact_font_size(value) {
            return Err(Error::new(
                Code::InvalidValue,
                "XLS size must be in whole twips",
            ));
        }
        entry.prepare(op, value, |key, scalar| {
            let scalar = scalar.unwrap_or(Scalar::Bool(false));
            let setter = match (key, &scalar) {
                ("text", Scalar::Text(s)) if text.is_none() => {
                    write::validate_cell_text(s)?;
                    text = Some((*s).to_owned());
                    return Ok(());
                },
                ("superscript" | "subscript", Scalar::Bool(on))
                    if change.font.escapement.is_none() =>
                {
                    change.font.escapement = Some(if !on {
                        FontEscapement::Normal
                    } else if key == "superscript" {
                        FontEscapement::Superscript
                    } else {
                        FontEscapement::Subscript
                    });
                    return Ok(());
                },
                ("bold", _) => CellSetter::Bold,
                ("italic", _) => CellSetter::Italic,
                ("size", _) => CellSetter::FontSize,
                ("color", _) => CellSetter::FontColor,
                ("font", _) => CellSetter::FontName,
                _ => {
                    return Err(Error::new(
                        Code::InvalidArgument,
                        "duplicate or conflicting XLS run properties",
                    )
                    .with_property_wire(key));
                },
            };
            write::stage_format(&mut change, setter, Some(scalar))
        })?;
    }
    let bytes = size_of::<Run>()
        + text.as_ref().map_or(0, String::len)
        + change.font.name.as_ref().map_or(0, String::len);
    if bytes > limits.max_staged_bytes() {
        return Err(write::staged_limit(bytes, limits.max_staged_bytes()));
    }
    Ok((text, change.font))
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
    .map_err(native)?;
    file.publish_features(edit.commit().map_err(native)?, limits)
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
        .map_err(native)?;
    let path = Path::from_steps([
        Step::new("sheet").with(Predicate::Index(Position::new(sheet))),
        Step::new(cell.label().as_str().to_owned()),
        Step::new("run").with(Predicate::Index(Position::new(placed))),
    ]);
    Ok((
        file.publish_features(edit.commit().map_err(native)?, limits)?,
        path,
    ))
}
