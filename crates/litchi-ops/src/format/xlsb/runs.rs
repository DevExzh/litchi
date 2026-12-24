//! Rich-text children over the UTF-16 run boundaries of an inline or shared string.

use super::{
    Xlsb,
    feature_write::table::headers::Headers,
    features::{Data, Feature},
    node::{CellState, Node},
    owner::SheetHandle,
    spec::Kind,
};
use crate::error::{Code, Error, Result};
use crate::node::{
    Value,
    spec::{GapSpec, PropSpec},
};
use crate::path::navigate::{Lookup, Select};
use crate::value::{Color, Length, ValueType};
use litchi_xlsb::{
    package::{SharedString, styles_table::StylesTable},
    styles::Font,
};
use std::borrow::Cow;

const fn run_font_prop(name: &'static str, index: usize) -> PropSpec {
    let mut prop = super::spec::CELL_WRITE_PROPS[index];
    prop.name = name;
    prop.access.add = false;
    prop
}

pub(super) static PROPS: &[PropSpec] = &[
    {
        let mut p = PropSpec::new("text", ValueType::Text);
        p.access.set = true;
        p
    },
    run_font_prop("bold", 3),
    run_font_prop("italic", 4),
    PropSpec::new("strike", ValueType::Bool),
    PropSpec::new("underline", ValueType::Bool),
    run_font_prop("font", 7),
    run_font_prop("size", 8),
    run_font_prop("color", 9),
    run_font_prop("superscript", 29),
    run_font_prop("subscript", 30),
];

#[derive(Clone)]
pub(crate) struct Run {
    pub(super) row: u32,
    pub(super) column: u32,
    pub(super) text: String,
    font: Option<Font>,
    script: u16,
}
impl Run {
    pub(super) fn value(&self, index: usize) -> Option<Value<'_>> {
        if index == 0 {
            return Some(Value::Text(Cow::Borrowed(&self.text)));
        }
        let index = index.checked_sub(1)?;
        let f = self.font.as_ref()?;
        Some(match index {
            0 => Value::Bool(f.bold),
            1 => Value::Bool(f.italic),
            2 => Value::Bool(f.strike),
            3 => Value::Bool(f.underline),
            4 => Value::Text(Cow::Borrowed(&f.name)),
            5 => Value::Length(Length::from_emu((f.size * 12700.0).round() as i64)),
            6 => {
                let [a, r, g, b] = f.color?.to_be_bytes();
                Value::Color(Color::rgba(r, g, b, a))
            },
            7 if self.script == 1 => Value::Bool(true),
            8 if self.script == 2 => Value::Bool(true),
            _ => return None,
        })
    }
}

fn spans(
    string: &SharedString,
    styles: &StylesTable,
    row: u32,
    column: u32,
    details: &dyn Fn(u16) -> Result<Option<litchi_xlsb::styles::FontDetails>>,
) -> Result<Vec<Feature>> {
    string
        .text_runs()?
        .into_iter()
        .enumerate()
        .map(|(index, (text, font))| {
            Ok(Feature {
                kind: Kind::Run,
                index: index as u32,
                data: Data::Run(Box::new(Run {
                    row,
                    column,
                    text: text.to_owned(),
                    script: font
                        .map(details)
                        .transpose()?
                        .flatten()
                        .map_or(0, |d| d.script),
                    font: font.and_then(|id| styles.get_font(usize::from(id)).cloned()),
                })),
            })
        })
        .collect()
}

/// A count needs the UTF-16 run boundaries, but no font or text copies.
pub(super) fn count(node: &Node<'_>) -> Result<usize> {
    let Some(CellState::Stored(cell)) = node.cell_state()? else {
        return Ok(0);
    };
    if let Some(s) = cell.rich_string() {
        return Ok(s.text_runs()?.len());
    }
    let Some(index) = cell.shared_string_index() else {
        return Ok(0);
    };
    let Some(handle) = SheetHandle::at(node.file(), node.sheet_position())? else {
        return Ok(0);
    };
    let shared;
    let string = match &handle {
        SheetHandle::Eager { .. } => handle.eager()?.shared_strings().get(index),
        SheetHandle::Source { sheet, .. } => {
            shared = sheet.shared_strings()?;
            shared.get(index)
        },
    };
    Ok(string
        .map(SharedString::text_runs)
        .transpose()?
        .map_or(0, |runs| runs.len()))
}

pub(super) fn list(node: &Node<'_>) -> Result<Vec<Feature>> {
    let Some(CellState::Stored(cell)) = node.cell_state()? else {
        return Ok(Vec::new());
    };
    if cell.rich_string().is_none() && cell.shared_string_index().is_none() {
        return Ok(Vec::new());
    }
    let Some(handle) = SheetHandle::at(node.file(), node.sheet_position())? else {
        return Ok(Vec::new());
    };
    let index = cell.shared_string_index();
    let (row, column) = (cell.row(), cell.column());
    match &handle {
        SheetHandle::Eager { .. } => {
            let book = handle.eager()?;
            let s = cell
                .rich_string()
                .or_else(|| index.and_then(|i| book.shared_strings().get(i)));
            match s {
                Some(s) => spans(s, book.styles(), row, column, &|id| {
                    Ok(book.style_details().font(usize::from(id)))
                }),
                None => Ok(Vec::new()),
            }
        },
        SheetHandle::Source { sheet, .. } => {
            let shared = if index.is_some() {
                Some(sheet.shared_strings()?)
            } else {
                None
            };
            let s = cell
                .rich_string()
                .or_else(|| index.and_then(|i| shared.as_ref()?.get(i)));
            match s {
                Some(s) if !s.runs.is_empty() => spans(s, &*sheet.styles()?, row, column, &|id| {
                    sheet.run_font_details(id).map_err(Error::from)
                }),
                _ => Ok(Vec::new()),
            }
        },
    }
}

pub(super) fn lookup<'f>(
    file: &'f Xlsb,
    node: &Node<'f>,
    select: Select<'_>,
) -> Result<Lookup<Node<'f>, GapSpec>> {
    let runs = list(node)?;
    let i = match select {
        Select::None => Some(0),
        Select::Ordinal(n) => Some(n.get()),
        Select::Last => runs.len().checked_sub(1),
        _ => return Ok(Lookup::NotApplicable),
    };
    Ok(i.and_then(|i| runs.into_iter().nth(i))
        .map_or(Lookup::Missing, |run| {
            Lookup::Found(Node::new_feature(file, node.sheet_position(), run))
        }))
}

impl Xlsb {
    pub(super) fn try_set_run(
        &self,
        target: &crate::target::TargetArg<'_>,
        props: &crate::Props<'_>,
        limits: &crate::transaction::SemanticLimits,
    ) -> Result<Option<super::write::Commit>> {
        let Some(path) = target.path() else {
            return Ok(None);
        };
        if !path
            .path()
            .steps()
            .last()
            .is_some_and(|s| matches!(s.name(), "run" | "r"))
        {
            return Ok(None);
        }
        let node = crate::path::resolve::get(&super::Nav::new(self), path)?;
        let super::node::Item::Feature(f) = node.item() else {
            return Ok(None);
        };
        let Data::Run(run) = &f.data else {
            return Ok(None);
        };
        let mut change = None;
        let mut spelling = "text";
        let mut font = crate::Props::new();
        for (k, v) in props.iter() {
            if !k.as_str().eq_ignore_ascii_case("text") {
                font.push(k.reborrow(), v.reborrow());
                continue;
            }
            spelling = k.as_str();
            if change
                .replace(
                    v.as_text().ok_or_else(|| {
                        Error::new(Code::InvalidValue, "run text must be a string")
                    })?,
                )
                .is_some()
            {
                return Err(Error::new(
                    Code::InvalidArgument,
                    "run text was supplied twice",
                ));
            }
        }
        let font = super::write::cell::run_font(&font, limits)?;
        if change == Some("") && !font.is_empty() {
            return Err(Error::new(
                Code::InvalidArgument,
                "cannot format a removed rich-text run",
            ));
        }
        let sheet = node.sheet_position();
        let source = super::write::package_from_editor(self.editor_for_write()?);
        let native_limits = litchi_xlsb::cell_values::TransferLimits::new(
            limits.max_snapshot_bytes(),
            limits.max_expanded_targets(),
            1,
            limits.max_snapshot_bytes(),
        );
        let mut edit = source
            .edit_cell_values_with_options(
                sheet,
                litchi_xlsb::cell_values::EditOptions::new().transfer_limits(native_limits),
            )?
            .resolve()?
            .ok_or_else(|| Error::new(Code::PathNotFound, "missing worksheet"))?;
        let reference = litchi_xlsb::cell_values::Reference::new(run.row, run.column)?;
        if !font.is_empty() {
            edit.set_run_format(reference, f.index as usize, &font)?;
        }
        if let Some(text) = change {
            edit.set_run_text(reference, f.index as usize, text)?;
        }
        let maximum = limits.max_snapshot_bytes();
        let commit = super::write::Commit::from_cell_native(
            self,
            edit.commit()?,
            sheet,
            native_limits,
            maximum,
            1,
        )?;
        if change.is_none() {
            return Ok(Some(commit));
        }
        Headers::follow(self, commit, (sheet, reference), spelling, maximum).map(Some)
    }
}
