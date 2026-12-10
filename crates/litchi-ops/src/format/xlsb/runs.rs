//! Rich-text children over the UTF-16 run boundaries of an inline or shared string.

use super::{
    Xlsb,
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
use crate::value::{Color, ColorContext, Length, LengthSpec, ValueType};
use litchi_xlsb::{
    package::{SharedString, styles_table::StylesTable},
    styles::Font,
};
use std::borrow::Cow;

pub(super) const PROPS: &[PropSpec] = &[
    {
        let mut p = PropSpec::new("text", ValueType::Text);
        p.access.get = true;
        p.access.set = true;
        p
    },
    PropSpec::new("bold", ValueType::Bool),
    PropSpec::new("italic", ValueType::Bool),
    PropSpec::new("strike", ValueType::Bool),
    PropSpec::new("underline", ValueType::Bool),
    PropSpec::new("font", ValueType::Text),
    PropSpec::new("size", ValueType::Length(LengthSpec::FONT_SIZE)),
    PropSpec::new("color", ValueType::Color(ColorContext::Spreadsheet)),
];
#[derive(Clone)]
pub(crate) struct Run {
    pub(super) row: u32,
    pub(super) column: u32,
    pub(super) text: String,
    font: Option<Font>,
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
            _ => return None,
        })
    }
}

fn spans(
    string: &SharedString,
    styles: &StylesTable,
    row: u32,
    column: u32,
) -> Result<Vec<Feature>> {
    Ok(string
        .text_runs()?
        .into_iter()
        .enumerate()
        .map(|(index, (text, font))| Feature {
            kind: Kind::Run,
            index: index as u32,
            data: Data::Run(Box::new(Run {
                row,
                column,
                text: text.to_owned(),
                font: font.and_then(|id| styles.get_font(usize::from(id)).cloned()),
            })),
        })
        .collect())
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
    let read = |s: &SharedString, styles: &StylesTable| spans(s, styles, cell.row(), cell.column());
    match &handle {
        SheetHandle::Eager { .. } => {
            let book = handle.eager()?;
            let s = cell
                .rich_string()
                .or_else(|| index.and_then(|i| book.shared_strings().get(i)));
            match s {
                Some(s) => read(s, book.styles()),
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
                Some(s) if !s.runs.is_empty() => read(s, &*sheet.styles()?),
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
        for (k, v) in props.iter() {
            if !k.as_str().eq_ignore_ascii_case("text") {
                return Err(Error::new(
                    Code::UnsupportedProperty,
                    "the XLSB run setter accepts text",
                )
                .with_property_wire(k.as_str().to_owned()));
            }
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
        if let Some(text) = change {
            edit.set_run_text(
                litchi_xlsb::cell_values::Reference::new(run.row, run.column)?,
                f.index as usize,
                text,
            )?;
        }
        super::write::Commit::from_cell_native(
            self,
            edit.commit()?,
            sheet,
            native_limits,
            limits.max_snapshot_bytes(),
            1,
        )
        .map(Some)
    }
}
