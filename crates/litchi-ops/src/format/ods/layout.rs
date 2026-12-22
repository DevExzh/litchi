//! Worksheet layout properties, shared by navigation and edits.

use std::borrow::Cow;

use super::{Ods, OdsOwner, feature_write, features, settings, write};
use crate::error::{Code, Error, Result};
use crate::format::workbook::spec as workbook;
use crate::node::{Value, spec::PropSpec};
use crate::props::{PropValue, Props};
use crate::registry::{Access, Constraint, Entry, Operation, Table};
use crate::value::{ColorContext, Length, Scalar, Tokens, ValueType};
use litchi_core::FileFormat;
use litchi_ods::advanced::sheet_features::{
    self as sf,
    layout::{Layout, Styles, Target},
};

#[derive(Clone, Copy)]
enum Key {
    Name,
    Zoom,
    Freeze,
    Hidden,
    TabColor,
    Direction,
    Protect,
    Print,
    Size,
    Optimal,
    DefaultStyle,
    Grid,
}
use Key::{
    DefaultStyle, Direction, Freeze, Grid, Hidden, Name, Optimal, Print, Protect, Size, TabColor,
    Zoom,
};

const fn entry(name: &'static str, ty: ValueType, key: Key) -> Entry<Key> {
    Entry {
        spec: PropSpec::new(name, ty),
        access: match key {
            Name | Hidden | TabColor | Size | Optimal | DefaultStyle => Access::SetAndAdd(key),
            _ => Access::Set(key),
        },
        constraint: match key {
            Name | DefaultStyle => Constraint::NotEmpty,
            Zoom => Constraint::Int { min: 10, max: 400 },
            Size => Constraint::Length {
                min: Length::from_emu(1),
                max: Length::from_emu(i32::MAX as i64),
            },
            _ => Constraint::None,
        },
        clear: matches!(key, DefaultStyle | TabColor),
    }
}
static DIRECTION: Tokens = Tokens::new("direction", &["rtl", "ltr"], &[]);
static SHEET: Table<Key, 11, 0> = Table::new(
    [
        entry("name", ValueType::Text, Name),
        entry("zoom", ValueType::Int, Zoom),
        entry("gridlines", ValueType::Bool, Grid),
        Entry::read(PropSpec::new("headings", ValueType::Bool)),
        entry("freeze", ValueType::Text, Freeze),
        entry(
            "tabColor",
            ValueType::Color(ColorContext::Spreadsheet),
            TabColor,
        ),
        entry("hidden", ValueType::Bool, Hidden),
        Entry::read(workbook::SHEET_PROPS[2]),
        entry("direction", ValueType::Token(&DIRECTION), Direction),
        entry("protect", ValueType::Bool, Protect),
        entry("printArea", ValueType::Text, Print),
    ],
    [],
);

#[inline(never)]
pub(super) fn is_sheet_key(key: &str) -> bool {
    SHEET
        .lookup(key)
        .is_some_and(|(_, entry)| entry.readable().access.set)
}

const fn line(size: &'static str, add: bool) -> Table<Key, 4, 0> {
    const fn prop(name: &'static str, ty: ValueType, key: Key, add: bool) -> Entry<Key> {
        let mut e = entry(name, ty, key);
        if !add {
            e.access = Access::Set(key);
        }
        e
    }
    Table::new(
        [
            prop(size, workbook::ROW_PROPS[0].ty, Size, add),
            prop("hidden", ValueType::Bool, Hidden, add),
            prop("autofit", ValueType::Bool, Optimal, add),
            prop("style", ValueType::Text, DefaultStyle, add),
        ],
        [],
    )
}
static ROW: Table<Key, 4, 0> = line("height", true);
static COLUMN: Table<Key, 4, 0> = line("width", false);
pub(super) static SHEET_PROPS: &[PropSpec] = &SHEET.readable();
pub(super) static ROW_PROPS: &[PropSpec] = &ROW.readable();
pub(super) static COLUMN_PROPS: &[PropSpec] = &COLUMN.readable();

impl super::node::Node<'_> {
    pub(crate) fn dump_omits_layout(&self) -> Result<bool> {
        let sheet = self.sheet()?;
        Ok(self
            .file()
            .layout_index()
            .is_some_and(|idx| idx.has_line_attributes(self.sheet_position() as usize))
            || sheet
                .rows
                .iter()
                .any(|r| r.style_name.is_some() || r.default_cell_style_name.is_some()))
    }
}

impl Ods {
    pub(super) fn layout_index(&self) -> Option<&litchi_ods::worksheet::LayoutIndex> {
        Some(match self.owner() {
            OdsOwner::Eager { workbook, .. } => workbook.layout_index(),
            #[cfg(any(unix, windows))]
            OdsOwner::Source { spreadsheet, .. } => spreadsheet.layout_index().ok()?,
            OdsOwner::Flat(flat) => flat.layout_index(),
        })
    }

    fn layout_style(&self, target: Target, name: Option<&str>) -> Option<&Layout> {
        let name = name?;
        self.cache()
            .layout
            .get_or_init(|| Styles::read(self.format_xml().ok()?).ok())
            .as_ref()?
            .get(target, name)
    }

    pub(super) fn layout_value(
        &self,
        sheet: u32,
        target: Target,
        index: usize,
    ) -> Option<Value<'_>> {
        let s = sheet as usize;
        let sheets = self.worksheets().ok()?;
        let data = sheets.get(s)?;
        if target == Target::Sheet {
            match index {
                0 => return Some(Value::Text(Cow::Borrowed(&data.name))),
                1..=4 => return settings::sheet_value(self.calc_view()?, &data.name, index),
                _ => {},
            }
        }
        let layout = self.layout_index()?;
        let (name, hidden, default) = match target {
            Target::Sheet => {
                let style = self.layout_style(target, data.style_name.as_deref());
                return Some(match index {
                    5 => features::color(style?.tab_color.as_deref()?)?,
                    6 => Value::Bool(style?.hidden?),
                    7 if style?.hidden? => Value::Token("hidden"),
                    8 if style?.rtl? => Value::Token("rtl"),
                    9 => Value::Bool(layout.sheet(s).0?),
                    10 => Value::Text(Cow::Owned(features::ranges(&sf::layout::print_ranges(
                        layout.sheet(s).1?,
                    )?))),
                    _ => return None,
                });
            },
            Target::Row(row) => {
                let i = self.cache().rows(sheets, s).ok()?.physical(row as usize);
                let row = data.rows.get(i)?;
                (
                    row.style_name.as_deref(),
                    layout.row_hidden(s, i),
                    row.default_cell_style_name.as_deref(),
                )
            },
            Target::Column(col) => {
                let (name, hidden) = layout.column(s, col as usize);
                (name, hidden, self.column_default(s, col as usize).ok()?)
            },
        };
        Some(match index {
            0 => Value::Length(Length::from_emu(
                (self.layout_style(target, name)?.size_cm? * 360_000.).round() as i64,
            )),
            1 if hidden => Value::Bool(true),
            2 => Value::Bool(self.layout_style(target, name)?.optimal?),
            3 => Value::Text(Cow::Borrowed(default?)),
            _ => return None,
        })
    }
}

#[derive(Default)]
pub(super) struct Changes {
    pub(super) name: Option<String>,
    layout: Layout,
    view: sf::ViewChange,
}

impl Changes {
    pub(super) fn parse(
        file: &Ods,
        target: Target,
        props: &Props<'_>,
        op: Operation,
    ) -> Result<Self> {
        let mut changes = Self::default();
        let edit = &mut changes.layout;
        for (key, value) in props.iter() {
            let name = key.as_str();
            let (_, entry) = match target {
                Target::Sheet => SHEET.resolve(name),
                Target::Row(_) => ROW.resolve(name),
                Target::Column(_) => COLUMN.resolve(name),
            }
            .map_err(|e| {
                e.with_format(FileFormat::Ods)
                    .with_property_wire(name.to_owned())
            })?;
            let value = match (entry.spec.name, value.as_text()) {
                ("style" | "tabColor", Some("")) => &PropValue::Null,
                ("tabColor", Some(s)) if s.eq_ignore_ascii_case("none") => &PropValue::Null,
                _ => value,
            };
            entry
                .prepare(op, value, |k, v| {
                    match (k, v) {
                        (Name, Some(Scalar::Text(s))) => changes.name = Some(s.to_owned()),
                        (Hidden, Some(Scalar::Bool(b))) => edit.hidden = Some(b),
                        (TabColor, Some(Scalar::Color(c))) => {
                            edit.tab_color = Some(feature_write::rgb("tabColor", &c)?)
                        },
                        (TabColor, None) => edit.tab_color = Some(String::new()),
                        (Direction, Some(Scalar::Token(s))) => edit.rtl = Some(s == "rtl"),
                        (Protect, Some(Scalar::Bool(b))) => edit.protected = Some(b),
                        (Print, Some(Scalar::Text(s))) => {
                            edit.print = Some(if s.eq_ignore_ascii_case("none") {
                                Vec::new()
                            } else {
                                feature_write::parse_ranges("printArea", s)?
                            })
                        },
                        (Size, Some(Scalar::Length(l))) => {
                            edit.size_cm = Some(l.emu() as f64 / 360_000.)
                        },
                        (Optimal, Some(Scalar::Bool(b))) => edit.optimal = Some(b),
                        (DefaultStyle, Some(Scalar::Text(s))) => {
                            edit.default_style = Some(s.to_owned());
                        },
                        (DefaultStyle, None) => edit.default_style = Some(String::new()),
                        (Zoom, Some(Scalar::Int(n))) => changes.view.zoom = Some(n as u16),
                        (Grid, Some(Scalar::Bool(b))) => changes.view.grid = Some(b),
                        (Freeze, Some(Scalar::Text(s))) => {
                            changes.view.freeze = Some(
                                if s.is_empty()
                                    || s.eq_ignore_ascii_case("none")
                                    || s.eq_ignore_ascii_case("false")
                                {
                                    (0, 0)
                                } else {
                                    let (y, x) = feature_write::parse_cell(s).ok_or_else(|| {
                                        Error::new(
                                            Code::InvalidValue,
                                            "freeze expects a cell or none",
                                        )
                                    })?;
                                    (x, y)
                                },
                            )
                        },
                        _ => {
                            return Err(Error::new(
                                Code::InvalidValue,
                                "invalid ODS layout property",
                            ));
                        },
                    }
                    Ok(())
                })
                .map_err(|e| e.with_format(FileFormat::Ods))?;
        }
        if file.flat_bytes().is_some() && changes.view != sf::ViewChange::default() {
            return Err(Error::new(
                Code::UnsupportedCapability,
                "Calc view edits require a packaged ODS file",
            )
            .with_format(FileFormat::Ods));
        }
        Ok(changes)
    }

    pub(super) fn check_visibility(&self, file: &Ods, position: usize) -> Result<()> {
        if self.layout.hidden == Some(true)
            && !file.worksheets()?.iter().enumerate().any(|(i, sheet)| {
                i != position
                    && file
                        .layout_style(Target::Sheet, sheet.style_name.as_deref())
                        .and_then(|s| s.hidden)
                        != Some(true)
            })
        {
            return Err(Error::new(
                Code::InvalidArgument,
                "at least one ODS sheet must stay visible",
            )
            .with_property_wire("hidden")
            .with_format(FileFormat::Ods));
        }
        Ok(())
    }

    pub(super) fn apply(
        &self,
        edit: &mut litchi_ods::document::Edit,
        sheet: &str,
        target: Target,
    ) -> Result<()> {
        if self.layout != Layout::default() {
            edit.set_layout(sheet, target, &self.layout).map_err(|e| {
                write::odf_leaf(
                    e,
                    if self.layout.default_style.is_some() {
                        Code::InvalidValue
                    } else {
                        Code::UnsupportedCapability
                    },
                )
            })?;
        }
        if self.view != sf::ViewChange::default() {
            edit.set_sheet_view(sheet, &self.view)
                .map_err(|e| write::odf_leaf(e, Code::UnsupportedCapability))?;
        }
        Ok(())
    }
}
