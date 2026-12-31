//! Worksheet layout properties, shared by navigation and edits.

mod outline;

use std::borrow::Cow;

use super::{Ods, OdsOwner, feature_write, features, settings, write};
use crate::error::{Code, Error, Result};
use crate::format::workbook::spec as workbook;
use crate::node::{Value, spec::PropSpec};
use crate::props::{PropValue, Props};
use crate::registry::{Access, Alias, Constraint, Entry, Operation, Table};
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
    Outline,
    Collapsed,
    Band(bool, bool),
    Filter,
}
use Key::{
    Band, Collapsed, DefaultStyle, Direction, Freeze, Grid, Hidden, Name, Optimal, Outline, Print,
    Protect, Size, TabColor, Zoom,
};

const fn entry(name: &'static str, ty: ValueType, key: Key) -> Entry<Key> {
    Entry {
        spec: PropSpec::new(name, ty),
        access: match key {
            Name | Hidden | TabColor | Size | Optimal | DefaultStyle | Key::Filter => {
                Access::SetAndAdd(key)
            },
            _ => Access::Set(key),
        },
        constraint: match key {
            Name | DefaultStyle => Constraint::NotEmpty,
            Outline => Constraint::Int { min: 0, max: 7 },
            Zoom => Constraint::Int { min: 10, max: 400 },
            Size => Constraint::Length {
                min: Length::from_emu(1),
                max: Length::from_emu(i32::MAX as i64),
            },
            _ => Constraint::None,
        },
        clear: matches!(
            key,
            DefaultStyle | TabColor | Outline | Collapsed | Band(..) | Key::Filter
        ),
    }
}
static DIRECTION: Tokens = Tokens::new("direction", &["rtl", "ltr"], &[]);
static SHEET: Table<Key, 16, 0> = Table::new(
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
        entry("printTitleRows", ValueType::Text, Band(true, false)),
        entry("printTitleCols", ValueType::Text, Band(false, false)),
        entry("rowGroups", ValueType::Text, Band(true, true)),
        entry("colGroups", ValueType::Text, Band(false, true)),
        entry("autoFilter", ValueType::Text, Key::Filter),
    ],
    [],
);

#[inline(never)]
pub(super) fn is_sheet_key(key: &str) -> bool {
    SHEET
        .lookup(key)
        .is_some_and(|(_, entry)| entry.readable().access.set)
}

const fn line(size: &'static str, add: bool) -> Table<Key, 7, 1> {
    const fn prop(name: &'static str, ty: ValueType, key: Key, add: bool) -> Entry<Key> {
        let mut e = entry(name, ty, key);
        if !add {
            e.access = Access::Set(key);
        }
        e
    }
    let mut outline = entry("outline", ValueType::Int, Outline);
    outline.spec.access.get = false;
    Table::new(
        [
            prop(size, workbook::ROW_PROPS[0].ty, Size, add),
            prop("hidden", ValueType::Bool, Hidden, add),
            prop("autofit", ValueType::Bool, Optimal, add),
            prop("style", ValueType::Text, DefaultStyle, add),
            entry("outlineLevel", ValueType::Int, Outline),
            entry("collapsed", ValueType::Bool, Collapsed),
            outline,
        ],
        [Alias {
            name: "group",
            entry: 6,
        }],
    )
}
static ROW: Table<Key, 7, 1> = line("height", true);
static COLUMN: Table<Key, 7, 1> = line("width", false);
pub(super) static SHEET_PROPS: &[PropSpec] = &SHEET.readable();
pub(super) static ROW_PROPS: &[PropSpec] = &ROW.readable();
pub(super) static COLUMN_PROPS: &[PropSpec] = &COLUMN.readable();

impl super::node::Node<'_> {
    pub(crate) fn dump_hidden(&self) -> Result<bool> {
        self.file().finish(|| {
            Ok(self
                .file()
                .layout_style(Target::Sheet, self.sheet()?.style_name.as_deref())
                .and_then(|style| style.hidden)
                == Some(true))
        })
    }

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

    pub(super) fn structural_error(
        &self,
        error: litchi_odf_common::Error,
        key: Option<&str>,
    ) -> Error {
        if let litchi_odf_common::Error::Core(litchi_core::Error::Unsupported(reason)) = &error
            && reason == sf::drawing::UNUSUAL_PREFIXES
        {
            return match key {
                Some(key) => unsupported(key, reason),
                None => Error::new(Code::UnsupportedCapability, sf::drawing::UNUSUAL_PREFIXES)
                    .with_format(FileFormat::Ods),
            };
        }
        let error = write::odf_leaf(error, Code::UnsupportedCapability);
        if let Some(key) = key
            && matches!(
                error.code(),
                Code::UnsupportedCapability | Code::DocumentProtected
            )
        {
            return unsupported(key, error.message());
        }
        if let Some(key) = key {
            error.with_property_wire(key)
        } else {
            error
        }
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
        if let Target::Row(at) | Target::Column(at) = target
            && index >= 4
        {
            let (level, collapsed) = layout.outline(s, matches!(target, Target::Row(_)), at)?;
            return match index {
                4 if level > 0 => Some(Value::from(level)),
                5 => Some(Value::Bool(collapsed)),
                _ => None,
            };
        }
        let (name, hidden, default) = match target {
            Target::Sheet => {
                if matches!(index, 11..=14) {
                    let rows = matches!(index, 11 | 13);
                    let groups = index >= 13;
                    return outline::value(layout.bands(s, rows)?, rows, groups);
                }
                let style = self.layout_style(target, data.style_name.as_deref());
                return Some(match index {
                    5 => features::color(style?.tab_color.as_deref()?)?,
                    6 => Value::Bool(style?.hidden?),
                    7 if style?.hidden? => Value::Token("hidden"),
                    8 if style?.rtl? => Value::Token("rtl"),
                    9 => Value::Bool(layout.sheet(s).0?),
                    15 => {
                        Value::Text(features::rect_label(layout.auto_filter(&data.name).0?).into())
                    },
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
pub(super) struct Changes<'a> {
    names: [Option<&'a str>; SHEET_PROPS.len()],
    pub(super) name: Option<String>,
    layout: Layout,
    view: sf::ViewChange,
    bands: [Option<sf::layout::Bands>; 2],
    titles: [Option<std::ops::Range<u32>>; 2],
    filter: Option<Option<sf::Rect>>,
    level: Option<u32>,
    collapsed: Option<bool>,
}

fn unsupported(key: &str, reason: &str) -> Error {
    Error::new(Code::UnsupportedProperty, reason.to_owned())
        .with_property_wire(key)
        .with_format(FileFormat::Ods)
}

impl<'a> Changes<'a> {
    pub(super) fn parse(
        file: &Ods,
        target: Target,
        props: &'a Props<'_>,
        op: Operation,
        sheet: usize,
    ) -> Result<Self> {
        let mut changes = Self::default();
        for (key, value) in props.iter() {
            let name = key.as_str();
            let (slot, entry) = match target {
                Target::Sheet => SHEET.resolve(name),
                Target::Row(_) => ROW.resolve(name),
                Target::Column(_) => COLUMN.resolve(name),
            }
            .map_err(|e| {
                e.with_format(FileFormat::Ods)
                    .with_property_wire(name.to_owned())
            })?;
            let slot = if matches!(entry.access, Access::Set(Outline)) {
                4
            } else {
                slot
            };
            if changes.names[slot].replace(name).is_some() {
                return Err(unsupported(name, "duplicate ODS layout assignment"));
            }
            let value = match (entry.spec.name, value.as_text()) {
                ("style" | "tabColor" | "autoFilter", Some("")) => &PropValue::Null,
                ("autoFilter", None) if matches!(value, PropValue::Bool(false)) => &PropValue::Null,
                ("autoFilter", _)
                    if matches!(value, PropValue::Bool(true))
                        || value
                            .as_text()
                            .is_some_and(|s| s.eq_ignore_ascii_case("true")) =>
                {
                    return Err(unsupported(name, "specify the ODS filter range explicitly"));
                },
                ("autoFilter", Some(s)) if s.eq_ignore_ascii_case("false") => &PropValue::Null,
                ("tabColor" | "autoFilter", Some(s)) if s.eq_ignore_ascii_case("none") => {
                    &PropValue::Null
                },
                _ => value,
            };
            entry
                .prepare(op, value, |k, v| {
                    let edit = &mut changes.layout;
                    match (k, v) {
                        (Key::Filter, Some(Scalar::Text(s))) => {
                            changes.filter =
                                Some(Some(feature_write::parse_rect(s).ok_or_else(|| {
                                    feature_write::invalid(
                                        "autoFilter",
                                        "expected an A1 filter range",
                                    )
                                })?))
                        },
                        (Key::Filter, None) => changes.filter = Some(None),
                        (Outline, Some(Scalar::Int(n))) => changes.level = Some(n as u32),
                        (Outline, None) => changes.level = Some(0),
                        (Collapsed, Some(Scalar::Bool(b))) => changes.collapsed = Some(b),
                        (Collapsed, None) => changes.collapsed = Some(false),
                        (Band(rows, groups), Some(Scalar::Text(s))) => {
                            changes.set_bands(file, sheet, rows, groups, s)?
                        },
                        (Band(rows, groups), None) => {
                            changes.set_bands(file, sheet, rows, groups, "")?
                        },
                        (Name, Some(Scalar::Text(s))) => changes.name = Some(s.to_owned()),
                        (Hidden, Some(Scalar::Bool(b))) => {
                            edit.hidden = Some(b);
                            edit.hidden_without_style = file.flat_bytes().is_some();
                        },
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
                .map_err(|e| e.with_property_wire(name).with_format(FileFormat::Ods))?;
        }
        if matches!(op, Operation::Set) {
            changes.resolve_bands(file, sheet, target)?;
            if let Some(cm) = changes.layout.size_cm
                && let Some(Value::Length(size)) = file.layout_value(sheet as u32, target, 0)
                // The wire value is rounded to a hundredth of a point.
                && matches!((cm * 360_000.).round() as i64, n if n == size.emu() || n % 127 == 0 && n.abs_diff(size.emu()) <= 63)
            {
                // A size alone fixes an automatic dimension. An explicit
                // autofit in the same command takes precedence in either order.
                let auto = file.layout_value(sheet as u32, target, 2);
                if changes.layout.optimal.is_some() || !matches!(auto, Some(Value::Bool(true))) {
                    changes.layout.size_cm = None;
                    if let Some(Value::Bool(flag)) = auto
                        && Some(flag) == changes.layout.optimal
                    {
                        changes.layout.optimal = None;
                    }
                }
            }
            if let Some(value) = changes.filter
                && let Some(idx) = file.layout_index()
            {
                let data = file
                    .worksheets()?
                    .get(sheet)
                    .ok_or_else(super::node::missing_sheet)?;
                let (original, complex) = idx.auto_filter(&data.name);
                if original.is_none() && complex {
                    return Err(unsupported(
                        changes.names[15].unwrap_or("autoFilter"),
                        "multiple ODS auto-filters on one sheet",
                    ));
                }
                if original == value {
                    changes.filter = None;
                }
            }
        }
        Ok(changes)
    }

    pub(super) fn name_key(&self) -> Option<&str> {
        self.names[0]
    }

    fn band_key(&self, axis: usize) -> Option<&str> {
        if self.level.is_some() || self.collapsed.is_some() {
            self.names[4].or(self.names[5])
        } else {
            self.names[14 - axis].or(self.names[12 - axis])
        }
    }

    pub(super) fn refusal(&self, error: Error) -> Error {
        if matches!(
            error.code(),
            Code::DocumentProtected | Code::UnsupportedCapability
        ) && let Some(key) = self.names[15]
            .or_else(|| self.band_key(1))
            .or_else(|| self.band_key(0))
        {
            return unsupported(key, error.message());
        }
        error
    }

    pub(super) fn check_filter(&self, after: &Ods, sheet: &str) -> Result<()> {
        if let Some(wanted) = self.filter
            && after.layout_index().is_none_or(|index| {
                let (actual, complex) = index.auto_filter(sheet);
                actual != wanted || (actual.is_none() && complex)
            })
        {
            return Err(unsupported(
                self.names[15].unwrap_or("autoFilter"),
                "the ODS database range could not be updated unambiguously",
            ));
        }
        Ok(())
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
                if matches!(target,Target::Row(_))
                    && let litchi_odf_common::Error::Core(litchi_core::Error::Unsupported(message))=&e
                    && let Some(key)=self.names[1].or(self.names[0]){
                    return unsupported(key,message);
                }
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
        for (i, bands) in self.bands.iter().enumerate() {
            if let Some(bands) = bands {
                edit.set_sheet_bands(sheet, i == 1, bands).map_err(|e| {
                    unsupported(self.band_key(i).unwrap_or("outline"), &e.to_string())
                })?;
            }
        }
        if let Some(key) = self.names[11].or(self.names[12]) {
            edit.set_sheet_print_title_name(
                sheet,
                self.titles[0].as_ref(),
                self.titles[1].as_ref(),
            )
            .map_err(|e| unsupported(key, &e.to_string()))?;
        }
        if let Some(filter) = self.filter {
            edit.set_sheet_auto_filter(sheet, filter)
                .map_err(|e| unsupported(self.names[15].unwrap_or("autoFilter"), &e.to_string()))?;
        }
        if self.view != sf::ViewChange::default() {
            edit.set_sheet_view(sheet, &self.view).map_err(|e| {
                unsupported(
                    self.names[1]
                        .or(self.names[2])
                        .or(self.names[4])
                        .unwrap_or("freeze"),
                    &e.to_string(),
                )
            })?;
        }
        Ok(())
    }
}
