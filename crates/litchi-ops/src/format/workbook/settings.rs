//! Workbook and sheet properties shared by Excel XML and binary workbooks.

use super::spec;
use crate::node::{Value, spec::PropSpec};
use crate::value::{Color, ColorContext, Tokens, ValueType};
use std::borrow::Cow;

pub(crate) static DIRECTION: Tokens = Tokens::new("sheet direction", &["ltr", "rtl"], &[]);

static CALC_MODE: Tokens = Tokens::new(
    "calculation mode",
    &["auto", "manual", "autoExceptTables"],
    &[],
);
pub(crate) const WORKBOOK_PROPS: &[PropSpec] = &{
    let mut props = [PropSpec::new("", ValueType::Text); spec::WORKBOOK_PROPS.len() + 6];
    let mut i = 0;
    while i < spec::WORKBOOK_PROPS.len() {
        props[i] = spec::WORKBOOK_PROPS[i];
        i += 1;
    }
    props[i] = PropSpec::new("firstSheet", ValueType::Int);
    props[i + 1] = PropSpec::new("calc.mode", ValueType::Token(&CALC_MODE));
    props[i + 2] = PropSpec::new("calc.iterate", ValueType::Bool);
    props[i + 3] = PropSpec::new("calc.iterateCount", ValueType::Int);
    props[i + 4] = PropSpec::new("calc.iterateDelta", ValueType::Number);
    props[i + 5] = PropSpec::new("calc.fullPrecision", ValueType::Bool);
    props
};
/// The theme values Excel XML and binary workbooks share: 12 colours in
/// the order of the theme editor, 4 typefaces and 4 names.
pub(crate) const THEME_PROPS: [PropSpec; 20] = {
    const COLOR: ValueType = ValueType::Color(ColorContext::Drawing);
    [
        PropSpec::new("theme.color.accent1", COLOR),
        PropSpec::new("theme.color.accent2", COLOR),
        PropSpec::new("theme.color.accent3", COLOR),
        PropSpec::new("theme.color.accent4", COLOR),
        PropSpec::new("theme.color.accent5", COLOR),
        PropSpec::new("theme.color.accent6", COLOR),
        PropSpec::new("theme.color.hlink", COLOR),
        PropSpec::new("theme.color.folHlink", COLOR),
        PropSpec::new("theme.color.dk1", COLOR),
        PropSpec::new("theme.color.dk2", COLOR),
        PropSpec::new("theme.color.lt1", COLOR),
        PropSpec::new("theme.color.lt2", COLOR),
        PropSpec::new("theme.font.major.latin", ValueType::Text),
        PropSpec::new("theme.font.major.eastAsia", ValueType::Text),
        PropSpec::new("theme.font.minor.latin", ValueType::Text),
        PropSpec::new("theme.font.minor.eastAsia", ValueType::Text),
        PropSpec::new("theme.name", ValueType::Text),
        PropSpec::new("theme.colorScheme", ValueType::Text),
        PropSpec::new("theme.fontScheme", ValueType::Text),
        PropSpec::new("theme.formatScheme", ValueType::Text),
    ]
};

static OBJECTS: Tokens = Tokens::new("object visibility", &["all", "placeholders", "none"], &[]);

/// Workbook flags that both formats store.
pub(crate) const FLAG_PROPS: [PropSpec; 4] = [
    PropSpec::new("workbook.filterPrivacy", ValueType::Bool),
    PropSpec::new("workbook.showObjects", ValueType::Token(&OBJECTS)),
    PropSpec::new("workbook.lockStructure", ValueType::Bool),
    PropSpec::new("workbook.lockWindows", ValueType::Bool),
];

/// The value of the property at `slot` of [`THEME_PROPS`].
pub(crate) fn theme_value(
    theme: &litchi_drawingml::theme::direct::Fields,
    slot: usize,
) -> Option<Value<'static>> {
    let text = match slot {
        0..12 => return theme.colors[slot].map(|[r, g, b]| Value::Color(Color::rgb(r, g, b))),
        12..16 => &theme.fonts[slot - 12],
        _ => theme.names.get(slot - 16)?,
    };
    text.clone().map(|text| Value::Text(text.into()))
}

/// The colour a theme slot stores.
pub(crate) fn theme_rgb(color: &Color) -> Result<[u8; 3]> {
    if let crate::value::Base::Rgb(rgb) = color.base()
        && rgb.is_opaque()
        && color.transforms().is_empty()
        && color.spreadsheet_tint().is_none()
    {
        return Ok([rgb.red(), rgb.green(), rgb.blue()]);
    }
    Err(Error::new(
        Code::InvalidValue,
        "a theme slot requires an opaque RGB colour",
    ))
}

pub(crate) const SHEET: &[PropSpec] = &[
    spec::SHEET_PROPS[0],
    spec::SHEET_PROPS[1],
    spec::SHEET_PROPS[2],
    PropSpec::new("freeze", ValueType::Text),
    PropSpec::new("zoom", ValueType::Int),
    PropSpec::new("tabColor", ValueType::Color(ColorContext::Spreadsheet)),
    PropSpec::new("protect", ValueType::Bool),
    PropSpec::new("printArea", ValueType::Text),
    PropSpec::new("autoFilter", ValueType::Text),
];

pub(crate) fn wants(request: Option<&str>, key: &str) -> bool {
    request.is_none_or(|name| name == key)
}

#[derive(Default)]
pub(crate) struct Settings {
    pub(crate) freeze: Option<String>,
    pub(crate) zoom: Option<u16>,
    pub(crate) color: Option<Color>,
    pub(crate) protected: bool,
    pub(crate) area: Option<String>,
    pub(crate) filter: Option<String>,
}

impl Settings {
    pub(crate) fn view(&mut self, view: &litchi_sheet::view::View) {
        use litchi_sheet::view::State;
        self.freeze = view
            .pane
            .filter(|p| matches!(p.state, State::Frozen | State::FrozenSplit))
            .map(|pane| pane.top_left.a1());
        self.zoom = Some(view.zoom.current.get()).filter(|&zoom| zoom != 100);
    }

    pub(crate) fn value(&self, index: usize) -> Option<Value<'static>> {
        let text = |value: &Option<String>| value.clone().map(|v| Value::Text(Cow::Owned(v)));
        match SHEET.get(index)?.name {
            "freeze" => text(&self.freeze),
            "zoom" => self.zoom.map(|n| Value::Int(n.into())),
            "tabColor" => self.color.map(Value::Color),
            "protect" => self.protected.then_some(Value::Bool(true)),
            "printArea" => text(&self.area),
            "autoFilter" => text(&self.filter),
            _ => None,
        }
    }
}

use crate::error::{Code, Error, Result};
use crate::props::Props;
use crate::registry::{Access, Alias, Constraint, Entry, Operation, Table};
use crate::value::Scalar;
use litchi_core::FileFormat;
use litchi_sheet::{Cell, Rect, view::Scale};

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum Setter {
    Freeze,
    Zoom,
    Color,
    Protect,
    PrintArea,
    Filter,
}

const fn setting(index: usize, setter: Setter, clear: bool) -> Entry<Setter> {
    Entry {
        spec: SHEET[index],
        access: if index == 5 || index == 8 {
            Access::SetAndAdd(setter)
        } else {
            Access::Set(setter)
        },
        constraint: Constraint::None,
        clear,
    }
}
pub(crate) const TABLE: Table<Setter, 6, 1> = Table::new(
    [
        setting(3, Setter::Freeze, true),
        setting(4, Setter::Zoom, false),
        setting(5, Setter::Color, true),
        setting(6, Setter::Protect, false),
        setting(7, Setter::PrintArea, true),
        setting(8, Setter::Filter, true),
    ],
    [Alias {
        name: "zoomscale",
        entry: 1,
    }],
);

#[derive(Default)]
pub(crate) struct Change {
    pub(crate) freeze: Option<Option<Cell>>,
    pub(crate) zoom: Option<Scale>,
    pub(crate) tab_color: Option<Option<Color>>,
    pub(crate) protect: Option<bool>,
    pub(crate) print_area: Option<Vec<Rect>>,
    pub(crate) filter: Option<Option<Rect>>,
}

pub(crate) fn take<'a>(
    props: &Props<'a>,
    format: FileFormat,
) -> Result<(Option<Change>, Props<'a>)> {
    let mut change = Change::default();
    let mut seen = [false; 6];
    let mut rest = Props::new();
    for (k, v) in props.iter() {
        let Some((index, entry)) = TABLE.lookup(k.as_str()) else {
            rest.push(k.clone(), v.clone());
            continue;
        };
        let name = entry.spec.name;
        let invalid = || {
            Error::new(Code::InvalidValue, format!("invalid worksheet {name}"))
                .with_property_wire(name)
                .with_format(format)
        };
        if std::mem::replace(&mut seen[index], true) {
            return Err(Error::new(
                Code::InvalidArgument,
                "a worksheet setting was assigned twice",
            )
            .with_property_wire(name)
            .with_format(format));
        }
        entry
            .prepare(Operation::Set, v, |setter, scalar| {
                let text = match &scalar {
                    Some(Scalar::Text(text)) => Some(text.trim()).filter(|s| {
                        !s.is_empty()
                            && !s.eq_ignore_ascii_case("none")
                            && !s.eq_ignore_ascii_case("false")
                    }),
                    _ => None,
                };
                match setter {
                    Setter::Freeze => {
                        change.freeze =
                            Some(text.map(Cell::from_a1).transpose().map_err(|_| invalid())?)
                    },
                    Setter::Zoom => {
                        let Some(Scalar::Int(n)) = scalar else {
                            return Err(invalid());
                        };
                        change.zoom = Some(
                            Scale::new(u16::try_from(n).map_err(|_| invalid())?)
                                .map_err(|_| invalid())?,
                        );
                    },
                    Setter::Color => {
                        change.tab_color = Some(match scalar {
                            Some(Scalar::Color(c)) => Some(c),
                            None => None,
                            _ => return Err(invalid()),
                        })
                    },
                    Setter::Protect => {
                        let Some(Scalar::Bool(on)) = scalar else {
                            return Err(invalid());
                        };
                        change.protect = Some(on);
                    },
                    Setter::PrintArea => {
                        let areas = text
                            .map(|list| {
                                list.split(',')
                                    .map(|r| {
                                        Rect::from_a1(&r.trim().replace('$', ""))
                                            .map_err(|_| invalid())
                                    })
                                    .collect::<Result<Vec<_>>>()
                            })
                            .transpose()?
                            .unwrap_or_default();
                        change.print_area = Some(areas);
                    },
                    Setter::Filter => {
                        change.filter = Some(
                            text.map(|r| Rect::from_a1(&r.replace('$', "")))
                                .transpose()
                                .map_err(|_| invalid())?,
                        );
                    },
                }
                Ok(())
            })
            .map_err(|e| e.with_property_wire(name).with_format(format))?;
    }
    Ok((seen.contains(&true).then_some(change), rest))
}

pub(crate) fn area(formula: &str) -> String {
    use litchi_sheet::formula::{BinaryOp, Expr, SheetScope, text};
    let Ok(mut expr) = text::parse(formula) else {
        return formula.to_owned();
    };
    let mut only_areas = true;
    expr.walk_mut(&mut |node| match node {
        Expr::Reference(reference) => reference.scope = SheetScope::Local,
        Expr::Paren(_) | Expr::Binary(BinaryOp::Union | BinaryOp::Range, ..) => {},
        _ => only_areas = false,
    });
    if !only_areas {
        return formula.to_owned();
    }
    let mut printed = text::print(&expr);
    printed.retain(|c| !matches!(c, '$' | '(' | ')'));
    printed
}

pub(crate) fn split_add<'a>(props: &'a Props<'a>) -> (Props<'a>, Props<'a>) {
    let mut tab = Props::new();
    let mut settings = Props::new();
    for (key, value) in props.iter() {
        if TABLE
            .lookup(key.as_str())
            .is_some_and(|(_, e)| matches!(e.access, Access::SetAndAdd(_)))
        {
            settings.push(key.reborrow(), value.reborrow());
        } else {
            tab.push(key.reborrow(), value.reborrow());
        }
    }
    (tab, settings)
}
