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
    enum Step<'a> {
        Expr(&'a Expr),
        Text(&'static str),
    }
    let Ok(expr) = text::parse(formula) else {
        return formula.to_owned();
    };
    let mut result = String::with_capacity(formula.len());
    let mut pending = vec![Step::Expr(&expr)];
    while let Some(step) = pending.pop() {
        match step {
            Step::Text(text) => result.push_str(text),
            Step::Expr(Expr::Reference(r)) => {
                let mut local = r.clone();
                local.scope = SheetScope::Local;
                result.extend(
                    text::print(&Expr::Reference(local))
                        .chars()
                        .filter(|c| *c != '$'),
                );
            },
            Step::Expr(Expr::Paren(inner)) => pending.push(Step::Expr(inner)),
            Step::Expr(Expr::Binary(op @ (BinaryOp::Union | BinaryOp::Range), left, right)) => {
                pending.extend([Step::Expr(right), Step::Text(op.text()), Step::Expr(left)]);
            },
            Step::Expr(_) => return formula.to_owned(),
        }
    }
    result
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
