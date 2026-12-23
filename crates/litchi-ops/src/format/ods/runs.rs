//! Rich cell children. Only cells containing spans have run nodes.

use litchi_core::{Position, selector::Path};
use litchi_ods::Cell;
pub(super) use litchi_ods::advanced::sheet_features::runs::Run;
use litchi_ods::advanced::sheet_features::runs::{Change, Index, Property as P};

use super::{
    Ods, OdsOwner, core_error, feature_write, features, node, odf_error,
    write::{self, Commit, formatting},
};
pub(super) use crate::format::workbook::runs::RUN_PROPS;
use crate::format::workbook::runs::{RUN_WRITE_TABLE, RunSetter as K};
use crate::{
    Code, Error, NewNode, Placement, Props, Result,
    node::{NodePath, PathStep, Value},
    registry::{Access, Operation},
    transaction::SemanticLimits,
    value::{Base, Length, Scalar},
};

impl Ods {
    #[inline(never)]
    pub(super) fn has_runs(&self, sheet: u32) -> bool {
        !self.rich_cells(sheet).is_empty()
    }

    pub(super) fn rich_cells(&self, sheet: u32) -> &[(u32, u32)] {
        self.layout_index()
            .map_or(&[], |index| index.rich_cells(sheet as usize))
    }

    /// Whether the stored `cell` of logical row `row` holds character spans.
    pub(super) fn is_rich(&self, sheet: u32, row: u32, cell: Option<&Cell>) -> Result<bool> {
        let rich = self.rich_cells(sheet);
        let (Some(cell), false) = (cell, rich.is_empty()) else {
            return Ok(false);
        };
        let physical = node::row_ends(self, sheet)?.physical(row as usize);
        let start = rich.partition_point(|&(r, _)| (r as usize) < physical);
        let row = self
            .worksheets()?
            .get(sheet as usize)
            .and_then(|s| s.rows.get(physical));
        Ok(row.is_some_and(|row| {
            rich[start..]
                .iter()
                .take_while(|&&(r, _)| r as usize == physical)
                .any(|&(_, c)| {
                    row.cells
                        .get(c as usize)
                        .is_some_and(|c| std::ptr::eq(c, cell))
                })
        }))
    }

    pub(super) fn runs(&self, sheet: u32, at: (u32, u32)) -> Result<&[Run]> {
        if !self.has_runs(sheet) {
            return Ok(&[]);
        }
        self.indexed_runs(sheet, at)
    }

    pub(super) fn indexed_runs(&self, sheet: u32, at: (u32, u32)) -> Result<&[Run]> {
        let index = self
            .cache()
            .runs
            .get_or_init(|| {
                let common = match self.owner() {
                    OdsOwner::Eager { workbook, .. } => workbook.styles_xml(),
                    #[cfg(any(unix, windows))]
                    OdsOwner::Source { spreadsheet, .. } => {
                        spreadsheet.styles_xml().map_err(odf_error)?
                    },
                    OdsOwner::Flat(_) => None,
                };
                Index::read(self.format_xml()?, common)
                    .map(Box::new)
                    .map_err(core_error)
            })
            .as_ref()
            .map_err(Clone::clone)?;
        Ok(index.at(sheet as usize, at.0, at.1))
    }
}

pub(super) fn value(run: &Run, index: usize) -> Option<Value<'_>> {
    let Access::SetAndAdd(key) = RUN_WRITE_TABLE.access(index)? else {
        return None;
    };
    let get = |k| run.property(k);
    Some(match key {
        K::Text => return None,
        K::Bold => return script_value(key, get(P::Weight)?),
        K::Italic => return script_value(key, get(P::Slant)?),
        K::Strike | K::Underline => {
            // Calc can draw the line from its type or width alone, even if
            // the adjacent style says "none".
            let strike = key == K::Strike;
            let (style, kind, width) = if strike {
                (get(P::Strike), get(P::StrikeType), get(P::StrikeWidth))
            } else {
                (
                    get(P::Underline),
                    get(P::UnderlineType),
                    get(P::UnderlineWidth),
                )
            };
            let on = matches!(kind, Some("single" | "double"))
                || style.is_some_and(|v| v != "none")
                || width == Some("bold")
                || (!strike && width == Some("thick"))
                || (strike && get(P::StrikeText).is_some_and(|s| !s.is_empty()));
            if !on && style.is_none() && kind.is_none() {
                return None;
            }
            if strike {
                Value::Bool(on)
            } else {
                Value::Token(if !on {
                    "none"
                } else if kind == Some("double") {
                    "double"
                } else {
                    "single"
                })
            }
        },
        K::Superscript | K::Subscript => {
            let position = formatting::position(get(P::Position)?)?;
            return (position == if key == K::Subscript { -1 } else { 1 })
                .then_some(Value::Bool(true));
        },
        K::Size => return script_value(key, get(P::Size)?),
        K::Color => features::color(get(P::Color)?)?,
        K::Font => Value::Text(get(P::Family).or_else(|| get(P::FontName))?.into()),
    })
}

#[inline(never)]
fn script_value(key: K, value: &str) -> Option<Value<'_>> {
    Some(match key {
        K::Bold => Value::Bool(match value {
            "bold" => true,
            "normal" => false,
            n => n.parse::<u16>().ok()? >= 600,
        }),
        K::Italic => Value::Bool(matches!(value, "italic" | "oblique")),
        K::Size => Value::Length(Length::from_emu(
            (formatting::points(value)? * 12700.).round() as i64,
        )),
        _ => return None,
    })
}

fn unchanged(run: &Run, key: K, i: usize, new: &Scalar<'_>, replaces_text: bool) -> bool {
    // The projected value describes the first script. Calc may use a
    // different font or size for other characters in the same span.
    let properties: &[P] = match key {
        K::Bold => &[P::Weight],
        K::Italic => &[P::Slant],
        K::Size => &[P::Size],
        K::Font => &[P::FontName, P::Family],
        K::Text => return matches!(new, Scalar::Text(text) if *text == run.text.as_ref()),
        _ => return value(run, i).is_some_and(|old| old.as_scalar() == *new),
    };
    if replaces_text {
        return false;
    }
    for &property in properties {
        for value in run.script_values(property) {
            // Calc can omit the family when a face is named.
            if property == P::Family && value.is_none() {
                continue;
            }
            if let Scalar::Text(name) = new {
                if value != Some(*name) {
                    return false;
                }
                continue;
            }
            let Some(old) = value.and_then(|s| script_value(key, s)) else {
                return false;
            };
            // Font size is displayed to hundredths of a point (127 EMU).
            if let (Value::Length(a), Scalar::Length(b)) = (&old, new)
                && (a.emu().saturating_add(63) / 127) * 127 == b.emu()
            {
                continue;
            }
            if old.as_scalar() != *new {
                return false;
            }
        }
    }
    true
}

#[cold]
fn admit(props: &Props<'_>, current: Option<&Run>) -> Result<Change> {
    let mut seen = [false; 10];
    let mut change = Change::default();
    change.insert = current.is_none();
    let operation = if change.insert {
        Operation::Add
    } else {
        Operation::Set
    };
    // A new string may select a different script. In that case even a
    // value matching the old script has to reach the new one.
    let replaces_text = current.is_some_and(|run| {
        props
            .iter()
            .any(|(k, v)| k.eq_ignore_ascii_case("text") && v.as_text() != Some(run.text.as_ref()))
    });
    for (name, input) in props.iter() {
        let (i, entry) = RUN_WRITE_TABLE
            .resolve(name.as_str())
            .map_err(|e| e.with_property_wire(name.as_str()))?;
        let conflict = std::mem::replace(&mut seen[i], true)
            || (seen[K::Superscript as usize] && seen[K::Subscript as usize]);
        entry
            .prepare(operation, input, |key, scalar| {
                if conflict {
                    return Err(Error::new(
                        Code::UnsupportedProperty,
                        "conflicting ODS run keys",
                    ));
                }
                if let (Some(run), Some(new)) = (current, &scalar)
                    && unchanged(run, key, i, new, replaces_text)
                {
                    return Ok(());
                }
                assign(&mut change, key, scalar)
            })
            .map_err(|e| e.with_property_wire(name.as_str()))?;
    }
    Ok(change)
}

#[cold]
fn assign(change: &mut Change, key: K, scalar: Option<Scalar<'_>>) -> Result<()> {
    let flag = |yes: &str, no: &str| match scalar {
        Some(Scalar::Bool(b)) => Some(if b { yes } else { no }.to_owned()),
        _ => None,
    };
    let attrs = &mut change.properties;
    let pair = match key {
        K::Text => {
            if let Some(Scalar::Text(s)) = scalar {
                change.text = Some(s.to_owned());
            }
            return Ok(());
        },
        K::Bold => (P::Weight, flag("bold", "normal")),
        K::Italic => (P::Slant, flag("italic", "normal")),
        K::Superscript | K::Subscript => {
            let shift = if key == K::Subscript {
                "sub 58%"
            } else {
                "super 58%"
            };
            (P::Position, flag(shift, "0% 100%"))
        },
        K::Strike | K::Underline => {
            let (style, kind, width) = if key == K::Strike {
                (P::Strike, P::StrikeType, P::StrikeWidth)
            } else {
                (P::Underline, P::UnderlineType, P::UnderlineWidth)
            };
            let token = match scalar {
                Some(Scalar::Bool(b)) => Some(if b { "single" } else { "none" }),
                Some(Scalar::Token(s @ ("single" | "double" | "none"))) => Some(s),
                None => None,
                _ => {
                    return Err(Error::new(
                        Code::UnsupportedProperty,
                        "underline is single, double or none",
                    ));
                },
            };
            attrs.push((
                style,
                token.map(|s| if s == "none" { "none" } else { "solid" }.to_owned()),
            ));
            attrs.push((kind, token.map(str::to_owned)));
            (width, token.map(|_| "auto".to_owned()))
        },
        K::Size => (
            P::Size,
            match scalar {
                Some(Scalar::Length(l)) if l > Length::ZERO => Some(format!("{}pt", l.points())),
                None => None,
                _ => {
                    return Err(Error::new(
                        Code::InvalidValue,
                        "size needs a positive font size in points",
                    ));
                },
            },
        ),
        K::Color => (
            P::Color,
            match scalar {
                Some(Scalar::Color(c))
                    if matches!(c.base(), Base::Rgb(v) if v.is_opaque())
                        && c.transforms().is_empty()
                        && c.spreadsheet_tint().is_none() =>
                {
                    Some(feature_write::rgb("color", &c)?)
                },
                None => None,
                _ => {
                    return Err(Error::new(
                        Code::UnsupportedProperty,
                        "color needs an opaque RGB color",
                    ));
                },
            },
        ),
        K::Font => {
            let family = match scalar {
                Some(Scalar::Text(s)) => Some(s.to_owned()),
                _ => None,
            };
            attrs.push((P::FontName, family.clone()));
            (P::Family, family)
        },
    };
    attrs.push(pair);
    Ok(())
}

#[cold]
fn apply(
    file: &Ods,
    sheet: u32,
    at: (u32, u32),
    change: &Change,
    limits: &SemanticLimits,
) -> Result<(Commit, usize)> {
    let original = file;
    let prepared;
    let file = if let Some(options) = file.flat_options()
        && let Some(bytes) = change
            .prepare_flat(file.format_xml()?)
            .map_err(core_error)?
    {
        prepared = Ods::from_flat(bytes, &crate::OpenOptions::new().odf_options(options))?
            .with_origin(file.origin());
        &prepared
    } else {
        file
    };
    let data = file
        .worksheets()?
        .get(sheet as usize)
        .ok_or_else(node::missing_sheet)?;
    let mut edit = file.leaf_edit()?;
    let i = edit
        .edit_cell_run(&data.name, at, change)
        .map_err(|e| write::odf_leaf(e, Code::InvalidValue))?;
    let mut commit = write::finish(file, edit, 1, limits)?;
    // Undo restores the exact input, including absent flat style containers.
    commit.before = original.clone();
    if commit.after.runs(sheet, at)?.get(i).is_none_or(|run| {
        change
            .text
            .as_deref()
            .is_some_and(|t| t != run.text.as_ref())
            || change.properties.iter().any(|(property, value)| {
                value
                    .as_deref()
                    .is_some_and(|v| run.property(*property) != Some(v))
            })
    }) {
        return Err(Error::new(
            Code::UnsupportedCapability,
            "ODS run failed to round-trip",
        ));
    }
    Ok((commit, i))
}

// Preserve caller spelling so the command retry can find aliases. When the
// target itself is blocked, every assignment is inapplicable, in input order.
#[cold]
fn refusal(error: Error, props: &Props<'_>) -> Error {
    let key = match error.code() {
        Code::UnsupportedProperty => {
            let crate::error::Source::Odf(source) = error.leaf() else {
                return error;
            };
            let Some(reason) = source.refusal() else {
                return error;
            };
            props.as_slice().iter().find(|(key, _)| {
                RUN_WRITE_TABLE
                    .lookup(key.as_str())
                    .is_some_and(|(_, entry)| match reason.operation() {
                        // Text changes can keep a reference to an unavailable style.
                        "format" => entry.spec.name != "text",
                        key => entry.spec.name == key,
                    })
            })
        },
        Code::UnsupportedCapability | Code::DocumentProtected => props.as_slice().first(),
        _ => None,
    };
    match key {
        Some((name, _)) => error
            .caused_by_argument(Code::UnsupportedProperty)
            .with_property_wire(name.as_str()),
        None => error,
    }
}

#[cold]
pub(super) fn set(
    file: &Ods,
    sheet: u32,
    at: (u32, u32),
    index: usize,
    props: &Props<'_>,
    limits: &SemanticLimits,
) -> Result<Commit> {
    let current = file
        .runs(sheet, at)?
        .get(index)
        .ok_or_else(|| Error::new(Code::PathNotFound, "missing ODS run"))?;
    let mut change = admit(props, Some(current))?;
    if change.text.is_none() && change.properties.is_empty() {
        return write::no_op(file, limits);
    }
    change.index = Some(index);
    apply(file, sheet, at, &change, limits)
        .map(|(commit, _)| commit)
        .map_err(|e| refusal(e, props))
}

#[cold]
pub(super) fn add(
    file: &Ods,
    sheet: u32,
    at: (u32, u32),
    node: &NewNode<'_>,
    limits: &SemanticLimits,
) -> Result<(Commit, Path<'static>)> {
    let mut change = admit(node.props(), None)?;
    if change.text.is_none() {
        return Err(
            Error::new(Code::MissingProperty, "a new ODS run needs text")
                .with_property_wire("text"),
        );
    }
    change.index = match node.placement() {
        None | Some(Placement::End) => None,
        Some(Placement::Start) => Some(0),
        Some(Placement::Position(p)) => Some(p.get()),
        _ => {
            return Err(Error::new(
                Code::InvalidArgument,
                "insert a run at an index, start or end",
            ));
        },
    };
    let (commit, i) =
        apply(file, sheet, at, &change, limits).map_err(|e| refusal(e, node.props()))?;
    let step = PathStep::at("run", Position::new(i));
    Ok((commit, path(sheet, at, step).to_path()))
}

#[inline(never)]
pub(super) fn path(sheet: u32, at: (u32, u32), step: PathStep<'static>) -> NodePath<'static> {
    NodePath::inline(&[
        PathStep::at("sheet", Position::new(sheet as usize)),
        PathStep::cell(at.1, at.0),
        step,
    ])
    .unwrap_or(NodePath::ROOT)
}

impl node::Node<'_> {
    pub(crate) fn dump_omits_runs(&self) -> bool {
        self.file().has_runs(self.sheet_position())
    }
}
