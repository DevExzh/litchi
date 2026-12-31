//! Numbers stores explicit point sizes separately from table defaults.

use std::sync::OnceLock;

use super::super::tree::Item;
use super::super::write::{Patch, finish_with_patch, refusal};
use super::{
    Cells, Code, Commit, Iwork, Kind, Node, Owner, Package, PathStep, Position, PropSpec, Props,
    Result, Scalar, SemanticLimits, Value, ValueType, clearable_writable, key_refusal,
};
use crate::value::{Length, LengthContext, LengthSpec, LengthStyle};
use litchi_numbers::table::dimension::{
    Dimension, Size, Sizes,
    transaction::{Error, Refusal},
};
use litchi_numbers::{SheetSelector, TableSelector};

// At the 32-bit EMU boundary the adjacent native f32 sizes represent
// 2147483481.25 and 2147483679.6875 EMU. Above their midpoint a write
// rounds to a size that cannot be set again through the length parser.
const MAX_EMU: i64 = 2_147_483_580;

const SIZE: ValueType = ValueType::Length(LengthSpec::new(
    LengthContext::LineWidth,
    LengthStyle::PointsFirst,
));

const fn properties(name: &'static str) -> [PropSpec; 1] {
    let mut size = clearable_writable(name, SIZE);
    size.admission.constraint = crate::registry::Constraint::Length {
        min: Length::from_emu(1),
        max: Length::from_emu(MAX_EMU),
    };
    [size]
}

pub(super) static ROW: [PropSpec; 1] = properties("height");
pub(super) static COLUMN: [PropSpec; 1] = properties("width");

fn failure(error: Error, key: &str) -> crate::Error {
    let code = match error {
        Error::Limit { .. } => Code::LimitExceeded,
        Error::Allocation { .. } | Error::Verification | Error::PatchConflict => {
            Code::InternalError
        },
        Error::Refused(Refusal::TableLocked { .. }) => {
            return refusal(Code::UnsupportedProperty, "the Numbers table is locked")
                .with_property_wire(key)
                .with_suggestion("unlock the table in Numbers before resizing it");
        },
        Error::Refused(Refusal::UnsupportedSource) => Code::UnsupportedProperty,
        Error::Refused(reason) => crate::error::refusal_code(reason.kind()),
        _ => Code::InvalidInput,
    };
    refusal(code, error.to_string()).with_property_wire(key)
}

pub(super) struct Axes {
    sizes: std::result::Result<Sizes, Error>,
    items: Box<[OnceLock<Box<Item>>]>,
}

impl Axes {
    pub(super) fn new(file: &Iwork, cells: &Cells) -> Self {
        let sizes = file
            .numbers()
            .expect("Numbers table")
            .table_dimension_sizes(
                SheetSelector::index(cells.sheet),
                TableSelector::index(cells.table),
            );
        let [rows, columns] = cells.axes;
        Self {
            sizes,
            items: (0..rows.saturating_add(columns))
                .map(|_| OnceLock::new())
                .collect(),
        }
    }

    pub(super) fn item(&self, file: &Iwork, cells: &Cells, slot: u32) -> &Item {
        self.items[slot as usize].get_or_init(|| {
            let (kind, key, dimension, row, column) = if slot < cells.axes[0] {
                (
                    Kind::Row,
                    "height",
                    Dimension::Row(slot as usize),
                    slot as usize,
                    0,
                )
            } else {
                let col = (slot - cells.axes[0]) as usize;
                (Kind::Column, "width", Dimension::Column(col), 0, col)
            };
            let mut path = Vec::with_capacity(cells.path.len() + 1);
            path.extend_from_slice(&cells.path);
            path.push(PathStep::at(
                crate::path::navigate::ElementKind::name(kind),
                Position::new(dimension.index()),
            ));
            let mut item = Item::detached(
                &super::SPEC.elements[kind as usize],
                path.into_boxed_slice(),
                dimension.index() as u32,
            );
            let size = self
                .sizes
                .as_ref()
                .map_err(|e| *e)
                .and_then(|sizes| sizes.get(dimension));
            let value = match size {
                Ok(Size::Points(points)) => {
                    let emu = (f64::from(points.value()) * 12_700.0).round();
                    if (1.0..=MAX_EMU as f64).contains(&emu) {
                        Some(Value::Length(Length::from_emu(emu as i64)))
                    } else {
                        file.0.view_warning.get_or_init(|| {
                            refusal(
                                Code::UnsupportedProperty,
                                "the stored Numbers size is outside the supported length range",
                            )
                            .with_property_wire(key)
                        });
                        None
                    }
                },
                Ok(Size::Default) => None,
                Err(error) => {
                    file.0.view_warning.get_or_init(|| failure(error, key));
                    None
                },
            };
            item.draft::<Kind>()
                .prop(key, value)
                .leaf([cells.sheet, cells.table, row, column])
                .done();
            Box::new(item)
        })
    }
}

pub(super) fn set(
    file: &Iwork,
    package: &Package,
    nodes: &[Node<'_>],
    props: &Props<'_>,
    limits: &SemanticLimits,
) -> Result<Commit> {
    let mut staged = package.snapshot();
    let mut changed = false;
    for group in
        nodes.chunk_by(|a, b| a.item().leaf()[..2] == b.item().leaf()[..2] && a.kind() == b.kind())
    {
        let first = &group[0];
        let [s, t, _, _] = first.item().leaf();
        let key = match first.kind() {
            "row" => "height",
            "col" => "width",
            _ => return Err(super::element_refusal("set", first)),
        };
        for (name, prop) in props.iter() {
            let name = name.as_str();
            if !key.eq_ignore_ascii_case(name) {
                return Err(key_refusal(first, name));
            }
            let size = prop
                .with_coerced(SIZE, |value| match value {
                    Some(Scalar::Length(length)) if (1..=MAX_EMU).contains(&length.emu()) => {
                        Ok(Some(length))
                    },
                    None => Ok(None),
                    _ => Err(refusal(
                        Code::InvalidValue,
                        "expected a positive size within the supported length range",
                    )),
                })
                .map_err(|error| error.with_property_wire(name))?;
            let requested = match size {
                Some(length) => Size::points(length.points() as f32).map_err(|_| {
                    refusal(Code::InvalidValue, "invalid table size").with_property_wire(name)
                })?,
                None => Size::Default,
            };
            let mut dimensions = Vec::new();
            for node in group {
                // A native float can carry a fraction of one EMU. Preserve it
                // when the caller sets the exact length returned by get.
                if let (Some(Value::Length(old)), Some(value)) = (node.item().value(key), size)
                    && *old == value
                {
                    continue;
                }
                let [_, _, r, c] = node.item().leaf();
                dimensions.push(if key == "height" {
                    Dimension::Row(r as usize)
                } else {
                    Dimension::Column(c as usize)
                });
            }
            if let Some(next) = staged
                .with_table_dimension_sizes(
                    SheetSelector::index(s as usize),
                    TableSelector::index(t as usize),
                    &dimensions,
                    requested,
                )
                .map_err(|error| failure(error, name))?
            {
                changed = true;
                staged = next;
            }
        }
    }
    let patch = if changed {
        Patch::Replaced
    } else {
        Patch::Unchanged
    };
    finish_with_patch(
        file,
        Owner::Numbers(staged),
        patch,
        nodes.len() * props.len(),
        limits,
    )
}
