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
    let (code, message) = match error {
        Error::Limit { .. } => (
            Code::LimitExceeded,
            "Numbers table size processing exceeded a resource limit",
        ),
        Error::Allocation { .. } => (
            Code::InternalError,
            "could not allocate storage for Numbers table sizes",
        ),
        Error::Verification | Error::PatchConflict => (
            Code::InternalError,
            "could not verify the edited Numbers table sizes",
        ),
        Error::Refused(Refusal::TableLocked { .. }) => (
            Code::UnsupportedProperty,
            "unlock the Numbers table before resizing it",
        ),
        Error::Refused(Refusal::UnsupportedSource) => (
            Code::UnsupportedProperty,
            "save an exact Numbers package before resizing the table",
        ),
        Error::Refused(reason) => (
            crate::error::refusal_code(reason.kind()),
            "the Numbers sheet, table or dimension could not be selected",
        ),
        _ => (
            Code::InvalidInput,
            "the Numbers table has invalid size records",
        ),
    };
    refusal(code, message).with_property_wire(key)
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
    // Repeated keys have already been rejected. Each axis has exactly one
    // size key. Check the whole selection before starting any rewrites.
    let key = if nodes[0].kind() == "row" {
        "height"
    } else {
        "width"
    };
    for node in nodes {
        for (name, _) in props.iter() {
            if node.kind() != nodes[0].kind() || !key.eq_ignore_ascii_case(name.as_str()) {
                return Err(key_refusal(node, name.as_str()));
            }
        }
    }
    let (name, prop) = props.iter().next().expect("set requires a property");
    let name = name.as_str();
    let invalid = || {
        refusal(
            Code::InvalidValue,
            "expected a positive size within the supported length range",
        )
    };
    let (size, requested) = prop
        .with_coerced(SIZE, |value| match value {
            Some(Scalar::Length(length)) if (1..=MAX_EMU).contains(&length.emu()) => {
                let points = Size::points(length.points() as f32).map_err(|_| invalid())?;
                Ok((Some(length), points))
            },
            None => Ok((None, Size::Default)),
            _ => Err(invalid()),
        })
        .map_err(|error| error.with_property_wire(name))?;
    let mut staged = package.snapshot();
    let mut changed = false;
    let mut dimensions = Vec::new();
    for group in nodes.chunk_by(|a, b| a.item().leaf()[..2] == b.item().leaf()[..2]) {
        let [sheet, table, _, _] = group[0].item().leaf();
        dimensions.clear();
        for node in group {
            // Equal displayed lengths can differ below one EMU in native points.
            if let (Some(Value::Length(old)), Some(value)) = (node.item().value(key), size)
                && *old == value
            {
                continue;
            }
            let [_, _, row, column] = node.item().leaf();
            dimensions.push(if key == "height" {
                Dimension::Row(row as usize)
            } else {
                Dimension::Column(column as usize)
            });
        }
        if !dimensions.is_empty()
            && let Some(next) = staged
                .with_table_dimension_sizes(
                    SheetSelector::index(sheet as usize),
                    TableSelector::index(table as usize),
                    &dimensions,
                    requested,
                )
                .map_err(|error| failure(error, name))?
        {
            changed = true;
            staged = next;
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
