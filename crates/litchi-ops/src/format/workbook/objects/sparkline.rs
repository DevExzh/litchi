//! Excel sparkline property names, types and aliases.

use crate::node::spec::PropSpec;
use crate::registry::{Access, Alias, Constraint, Entry, Table};
use crate::value::{
    ColorContext, Tokens,
    ValueType::{self, Bool, Number, Text, Token},
};
use litchi_sheet::sparkline::SparklineType;

pub(crate) fn parse_kind(text: &str) -> Option<SparklineType> {
    match text.to_ascii_lowercase().as_str() {
        "line" => Some(SparklineType::Line),
        "column" => Some(SparklineType::Column),
        "stacked" | "winloss" | "win-loss" => Some(SparklineType::WinLoss),
        _ => None,
    }
}

static EMPTY: Tokens = Tokens::new("displayEmptyCellsAs", &["zero", "gap", "span"], &[]);
const COLOR: ValueType = ValueType::Color(ColorContext::Spreadsheet);

const fn entry(i: u8, name: &'static str, ty: ValueType) -> Entry<u8> {
    Entry {
        spec: PropSpec::new(name, ty),
        access: Access::SetAndAdd(i),
        clear: i != 0 && i != 2,
        constraint: Constraint::None,
    }
}

pub(crate) static TABLE: Table<u8, 21, 4> = Table::new(
    [
        entry(0, super::SPARK[0].name, Text),
        entry(1, super::SPARK[1].name, Text),
        entry(2, super::SPARK[2].name, Text),
        entry(3, "lineWeight", Number),
        entry(4, "displayEmptyCellsAs", Token(&EMPTY)),
        entry(5, "markers", Bool),
        entry(6, "highPoint", Bool),
        entry(7, "lowPoint", Bool),
        entry(8, "firstPoint", Bool),
        entry(9, "lastPoint", Bool),
        entry(10, "negative", Bool),
        entry(11, "displayXAxis", Bool),
        entry(12, "rightToLeft", Bool),
        entry(13, "dateAxis", Bool),
        entry(14, "color", COLOR),
        entry(15, "negativeColor", COLOR),
        entry(16, "markersColor", COLOR),
        entry(17, "firstMarkerColor", COLOR),
        entry(18, "lastMarkerColor", COLOR),
        entry(19, "highMarkerColor", COLOR),
        entry(20, "lowMarkerColor", COLOR),
    ],
    [
        Alias {
            name: "cell",
            entry: 0,
        },
        Alias {
            name: "ref",
            entry: 0,
        },
        Alias {
            name: "data",
            entry: 2,
        },
        Alias {
            name: "range",
            entry: 2,
        },
    ],
);
pub(crate) static PROPS: &[PropSpec] = &TABLE.readable();

use crate::error::{Code, Error, Result};
use crate::props::Props;
use crate::registry::Operation;
use crate::value::{Base, Color, Scalar};
use litchi_core::FileFormat;
use litchi_sheet::{Cell, sparkline::EmptyCells};

/// A missing field retains the source. An explicit null resets the property.
#[derive(Default)]
pub(crate) struct Change {
    pub location: Option<Cell>,
    pub data_range: Option<String>,
    pub kind: Option<Option<SparklineType>>,
    pub line_weight: Option<Option<f64>>,
    pub empty_cells: Option<Option<EmptyCells>>,
    pub flags: [Option<Option<bool>>; 9],
    pub colors: [Option<Option<Color>>; 7],
}

pub(crate) fn change(format: FileFormat, op: Operation, props: &Props<'_>) -> Result<Change> {
    let mut change = Change::default();
    let mut assigned = 0u32;
    for (key, value) in props.iter() {
        let (_, entry) = TABLE
            .resolve(key.as_str())
            .map_err(|e| e.with_property_wire(key.as_str().to_owned()))?;
        entry.prepare(op, value, |i, value| {
            let invalid = |message| Error::new(Code::InvalidValue, message).with_format(format);
            if assigned & (1 << i) != 0 {
                return Err(Error::new(
                    Code::InvalidArgument,
                    "a property was assigned more than once",
                )
                .with_property_wire(entry.spec.name)
                .with_format(format));
            }
            assigned |= 1 << i;
            match (i, value) {
                (0, Some(Scalar::Text(text))) => {
                    change.location = Some(
                        Cell::from_a1(text)
                            .map_err(|_| invalid("expected one destination cell"))?,
                    )
                },
                (1, Some(Scalar::Text(text))) => {
                    change.kind =
                        Some(Some(parse_kind(text).ok_or_else(|| {
                            invalid("expected line, column or winloss")
                        })?))
                },
                (1, None) => change.kind = Some(None),
                (2, Some(Scalar::Text(text))) => change.data_range = Some(text.to_owned()),
                (3, Some(Scalar::Number(number))) => {
                    if !(0.0..=1584.0).contains(&number) {
                        return Err(invalid(
                            "sparkline line weight must be between 0 and 1584 points",
                        ));
                    }
                    change.line_weight = Some(Some(number));
                },
                (3, None) => change.line_weight = Some(None),
                (4, mode) => {
                    change.empty_cells = Some(match mode {
                        Some(Scalar::Token("gap")) => Some(EmptyCells::Gap),
                        Some(Scalar::Token("span")) => Some(EmptyCells::Span),
                        Some(_) => Some(EmptyCells::Zero),
                        None => None,
                    })
                },
                (5..=13, flag) => {
                    change.flags[usize::from(i - 5)] =
                        Some(flag.map(|v| matches!(v, Scalar::Bool(true))))
                },
                (14..=20, color) => {
                    change.colors[usize::from(i - 14)] = Some(match color {
                        Some(Scalar::Color(v))
                            if matches!(v.base(), Base::Rgb(_) | Base::Theme(_)) =>
                        {
                            Some(v)
                        },
                        None => None,
                        _ => return Err(invalid("expected an RGB or theme color")),
                    })
                },
                _ => return Err(invalid("invalid sparkline property")),
            }
            Ok(())
        })?;
    }
    Ok(change)
}
