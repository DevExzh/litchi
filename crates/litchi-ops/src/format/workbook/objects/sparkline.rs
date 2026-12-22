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
