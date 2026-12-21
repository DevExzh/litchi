//! XLSX report settings for existing worksheet pivots.

use super::{
    Commit, Operation, Props, Result, SemanticLimits, Xlsx, admit, authored, invalid,
    part_edit_options,
};
use crate::node::{Value, spec::PropSpec};
use crate::registry::{Access, Constraint, Entry, Table};
use crate::value::{
    Tokens,
    ValueType::{self, Bool, Int, Text, Token},
};
use litchi_xlsx::pivot::{
    Layout, PivotFieldRole, PivotValueFunction as Function, Report, Settings, SortType,
};

static LAYOUT: Tokens = Tokens::new("layout", &["compact", "outline", "tabular"], &[]);
static SUBTOTALS: Tokens = Tokens::new(
    "subtotals",
    &["on", "off"],
    &[
        ("0", 1),
        ("1", 0),
        ("false", 1),
        ("hide", 1),
        ("no", 1),
        ("show", 0),
        ("true", 0),
        ("yes", 0),
    ],
);
static TOTALS: Tokens = Tokens::new(
    "grandTotals",
    &["both", "none", "rows", "cols"],
    &[("false", 1), ("off", 1), ("on", 0), ("true", 0)],
);

const fn set(key: u8, name: &'static str, ty: ValueType) -> Entry<u8> {
    Entry {
        spec: PropSpec::new(name, ty),
        access: Access::Set(key),
        constraint: Constraint::None,
        clear: false,
    }
}
const fn get(name: &'static str, ty: ValueType) -> Entry<u8> {
    Entry::read(PropSpec::new(name, ty))
}
static TABLE: Table<u8, 32, 0> = Table::new(
    [
        set(0, "name", Text),
        set(1, "style", Text),
        set(2, "showRowHeaders", Bool),
        set(3, "showColHeaders", Bool),
        set(4, "showRowStripes", Bool),
        set(5, "showColStripes", Bool),
        set(6, "showLastColumn", Bool),
        set(7, "rowGrandTotals", Bool),
        set(8, "colGrandTotals", Bool),
        set(9, "grandTotalCaption", Text),
        set(10, "layout", Token(&LAYOUT)),
        set(11, "subtotals", Token(&SUBTOTALS)),
        set(12, "blankRows", Bool),
        set(13, "grandTotals", Token(&TOTALS)),
        get("cacheId", Int),
        get("ref", Text),
        get("location", Text),
        get("source", Text),
        get("rows", Text),
        get("cols", Text),
        get("filters", Text),
        get("values", Text),
        get("fieldCount", Int),
        get("dataFieldCount", Int),
        get("refreshOnLoad", Bool),
        get("dataOnRows", Bool),
        get("dataCaption", Text),
        get("repeatLabels", Bool),
        get("axisAsDataField", Bool),
        get("sortByField", Text),
        get("collapsedFields", Text),
        get("dataFieldNumberFormats", Text),
    ],
    [],
);
pub(crate) static PROPS: &[PropSpec] = &TABLE.readable();

fn axis(fields: &[PivotFieldRole]) -> Value<'static> {
    Value::Text(
        fields
            .iter()
            .map(|f| f.field_name.as_str())
            .collect::<Vec<_>>()
            .join(",")
            .into(),
    )
}

fn aggregate(f: Function) -> &'static str {
    match f {
        Function::Sum => "sum",
        Function::Count => "count",
        Function::Average => "avg",
        Function::Min => "min",
        Function::Max => "max",
        Function::CountNums => "countNums",
        Function::Product => "product",
        Function::StdDev => "stdev",
        Function::StdDevP => "stdevp",
        Function::Var => "var",
        Function::VarP => "varp",
        Function::Custom => "custom",
    }
}

pub(crate) fn value(r: &Report, index: usize) -> Option<Value<'_>> {
    let t = &r.table;
    let s = &r.settings;
    let style = &s.style;
    let rows = s.row_grand_totals.unwrap_or(true);
    let cols = s.col_grand_totals.unwrap_or(true);
    Some(match index {
        0 => Value::Text(t.name.as_str().into()),
        1 => Value::Text(style.name.as_deref()?.into()),
        2 => Value::Bool(style.show_row_headers.unwrap_or(true)),
        3 => Value::Bool(style.show_col_headers.unwrap_or(true)),
        4 => Value::Bool(style.show_row_stripes.unwrap_or(false)),
        5 => Value::Bool(style.show_col_stripes.unwrap_or(false)),
        6 => Value::Bool(style.show_last_column.unwrap_or(false)),
        7 => Value::Bool(rows),
        8 => Value::Bool(cols),
        9 => Value::Text(
            s.grand_total_caption
                .as_deref()
                .unwrap_or("Grand Total")
                .into(),
        ),
        10 => Value::Token(match s.layout? {
            Layout::Compact => "compact",
            Layout::Tabular => "tabular",
            Layout::Outline => "outline",
        }),
        11 => Value::Token(if s.subtotals? { "on" } else { "off" }),
        12 => Value::Bool(s.blank_rows.unwrap_or(false)),
        13 => Value::Token(match (rows, cols) {
            (true, true) => "both",
            (true, false) => "rows",
            (false, true) => "cols",
            _ => "none",
        }),
        14 => Value::Int(t.cache_id.into()),
        15 | 16 => Value::Text(t.location_ref.as_str().into()),
        17 => Value::Text(if let Some(name) = &t.source_name {
            name.as_str().into()
        } else {
            let sheet = t.source_sheet.as_deref()?;
            let range = t.source_ref.as_deref()?;
            if sheet.chars().all(|c| c.is_alphanumeric() || c == '_') {
                format!("{sheet}!{range}").into()
            } else {
                format!("'{}'!{range}", sheet.replace('\'', "''")).into()
            }
        }),
        18 => axis(&t.row_fields),
        19 => axis(&t.column_fields),
        20 => axis(&t.filter_fields),
        21 => Value::Text(
            t.data_fields
                .iter()
                .map(|f| format!("{}:{}", f.field_name, aggregate(f.function)))
                .collect::<Vec<_>>()
                .join(",")
                .into(),
        ),
        22 => Value::Int(t.field_names.len() as i64),
        23 => Value::Int(t.data_fields.len() as i64),
        24 => Value::Bool(r.refresh_on_load?),
        25 => Value::Bool(r.data_on_rows),
        26 => Value::Text(r.data_caption.as_str().into()),
        27 => Value::Bool(r.repeat_labels),
        28 => Value::Bool(r.axis_as_data_field),
        29 => Value::Text(
            r.sorted_fields
                .iter()
                .map(|(name, sort)| {
                    format!(
                        "{name}:{}",
                        if *sort == SortType::Ascending {
                            "asc"
                        } else {
                            "desc"
                        }
                    )
                })
                .collect::<Vec<_>>()
                .join(",")
                .into(),
        ),
        30 => Value::Text(r.collapsed_fields.join(",").into()),
        31 if r.number_formats.iter().any(Option::is_some) => Value::Text(
            r.number_formats
                .iter()
                .map(|n| n.map_or_else(String::new, |v| v.to_string()))
                .collect::<Vec<_>>()
                .join(",")
                .into(),
        ),
        _ => return None,
    })
}

impl Xlsx {
    pub(super) fn set_pivot(
        &self,
        sheet: usize,
        index: usize,
        props: &Props<'_>,
        limits: &SemanticLimits,
    ) -> Result<Commit> {
        let mut change = Settings::default();
        let args = admit(&TABLE, Operation::Set, props)?;
        if args.iter().any(|(key, _, _)| *key == 13)
            && args.iter().any(|(key, _, _)| matches!(key, 7 | 8))
        {
            return Err(invalid(
                "grandTotals",
                "use grandTotals or the individual axis flags",
            ));
        }
        for (key, _, arg) in args {
            let flag = Some(arg.flag());
            match key {
                0 => change.name = arg.text(),
                1 => change.style.name = arg.text(),
                2 => change.style.show_row_headers = flag,
                3 => change.style.show_col_headers = flag,
                4 => change.style.show_row_stripes = flag,
                5 => change.style.show_col_stripes = flag,
                6 => change.style.show_last_column = flag,
                7 => change.row_grand_totals = flag,
                8 => change.col_grand_totals = flag,
                9 => change.grand_total_caption = arg.text(),
                10 => {
                    change.layout = Some(match arg.text().as_deref() {
                        Some("outline") => Layout::Outline,
                        Some("tabular") => Layout::Tabular,
                        _ => Layout::Compact,
                    })
                },
                11 => change.subtotals = Some(arg.text().as_deref() == Some("on")),
                12 => change.blank_rows = flag,
                13 => {
                    let total = arg.text();
                    change.row_grand_totals =
                        Some(matches!(total.as_deref(), Some("both" | "rows")));
                    change.col_grand_totals =
                        Some(matches!(total.as_deref(), Some("both" | "cols")));
                },
                _ => unreachable!(),
            }
        }
        let maximum = limits.max_snapshot_bytes();
        let base = self.editor_for_write_with_snapshot_limit(maximum)?;
        let commit = base
            .set_pivot_settings(sheet, index, &change, part_edit_options(&base, maximum))
            .map_err(authored)?;
        let changed = commit.diagnostics().changed();
        let bytes = commit.patch().retained_bytes();
        self.publish_with_limit(base, commit.into_package(), changed, bytes, maximum)
    }
}
