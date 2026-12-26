//! The property vocabulary and read projection of worksheet pivots.
#[cfg(any(feature = "xlsx", feature = "xlsb"))]
#[path = "pivot/request.rs"]
pub(crate) mod request;
use crate::node::{Value, spec::PropSpec};
use crate::value::{
    Tokens,
    ValueType::{self, Bool, Int, Text, Token},
};
use litchi_sheet::pivot::{
    Display, Layout, Order, PivotFieldRole, PivotValueFunction as Function, Report, SortType,
};

static LAYOUT: Tokens = Tokens::new("layout", &["compact", "outline", "tabular", "classic"], &[]);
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
    &[
        ("0", 1),
        ("1", 0),
        ("col", 3),
        ("columns", 3),
        ("false", 1),
        ("no", 1),
        ("off", 1),
        ("on", 0),
        ("row", 2),
        ("true", 0),
        ("yes", 0),
    ],
);

/// A key that a report does not give back.
const fn write(name: &'static str, ty: ValueType, set: bool) -> PropSpec {
    let mut spec = PropSpec::new(name, ty);
    spec.access.get = false;
    spec.access.set = set;
    spec.access.add = true;
    spec
}

const fn set(name: &'static str, ty: ValueType) -> PropSpec {
    let mut spec = PropSpec::new(name, ty);
    spec.access.set = true;
    spec.access.add = true;
    spec
}

// The same index selects both the read projection and the scalar setter.
pub(crate) static PROPS: &[PropSpec] = &[
    set("name", Text),
    set("style", Text),
    set("showRowHeaders", Bool),
    set("showColHeaders", Bool),
    set("showRowStripes", Bool),
    set("showColStripes", Bool),
    set("showLastColumn", Bool),
    set("rowGrandTotals", Bool),
    set("colGrandTotals", Bool),
    set("grandTotalCaption", Text),
    set("layout", Token(&LAYOUT)),
    set("subtotals", Token(&SUBTOTALS)),
    set("blankRows", Bool),
    set("grandTotals", Token(&TOTALS)),
    PropSpec::new("cacheId", Int),
    PropSpec::new("ref", Text),
    PropSpec::new("location", Text),
    set("source", Text),
    set("rows", Text),
    set("cols", Text),
    set("filters", Text),
    set("values", Text),
    PropSpec::new("fieldCount", Int),
    PropSpec::new("dataFieldCount", Int),
    PropSpec::new("refreshOnLoad", Bool),
    PropSpec::new("dataOnRows", Bool),
    PropSpec::new("dataCaption", Text),
    set("repeatLabels", Bool),
    PropSpec::new("axisAsDataField", Bool),
    PropSpec::new("sortByField", Text),
    PropSpec::new("collapsedFields", Text),
    PropSpec::new("dataFieldNumberFormats", Text),
    {
        let mut spec = set("defaultSubtotal", Bool);
        spec.access.get = false;
        spec
    },
    write("position", Text, true),
    write("aggregate", Text, true),
    write("showDrill", Bool, false),
    set("sort", Text),
    set("topN", Text),
    set("labelFilter", Text),
    set("showDataAs", Text),
    set("mergeLabels", Bool),
];

pub(crate) static ORDERS: &[(&str, Order)] = &[
    ("none", Order::Manual),
    ("asc", Order::Ascending),
    ("desc", Order::Descending),
    ("locale", Order::CustomAscending),
    ("locale-desc", Order::CustomDescending),
    ("value-asc", Order::ValueAscending),
    ("value-desc", Order::ValueDescending),
];

// BIFF8 exposes the read-only report keys followed by the original
// cache and source properties.
#[cfg(feature = "xls")]
pub(crate) static XLS: &[PropSpec] = &{
    let mut props = [PROPS[0]; 39];
    let mut i = 0;
    while i < 32 {
        let p = &PROPS[i];
        props[i] = PropSpec::new(p.name, p.ty);
        i += 1;
    }
    props[32] = PropSpec::new("cacheIndex", Int);
    props[33] = PropSpec::new("cacheRecordCount", Int);
    props[34] = PropSpec::new("cacheSaved", Bool);
    props[35] = PropSpec::new("cacheFields", ValueType::List);
    props[36] = PropSpec::new("sourceSheet", Text);
    props[37] = PropSpec::new("sourceRange", Text);
    props[38] = PropSpec::new("sourceName", Text);
    props
};

fn list(len: usize, item: &mut dyn FnMut(&mut String, usize)) -> Value<'static> {
    let mut joined = String::new();
    for i in 0..len {
        if i > 0 {
            joined.push(',');
        }
        item(&mut joined, i);
    }
    Value::Text(joined.into())
}

fn axis(fields: &[PivotFieldRole]) -> Value<'static> {
    list(fields.len(), &mut |s, i| s.push_str(&fields[i].field_name))
}

pub(crate) fn aggregate(f: Function) -> &'static str {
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
    // A binding without details must not imply default settings or empty axes.
    if s.layout.is_none() && s.name.is_none() && !matches!(index, 0 | 14..=16) {
        return None;
    }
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
            Layout::Classic => "classic",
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
        21 => list(t.data_fields.len(), &mut |s, i| {
            let f = &t.data_fields[i];
            s.push_str(&f.field_name);
            s.push(':');
            s.push_str(aggregate(f.function));
            if let Some(mode) = r.displays.get(i)
                && *mode != Display::Normal
            {
                s.push(':');
                s.push_str(display_name(*mode));
            }
        }),
        22 => Value::Int(t.field_names.len() as i64),
        23 => Value::Int(t.data_fields.len() as i64),
        24 => Value::Bool(r.refresh_on_load?),
        25 => Value::Bool(r.data_on_rows),
        26 => Value::Text(r.data_caption.as_str().into()),
        27 => Value::Bool(r.repeat_labels),
        28 => Value::Bool(r.axis_as_data_field),
        29 => list(r.sorted_fields.len(), &mut |s, i| {
            let (name, sort) = &r.sorted_fields[i];
            s.push_str(name);
            s.push_str(if *sort == SortType::Ascending {
                ":asc"
            } else {
                ":desc"
            });
        }),
        30 => Value::Text(r.collapsed_fields.join(",").into()),
        31 if r.number_formats.iter().any(Option::is_some) => {
            list(r.number_formats.len(), &mut |s, i| {
                if let Some(fmt) = r.number_formats[i] {
                    s.push_str(&fmt.to_string());
                }
            })
        },
        36 if r.uniform_sort() => Value::Text(
            ORDERS
                .iter()
                .find(|(_, o)| *o == r.selection.order.unwrap_or_default())?
                .0
                .into(),
        ),
        37 => Value::Text(r.selection.top_n?.to_string().into()),
        38 => Value::Text(r.selection.label_filter.as_deref()?.into()),
        39 if r.displays_known => {
            let mode = *r.displays.first()?;
            if !r.displays.iter().all(|v| *v == mode) {
                return None;
            }
            Value::Text(display_name(mode).into())
        },
        40 => Value::Bool(s.merge_labels.unwrap_or(false)),
        _ => return None,
    })
}

pub(crate) fn display_name(mode: Display) -> &'static str {
    match mode {
        Display::RunningTotal => "runningTotal",
        Display::PercentDifference => "percentDifference",
        _ => mode.xml(),
    }
}
