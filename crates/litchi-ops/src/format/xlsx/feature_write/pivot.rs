//! XLSX worksheet pivot creation and report settings.

use super::{
    Code, Commit, Props, Result, SemanticLimits, Xlsx, authored, error, invalid, part_edit_options,
};
use crate::node::{Value, spec::PropSpec};

use crate::value::{
    Scalar, Tokens,
    ValueType::{self, Bool, Int, Text, Token},
};
use litchi_xlsx::pivot::{
    Create, Display, Layout, Order, PivotFieldRole, PivotValueFunction as Function, Report,
    SortType, fields::Subtotal,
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

static ORDERS: &[(&str, Order)] = &[
    ("none", Order::Manual),
    ("asc", Order::Ascending),
    ("desc", Order::Descending),
    ("locale", Order::CustomAscending),
    ("locale-desc", Order::CustomDescending),
    ("value-asc", Order::ValueAscending),
    ("value-desc", Order::ValueDescending),
];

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
        27 => Value::Bool(s.repeat_labels?),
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

static ALIASES: &[(&str, usize)] = &[
    ("insertBlankRow", 12),
    ("insertBlankRows", 12),
    ("blankRow", 12),
    ("blankLine", 12),
    ("blankLines", 12),
    ("repeatItemLabels", 27),
    ("repeatAllLabels", 27),
    ("fillDownLabels", 27),
    ("src", 17),
    ("pos", 33),
    ("row", 18),
    ("rowField", 18),
    ("rowFields", 18),
    ("col", 19),
    ("column", 19),
    ("columns", 19),
    ("colField", 19),
    ("colFields", 19),
    ("columnField", 19),
    ("columnFields", 19),
    ("filter", 20),
    ("filterField", 20),
    ("filterFields", 20),
    ("value", 21),
    ("valueField", 21),
    ("valueFields", 21),
    ("columnGrandTotals", 8),
    ("bandedRows", 4),
    ("showColumnStripes", 5),
    ("bandedCols", 5),
    ("bandedColumns", 5),
    ("showColumnHeaders", 3),
];

fn index(key: &str, add: bool) -> Option<usize> {
    if let Some((_, i)) = ALIASES
        .iter()
        .find(|(name, _)| name.eq_ignore_ascii_case(key))
    {
        return Some(*i);
    }
    PROPS.iter().position(|p| {
        (if add { p.access.add } else { p.access.set }) && p.name.eq_ignore_ascii_case(key)
    })
}

fn function(text: &str, key: &'static str) -> Result<Subtotal> {
    use Subtotal::*;
    static FUNCTIONS: &[Subtotal] = &[
        Sum, Count, CountNums, Min, Max, Product, Average, StdDev, StdDevP, Var, VarP,
    ];
    static NAMES: &[(&str, Subtotal)] = &[
        ("avg", Average),
        ("countNum", CountNums),
        ("std", StdDev),
        ("stdev", StdDev),
        ("stdp", StdDevP),
        ("stdevp", StdDevP),
        ("variance", Var),
    ];
    let text = text.trim();
    let same = |name: &str| name.eq_ignore_ascii_case(text);
    (NAMES.iter().find(|(name, _)| same(name)).map(|(_, f)| *f))
        .or_else(|| FUNCTIONS.iter().copied().find(|f| same(f.as_str())))
        .ok_or_else(|| invalid(key, "unknown pivot aggregate"))
}

fn display_name(mode: Display) -> &'static str {
    match mode {
        Display::RunningTotal => "runningTotal",
        Display::PercentDifference => "percentDifference",
        _ => mode.xml(),
    }
}

fn display(part: &str) -> Option<Display> {
    use Display::*;
    static MODES: &[Display] = &[
        Normal,
        PercentOfTotal,
        PercentOfCol,
        PercentOfRow,
        RunningTotal,
        Index,
        Difference,
        PercentDifference,
    ];
    let part = part.trim().replace('_', "");
    if part.eq_ignore_ascii_case("percentOfColumn") {
        return Some(PercentOfCol);
    }
    MODES.iter().copied().find(|mode| {
        display_name(*mode).eq_ignore_ascii_case(&part) || mode.xml().eq_ignore_ascii_case(&part)
    })
}

fn unavailable_mode(value: &str) -> bool {
    let value = value.trim().replace('_', "");
    [
        "percentOfParent",
        "rankAscending",
        "rankDescending",
        "percent",
    ]
    .iter()
    .any(|s| s.eq_ignore_ascii_case(&value))
}

/// Split `Field:function:display` from the right, since a heading may hold
/// colons. Anything unknown stays in the name, which then matches no heading.
fn measure(tuple: &str) -> Result<(&str, Option<Subtotal>, Option<Display>)> {
    let mut calculation = None;
    let mut name = tuple;
    let mut subtotal = None;
    let mut unavailable = false;
    if tuple
        .rsplit_once(':')
        .is_some_and(|(_, last)| unavailable_mode(last))
    {
        unavailable = true;
    }
    // A display mode, then an aggregate, each of them optional.
    if let Some((rest, last)) = name.rsplit_once(':') {
        if let Some(mode) = display(last) {
            calculation = Some(mode);
            name = rest;
        } else if let Some((rest, mode)) = rest.rsplit_once(':') {
            // A caption follows both or is marked by `name=`.
            unavailable |= display(mode).is_some()
                && function(last, "values").is_err()
                && (rest.rsplit(':').next()).is_some_and(|f| function(f, "values").is_ok());
        }
    }
    unavailable |= tuple.split(':').skip(1).any(|part| {
        (part.trim().get(..5)).is_some_and(|start| start.eq_ignore_ascii_case("name="))
    });
    if unavailable {
        return Err(error(
            Code::UnsupportedProperty,
            "unsupported pivot calculation or custom caption",
        )
        .with_property_wire("values"));
    }
    if let Some((rest, last)) = name.rsplit_once(':') {
        subtotal = function(last, "values").ok();
        if subtotal.is_some() || last.trim().is_empty() {
            name = rest;
        }
    }
    Ok((name, subtotal, calculation))
}

/// Whether a key needs the report to be written again.
const fn rebuilds(i: usize) -> bool {
    matches!(i, 17..=21 | 33 | 34 | 36..=40)
}

/// The fields and measures of a report as a request.
fn current(report: &Report) -> Create {
    let names = |fields: &[PivotFieldRole]| fields.iter().map(|f| f.field_name.clone()).collect();
    let mut request = Create::default();
    let table = &report.table;
    request.rows = names(&table.row_fields);
    request.cols = names(&table.column_fields);
    request.filters = names(&table.filter_fields);
    for field in &table.data_fields {
        let subtotal = function(aggregate(field.function), "values").unwrap_or(Subtotal::Sum);
        request.values.push((field.field_name.clone(), subtotal));
    }
    request
}

/// Read the properties of a new report, or those that change `present`.
fn parse(props: &Props<'_>, add: bool, present: Option<&Report>) -> Result<Create> {
    let mut request = present.map(current).unwrap_or_default();
    // What `get` reports stays as it is, whatever the headings hold.
    let kept = |i, new: &str| {
        let old = present.and_then(|report| value(report, i));
        matches!(old, Some(Value::Text(old)) if old == new)
    };
    let change = &mut request.settings;
    let mut values = None;
    let mut mode = None;
    let mut defaults = vec![Subtotal::Sum];
    let mut seen = [false; PROPS.len()];
    for (key, prop) in props.iter() {
        let Some(i) = index(key.as_str(), add) else {
            return Err(error(
                Code::UnsupportedProperty,
                "unknown or read-only pivot property",
            )
            .with_property_wire(key.as_str()));
        };
        let spec = &PROPS[i];
        if std::mem::replace(&mut seen[i], true) {
            return Err(error(Code::InvalidArgument, "duplicate pivot property")
                .with_property_wire(key.as_str()));
        }
        prop.with_coerced(spec.ty, |v| {
            use Scalar::{Bool, Text, Token};
            match (i, v) {
                (0, Some(Text(v))) => change.name = Some(v.to_owned()),
                (1, Some(Text(v))) => change.style.name = Some(v.to_owned()),
                (2, Some(Bool(v))) => change.style.show_row_headers = Some(v),
                (3, Some(Bool(v))) => change.style.show_col_headers = Some(v),
                (4, Some(Bool(v))) => change.style.show_row_stripes = Some(v),
                (5, Some(Bool(v))) => change.style.show_col_stripes = Some(v),
                (6, Some(Bool(v))) => change.style.show_last_column = Some(v),
                (7, Some(Bool(v))) => change.row_grand_totals = Some(v),
                (8, Some(Bool(v))) => change.col_grand_totals = Some(v),
                (9, Some(Text(v))) => change.grand_total_caption = Some(v.to_owned()),
                (10, Some(Token(v))) => {
                    change.layout = Some(match v {
                        "classic" => Layout::Classic,
                        "outline" => Layout::Outline,
                        "tabular" => Layout::Tabular,
                        _ => Layout::Compact,
                    })
                },
                (11, Some(Token(v))) => change.subtotals = Some(v == "on"),
                (12, Some(Bool(v))) => change.blank_rows = Some(v),
                (13, Some(Token(v))) => {
                    change.row_grand_totals = Some(matches!(v, "both" | "rows"));
                    change.col_grand_totals = Some(matches!(v, "both" | "cols"));
                },
                (17..=21, Some(Text(v))) if kept(i, v) => {},
                (17, Some(Text(v))) if add || !v.trim().is_empty() => {
                    request.source = v.to_owned();
                },
                (18..=20, Some(Text(v))) => {
                    let axis = match i {
                        18 => &mut request.rows,
                        19 => &mut request.cols,
                        _ => &mut request.filters,
                    };
                    // Blanks matter only where two headings differ in them.
                    let names = v.split(',').filter(|name| !name.trim().is_empty());
                    *axis = names.map(str::to_owned).collect();
                },
                (21, Some(Text(v))) => values = Some(v.to_owned()),
                (33, Some(Text(v))) => {
                    request.position = Some(
                        litchi_sheet::Cell::from_a1(v.trim())
                            .map_err(|_| invalid("position", "expected an A1 address"))?,
                    )
                },
                (34, Some(Text(v))) => {
                    defaults.clear();
                    for name in v.split(',') {
                        defaults.push(match name.trim() {
                            "" => Subtotal::Sum,
                            name => function(name, "aggregate")?,
                        });
                    }
                },
                (36, Some(Text(v))) => {
                    request.selection.order = Some(if v.trim().is_empty() {
                        Order::Manual
                    } else {
                        ORDERS
                            .iter()
                            .find(|(k, _)| k.eq_ignore_ascii_case(v.trim()))
                            .ok_or_else(|| invalid("sort", "unknown pivot sort order"))?
                            .1
                    });
                },
                (37, Some(Text(""))) if !add => request.selection.clear_top = true,
                (37, Some(Text(v))) => {
                    request.selection.top_n = Some(
                        v.trim()
                            .parse()
                            .ok()
                            .filter(|&n| n > 0)
                            .ok_or_else(|| invalid("topN", "expected a positive integer"))?,
                    )
                },
                (38, Some(Text(v))) => request.selection.label_filter = Some(v.to_owned()),
                (39, Some(Text(v))) => {
                    mode = Some(display(v).ok_or_else(|| {
                        if unavailable_mode(v) {
                            error(Code::UnsupportedProperty, "unsupported pivot display mode")
                        } else {
                            invalid("showDataAs", "unknown pivot display mode")
                        }
                    })?);
                },
                (35, Some(Bool(v))) => request.show_drill = Some(v),
                (40, Some(Bool(v))) => change.merge_labels = Some(v),
                (27, Some(Bool(v))) => change.repeat_labels = Some(v),
                (32, Some(Bool(v))) => change.default_subtotal = Some(v),
                _ => return Err(invalid(spec.name, "the property cannot be cleared")),
            }
            Ok(())
        })
        .map_err(|e| e.with_property_wire(key.as_str()))?;
    }
    let merging = change
        .merge_labels
        .or_else(|| present?.settings.merge_labels)
        == Some(true);
    let repeating = change
        .repeat_labels
        .or_else(|| Some(present?.repeat_labels))
        == Some(true);
    if merging && repeating && (change.merge_labels.is_some() || change.repeat_labels.is_some()) {
        return Err(
            error(Code::UnsupportedProperty, "use merged or repeated labels").with_property_wire(
                if change.merge_labels.is_some() {
                    "mergeLabels"
                } else {
                    "repeatLabels"
                },
            ),
        );
    }
    if seen[13] && (seen[7] || seen[8]) {
        return Err(invalid(
            "grandTotals",
            "use grandTotals or the individual axis flags",
        ));
    }
    if seen[11] && seen[32] {
        return Err(invalid("subtotals", "use subtotals or defaultSubtotal"));
    }

    if add {
        if !seen[17] {
            return Err(super::missing("source", "a pivot needs a source"));
        }
        if !seen[21] {
            return Err(super::missing("values", "a pivot needs a value field"));
        }
    }
    // The aggregates line up with the values. The last one also covers the
    // values after it, so that a single one is the default of all.
    let default = |i: usize| defaults[i.min(defaults.len() - 1)];
    if let Some(values) = values {
        request.values.clear();
        for (i, tuple) in values.split(',').enumerate() {
            if tuple.trim().is_empty() {
                continue;
            }
            let (name, subtotal, calculation) = measure(tuple)?;
            request
                .displays
                .push(calculation.or(mode).unwrap_or_default());
            let subtotal = subtotal.unwrap_or_else(|| default(i));
            request.values.push((name.to_owned(), subtotal));
        }
    } else if seen[34] && !seen[21] {
        for (i, (_, subtotal)) in request.values.iter_mut().enumerate() {
            *subtotal = default(i);
        }
    }
    if !add {
        for (key, missing, reason) in [
            (
                "blankRows",
                change.blank_rows == Some(true) && request.rows.is_empty(),
                "blank rows need a row field",
            ),
            (
                "repeatLabels",
                change.repeat_labels == Some(true)
                    && request.rows.is_empty()
                    && request.cols.is_empty(),
                "repeated labels need an axis field",
            ),
            (
                "showDataAs",
                mode.is_some() && request.values.is_empty(),
                "display calculations need a value field",
            ),
        ] {
            if missing {
                return Err(error(Code::UnsupportedProperty, reason).with_property_wire(key));
            }
        }
    }
    if let Some(mode) = mode
        && request.displays.is_empty()
    {
        request.displays.resize(request.values.len(), mode);
    }
    Ok(request)
}

/// The key in the call that names a property.
fn spelled<'p>(name: &str, props: &'p Props<'_>) -> Option<&'p str> {
    let i = index(name, true)?;
    let mut keys = props.iter().map(|(key, _)| key.as_str());
    keys.find(|key| index(key, true) == Some(i))
}

fn named(e: crate::Error, props: &Props<'_>) -> crate::Error {
    match e.property_wire().and_then(|name| spelled(name, props)) {
        Some(key) => e.with_property_wire(key),
        None => e,
    }
}

/// Name the property that an error is about as the caller spelled it. What
/// concerns the whole report belongs to the key `first` of a change.
fn refusal(e: litchi_xlsx::Error, props: &Props<'_>, first: Option<&str>) -> crate::Error {
    use litchi_core::edit::RefusalKind::InvalidValue;
    // A new source can lack a field that the caller did not name.
    let blamed = |key| {
        spelled(key, props)
            .or_else(|| {
                (key == "showDataAs")
                    .then(|| spelled("values", props))
                    .flatten()
            })
            .or_else(|| spelled("source", props))
            .unwrap_or(key)
    };
    let (name, nonsense, text) = match &e {
        litchi_xlsx::Error::Refused(e) => (
            blamed(e.operation()),
            e.kind() == InvalidValue,
            e.reason().to_owned(),
        ),
        litchi_xlsx::Error::PivotField { key, .. } => (blamed(key), true, e.to_string()),
        litchi_xlsx::Error::PivotOccupied(_) => ("position", true, e.to_string()),
        litchi_xlsx::Error::PivotContent(_) => ("", false, e.to_string()),
        _ => return authored(e),
    };
    let key = spelled(name, props);
    // A change can meet wrong values that its caller did not give.
    let code = if nonsense && (key.is_some() || first.is_none()) {
        Code::InvalidValue
    } else {
        Code::UnsupportedProperty
    };
    let known = || index(name, true).map_or("source", |_| name);
    error(code, text).with_property_wire(key.or(first).unwrap_or_else(known))
}

impl Xlsx {
    pub(super) fn add_pivot(
        &self,
        sheet: usize,
        props: &Props<'_>,
        limits: &SemanticLimits,
    ) -> Result<(Commit, super::Path<'static>)> {
        let maximum = limits.max_snapshot_bytes();
        let base = self.editor_for_write_with_snapshot_limit(maximum)?;
        let request = parse(props, true, None).map_err(|e| named(e, props))?;
        let (commit, i) = base
            .add_pivot(sheet, &request, part_edit_options(&base, maximum))
            .map_err(|e| refusal(e, props, None))?;
        let bytes = commit.patch().retained_bytes();
        let commit = self.publish_with_limit(base, commit.into_package(), true, bytes, maximum)?;
        Ok((commit, super::feature_path(sheet, "pivottable", Some(i))))
    }
}

impl Xlsx {
    pub(super) fn remove_pivot(
        &self,
        base: litchi_xlsx::Package,
        sheet: usize,
        index: usize,
        maximum: usize,
    ) -> Result<Commit> {
        let commit = base.remove_pivot(sheet, index, part_edit_options(&base, maximum))?;
        let bytes = commit.patch().retained_bytes();
        self.publish_with_limit(base, commit.into_package(), true, bytes, maximum)
    }

    pub(super) fn set_pivot(
        &self,
        sheet: usize,
        index: usize,
        props: &Props<'_>,
        limits: &SemanticLimits,
    ) -> Result<Commit> {
        let maximum = limits.max_snapshot_bytes();
        let base = self.editor_for_write_with_snapshot_limit(maximum)?;
        let mut keys = props.iter().map(|(key, _)| key.as_str());
        let first = keys.find(|key| self::index(key, false).is_some_and(rebuilds));
        let mut reports = Vec::new();
        let labels = spelled("repeatLabels", props).or_else(|| spelled("blankRows", props));
        if (first.is_some() || labels.is_some())
            && let Some(sheet) = base.workbook_ref().sheet(sheet).map_err(authored)?
        {
            reports = sheet.pivot_reports().map_err(authored)?;
        }
        let request = parse(props, false, reports.get(index)).map_err(|e| named(e, props))?;
        let options = part_edit_options(&base, maximum);
        let settings = || {
            base.set_pivot_settings(sheet, index, &request.settings, options)
                .map_err(|e| {
                    refusal(
                        e,
                        props,
                        labels.or_else(|| {
                            props
                                .iter()
                                .map(|(k, _)| k.as_str())
                                .find(|k| matches!(self::index(k, false), Some(7..=13 | 32)))
                        }),
                    )
                })
        };
        let commit = match first.or(labels) {
            Some(key) => match base.change_pivot(sheet, index, &request, options) {
                Ok(commit) => commit,
                // The existing settings editor can request a refresh even for
                // reports with layouts or extensions we cannot regenerate.
                Err(litchi_xlsx::Error::PivotContent(_) | litchi_xlsx::Error::Refused(_))
                    if first.is_none() =>
                {
                    settings()?
                },
                Err(e) => return Err(refusal(e, props, Some(key))),
            },
            None => settings()?,
        };
        let changed = commit.diagnostics().changed();
        let bytes = commit.patch().retained_bytes();
        self.publish_with_limit(base, commit.into_package(), changed, bytes, maximum)
    }
}
