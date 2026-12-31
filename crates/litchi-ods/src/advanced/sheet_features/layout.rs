//! Automatic table styles and direct row, column and table attributes.

pub(crate) mod bands;
mod markup;
pub(in crate::advanced) use markup::compact;
pub(crate) mod shift;
pub(crate) mod titles;
pub use bands::Bands;

use super::attributes::{field, scope};
use super::{
    Group, MAX_COLUMNS, MAX_ROWS, OFFICE, Rect, Result, STYLE, Span, address,
    append_automatic_styles, automatic_styles, children, column_runs, content, invalid,
    invalid_error, is_element, length_cm, row_runs, run_markup, select_sheet, set_attr,
    splice_sheet,
};
use crate::advanced::{TABLE, start_qname};

/// A worksheet or one logical, zero-based line in it.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub enum Target {
    /// The table itself.
    Sheet,
    /// A single logical row.
    Row(u32),
    /// A single logical column.
    Column(u32),
}

impl Target {
    fn index(self) -> usize {
        match self {
            Self::Sheet => 0,
            Self::Row(_) => 1,
            Self::Column(_) => 2,
        }
    }

    fn family(self) -> &'static str {
        match self {
            Self::Sheet => "table",
            Self::Row(_) => "table-row",
            Self::Column(_) => "table-column",
        }
    }

    fn dimensions(self) -> (&'static str, &'static str) {
        match self {
            Self::Row(_) => ("style:row-height", "style:use-optimal-row-height"),
            _ => ("style:column-width", "style:use-optimal-column-width"),
        }
    }
}

/// Changes to one table or line. Absent fields preserve the source.
#[derive(Default, Debug, PartialEq)]
pub struct Layout {
    /// Tab colour as #RRGGBB. An empty string clears the colour.
    pub tab_color: Option<String>,
    /// Right-to-left table layout.
    pub rtl: Option<bool>,
    /// Hide the sheet or line.
    pub hidden: Option<bool>,
    /// Give a hidden row no style. Only Excel needs one, and it reads no flat
    /// files, where a first automatic style cannot be added.
    pub hidden_without_style: bool,
    /// Sheet protection flag.
    pub protected: Option<bool>,
    /// Zero-based print rectangles. An empty list removes the print area.
    pub print: Option<Vec<Rect>>,
    /// Row height or column width in centimetres.
    pub size_cm: Option<f64>,
    /// Use the optimal height or width.
    pub optimal: Option<bool>,
    /// Default table-cell style. An empty name clears the default.
    pub default_style: Option<String>,
}

/// Table, row and column styles from the automatic style prelude.
#[derive(Debug, Default)]
pub struct Styles {
    names: [std::collections::BTreeMap<String, usize>; 3],
    styles: Vec<Layout>,
}

impl Styles {
    /// Read the automatic styles without traversing the spreadsheet body.
    ///
    /// # Errors
    /// Returns an error for malformed markup.
    pub fn read(xml: &str) -> Result<Self> {
        let mut styles = Self::default();
        let spans = super::super::scan_part(xml, true)?;
        for (i, span) in spans.iter().enumerate() {
            let target = match span.local.as_str() {
                "table-properties" => Target::Sheet,
                "table-row-properties" => Target::Row(0),
                "table-column-properties" => Target::Column(0),
                _ => continue,
            };
            let Some(parent_index) = span.parent else {
                continue;
            };
            let parent = &spans[parent_index];
            if span.namespace.as_deref() != Some(STYLE)
                || !is_element(parent, STYLE, "style")
                || !parent
                    .parent
                    .is_some_and(|p| is_element(&spans[p], OFFICE, "automatic-styles"))
            {
                continue;
            }
            let Some(name) = field(xml, &spans, parent_index, "style:name")? else {
                continue;
            };
            let read = |key: &str| field(xml, &spans, i, key);
            let flag = |key| match read(key).ok()??.as_str() {
                "true" | "1" => Some(true),
                "false" | "0" => Some(false),
                _ => None,
            };
            let mut style = Layout::default();
            if target == Target::Sheet {
                style.tab_color = read("table:tab-color")?;
                style.hidden = flag("table:display").map(|v| !v);
                style.rtl = read("style:writing-mode")?.map(|v| v.starts_with("rl"));
            } else {
                let (size, optimal) = target.dimensions();
                style.size_cm = read(size)?.as_deref().and_then(length_cm);
                style.optimal = flag(optimal);
            }
            styles.names[target.index()].insert(name, styles.styles.len());
            styles.styles.push(style);
        }
        Ok(styles)
    }

    /// Look up the automatic style selected by the worksheet.
    pub fn get(&self, target: Target, name: &str) -> Option<&Layout> {
        self.styles.get(*self.names[target.index()].get(name)?)
    }
}

// Clone the source declaration, including e.g. its master page and page
// breaks. Never change the style shared by the other members of a run.
fn derive(
    xml: &str,
    spans: &[Span],
    target: Target,
    base: Option<&str>,
    changes: &Layout,
) -> Result<(String, Option<super::Splice>)> {
    let family = target.family();
    let property = format!("{family}-properties");
    let (container, names) = automatic_styles(xml, spans);
    let mut candidates = Vec::new();
    let mut source = None;
    if let Some(container) = container {
        for i in children(spans, container, STYLE, "style") {
            if field(xml, spans, i, "style:family")?.as_deref() != Some(family) {
                continue;
            }
            let Some(name) = field(xml, spans, i, "style:name")? else {
                continue;
            };
            if Some(name.as_str()) == base && source.replace(i).is_some() {
                return invalid("ambiguous ODS layout style");
            }
            candidates.push((name, i));
        }
    }
    let mut head_scope = scope(xml, spans, source.or(container).unwrap_or(0))?;
    let mut head;
    let mut body = String::new();
    let mut slot = 0..0;
    let style_tag;
    if let Some(i) = source {
        let style = &spans[i];
        head = xml[style.start..style.tag_end].to_owned();
        style_tag = start_qname(xml, style)?.to_owned();
        if head.ends_with("/>") {
            head.replace_range(head.len() - 2.., ">");
        } else {
            body.push_str(&xml[style.tag_end..style.close_start]);
        }
        match children(spans, i, STYLE, &property).as_slice() {
            [child] => {
                let c = &spans[*child];
                slot = c.start - style.tag_end..c.tag_end - style.tag_end;
            },
            [] => {},
            _ => return invalid("ambiguous ODS layout properties"),
        }
    } else if base.is_some() {
        return invalid("ODS layout needs a local automatic style");
    } else {
        let p = head_scope.prefix(STYLE).unwrap_or("style");
        style_tag = format!("{p}:style");
        head = format!(r#"<{style_tag} {p}:family="{family}">"#);
        if head_scope.prefix(STYLE).is_none() {
            head = super::bind_local(head, "style", STYLE);
            head_scope.include(&head)?;
        }
    }
    let mut props = if slot.is_empty() {
        match head_scope.prefix(STYLE) {
            Some(prefix) => format!("<{prefix}:{property}/>"),
            None => super::bind_local(format!("<style:{property}/>"), "style", STYLE),
        }
    } else {
        body[slot.clone()].to_owned()
    };
    let mut prop_scope = head_scope.clone();
    prop_scope.include(&props)?;
    let mut set_prop = |tag: &str, name: &str, value: Option<&str>| {
        prop_scope.set(
            tag,
            if name.starts_with("table:") {
                TABLE
            } else {
                STYLE
            },
            name,
            value,
        )
    };
    let (size, optimal) = target.dimensions();
    let flag = |v| if v { "true" } else { "false" };
    if let Some(color) = &changes.tab_color {
        props = set_prop(
            &props,
            "table:tab-color",
            (!color.is_empty()).then_some(color),
        )?;
    }
    if let Some(rtl) = changes.rtl {
        props = set_prop(
            &props,
            "style:writing-mode",
            Some(if rtl { "rl-tb" } else { "lr-tb" }),
        )?;
    }
    if target == Target::Sheet
        && let Some(hidden) = changes.hidden
    {
        props = set_prop(&props, "table:display", Some(flag(!hidden)))?;
    }
    if let Some(cm) = changes.size_cm {
        if !cm.is_finite() || cm <= 0. {
            return invalid("invalid ODS dimension");
        }
        props = set_prop(&props, size, Some(&format!("{cm}cm")))?;
        if matches!(target, Target::Column(_)) {
            props = set_prop(&props, "style:rel-column-width", None)?;
        }
    }
    if let Some(auto) = changes.optimal.or(changes.size_cm.map(|_| false)) {
        props = set_prop(&props, optimal, Some(flag(auto)))?;
    }
    body.replace_range(slot, &props);
    body.push_str(&format!("</{style_tag}>"));
    for (name, i) in candidates {
        let span = &spans[i];
        if xml[span.tag_end..span.end] == body
            && xml[span.start..span.tag_end]
                == head_scope.set(&head, STYLE, "style:name", Some(&name))?
        {
            return Ok((name, None));
        }
    }
    let last = names
        .iter()
        .filter_map(|name| name.strip_prefix("LitchiLayout")?.parse::<u64>().ok())
        .max()
        .unwrap_or(0);
    let next = last
        .checked_add(1)
        .ok_or_else(|| invalid_error("ODS layout style names exhausted"))?;
    let name = format!("LitchiLayout{next}");
    let mut splice = append_automatic_styles(
        xml,
        spans,
        head_scope.set(&head, STYLE, "style:name", Some(&name))? + &body,
    )?;
    splice.1 =
        compact(String::from_utf8(splice.1).map_err(|_| invalid_error("invalid layout style"))?)?;
    Ok((name, Some(splice)))
}

pub(crate) fn set(
    source: &[u8],
    sheet: &str,
    target: Target,
    changes: &Layout,
    max: usize,
) -> Result<Vec<u8>> {
    if target == Target::Sheet {
        super::super::validate_color(changes.tab_color.as_deref().filter(|s| !s.is_empty()))?;
        if changes.size_cm.is_some() || changes.optimal.is_some() || changes.default_style.is_some()
        {
            return invalid("row or column layout on an ODS sheet");
        }
    } else if changes.print.is_some()
        || changes.protected.is_some()
        || changes.tab_color.is_some()
        || changes.rtl.is_some()
    {
        return invalid("sheet layout on an ODS row or column");
    }
    if let Some(rects) = &changes.print
        && rects
            .iter()
            .any(|&(r, c, y, x)| r > y || c > x || y >= MAX_ROWS || x >= MAX_COLUMNS)
    {
        return invalid("ODS print range outside the grid");
    }
    let (xml, spans) = content(source)?;
    let table = select_sheet(&xml, &spans, sheet)?;
    // Excel shows a hidden row that has no style, whatever the style says.
    let hides_row = matches!(target, Target::Row(_))
        && changes.hidden == Some(true)
        && !changes.hidden_without_style;
    let mut edits = Vec::new();
    let mut retag = |mut tag: String, index: Option<usize>| -> Result<String> {
        let mut bindings = scope(&xml, &spans, index.unwrap_or(table))?;
        let base = if let Some(i) = index {
            field(&xml, &spans, i, "table:style-name")?
        } else {
            bindings.include(&tag)?;
            None
        };
        let mut set_attr =
            |tag: &str, name: &str, value: Option<&str>| bindings.set(tag, TABLE, name, value);
        if changes.size_cm.is_some()
            || changes.optimal.is_some()
            || changes.tab_color.is_some()
            || changes.rtl.is_some()
            || (target == Target::Sheet && changes.hidden.is_some())
            || (hides_row && base.is_none())
        {
            let (name, splice) = derive(&xml, &spans, target, base.as_deref(), changes)?;
            edits.extend(splice);
            tag = set_attr(&tag, "table:style-name", Some(&name))?;
        }
        if let Some(hidden) = changes.hidden
            && target != Target::Sheet
        {
            tag = set_attr(
                &tag,
                "table:visibility",
                Some(if hidden { "collapse" } else { "visible" }),
            )?;
        }
        if let Some(style) = &changes.default_style {
            tag = set_attr(
                &tag,
                "table:default-cell-style-name",
                (!style.is_empty()).then_some(style),
            )?;
        }
        if let Some(on) = changes.protected {
            tag = set_attr(
                &tag,
                "table:protected",
                Some(if on { "true" } else { "false" }),
            )?;
        }
        if let Some(rects) = &changes.print {
            if !rects.is_empty() {
                tag = set_attr(&tag, "table:print", Some("true"))?;
            }
            let ranges = rects
                .iter()
                .map(|&r| address(sheet, r))
                .collect::<Vec<_>>()
                .join(" ");
            tag = set_attr(
                &tag,
                "table:print-ranges",
                (!ranges.is_empty()).then_some(&ranges),
            )?;
        }
        Ok(tag)
    };
    let (at, runs, repeat) = match target {
        Target::Sheet => {
            let span = &spans[table];
            let tag = retag(xml[span.start..span.tag_end].to_owned(), Some(table))?;
            edits.push((span.start..span.tag_end, tag.into_bytes()));
            return splice_sheet(source, edits, max);
        },
        Target::Row(i) if i < MAX_ROWS => (
            i,
            row_runs(&xml, &spans, table)?,
            "table:number-rows-repeated",
        ),
        Target::Column(i) if i < MAX_COLUMNS => (
            i,
            column_runs(&xml, &spans, table)?,
            "table:number-columns-repeated",
        ),
        _ => return invalid("ODS line is outside the grid"),
    };
    let item = if let Some(run) = runs
        .iter()
        .find(|r| at >= r.first && at - r.first < r.repeat)
    {
        let span = &spans[run.span];
        // Filtered lines also read as hidden, but explicitly hiding one
        // must keep it hidden when the filter is removed.
        if changes.hidden == Some(true)
            && changes.size_cm.is_none()
            && changes.optimal.is_none()
            && changes.default_style.is_none()
            && field(&xml, &spans, run.span, "table:visibility")?.as_deref() == Some("collapse")
            && (!hides_row || field(&xml, &spans, run.span, "table:style-name")?.is_some())
        {
            return Ok(source.to_vec());
        }
        let tag = retag(xml[span.start..span.tag_end].to_owned(), Some(run.span))?;
        if run.repeat == 1 {
            (span.start..span.tag_end, tag.into_bytes())
        } else if matches!(target, Target::Row(_))
            && super::drawing::anchor::objects(&spans, run.span)
                .next()
                .is_some()
            && super::drawing::standard_prefixes(&xml)
        {
            super::drawing::anchor::within(
                &xml,
                &spans,
                run,
                true,
                &[(at, (span.start..span.tag_end, tag.into_bytes()))],
            )?
        } else {
            let group = Group {
                first: at,
                length: 1,
                tag,
                body: xml[span.tag_end..span.end].to_owned(),
            };
            let markup = run_markup(&xml, &spans, run, repeat, &[group])?;
            (span.start..span.end, compact(markup)?)
        }
    } else {
        let table_span = &spans[table];
        let end = runs.last().map_or(0, |r| r.first.saturating_add(r.repeat));
        let mut pos = super::after_rows(&spans, table);
        if matches!(target, Target::Column(_)) {
            if let Some(first) = spans.iter().find(|span| {
                span.parent == Some(table)
                    && span.namespace.as_deref() == Some(TABLE)
                    && matches!(
                        span.local.as_str(),
                        "table-row" | "table-rows" | "table-row-group" | "table-header-rows"
                    )
            }) {
                pos = first.start;
            }
        }
        let bindings = scope(&xml, &spans, table)?;
        let prefix = bindings.prefix(TABLE).unwrap_or("table");
        let (mut tag, tail) = match target {
            Target::Row(_) => (
                format!("<{prefix}:table-row>"),
                format!("<{prefix}:table-cell/></{prefix}:table-row>"),
            ),
            _ => (format!("<{prefix}:table-column/>"), String::new()),
        };
        if bindings.prefix(TABLE).is_none() {
            tag = super::bind_local(tag, prefix, TABLE);
        }
        let mut markup = String::new();
        if at > end {
            let key = repeat.replacen("table:", &format!("{prefix}:"), 1);
            markup.push_str(&set_attr(&tag, &key, Some(&(at - end).to_string()))?);
            markup.push_str(&tail);
        }
        markup.push_str(&retag(tag, None)?);
        markup.push_str(&tail);
        if super::is_self_closing_span(&xml, table_span)? {
            let opening = &xml[table_span.start..table_span.tag_end - 2];
            let name = start_qname(&xml, table_span)?;
            (
                table_span.start..table_span.end,
                format!("{opening}>{markup}</{name}>").into_bytes(),
            )
        } else {
            (pos..pos, markup.into_bytes())
        }
    };
    if matches!(target, Target::Row(_)) {
        shift::notes::resize(&xml, &spans, &runs, at, changes, &mut edits)?;
    }
    edits.push(item);
    splice_sheet(source, edits, max)
}

/// Decode sheet print ranges, including quoted table names.
pub fn print_ranges(value: &str) -> Option<Vec<Rect>> {
    crate::model::structure::split_cell_range_addresses(value)
        .ok()?
        .iter()
        .map(|r| super::parse_address(r).map(|(_, rect)| rect))
        .collect()
}
