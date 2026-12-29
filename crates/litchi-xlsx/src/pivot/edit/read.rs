//! Read a stored report as the request that makes it, and refuse what a
//! rewritten report would lose.

use std::collections::HashMap;

use super::{Existing, tree::Element};
use crate::cell::{Value, View};
use crate::error::{Error, Result, malformed};
use crate::part_edit::Staged;
use crate::pivot::cache::Item;
use crate::pivot::create::keep::{Keep, Kept, Label, Measure};
use crate::pivot::create::source::identity;
use crate::pivot::fields::{Field, Subtotal};
use crate::pivot::{AxisType, Create, Layout, PivotAxis, Report, Settings};
use crate::sheet::key;
use crate::{Address, Cell, Worksheet};
use litchi_opc::PackURI;
use litchi_opc::constants::content_type as ct;

/// The attributes and children that a rewritten report has as well. An
/// attribute can be listed with the one value that means nothing. A star
/// allows all other attributes, which remain. Elements without a line hold
/// what follows from the others, so that nobody has to look into them.
static KNOWN: &[(&str, &str)] = &[
    (
        "pivotTableDefinition",
        "* dataOnRows=0 dataPosition= gridDropZones=0 mergeItem showDrill=1 showHeaders=1 \
         showError=0 showMissing=1 missingCaption= showEmptyRow=0 showEmptyCol=0 \
         subtotalHiddenItems=0 showMultipleLabel=1 pageWrap=0 pageOverThenDown=0 \
         asteriskTotals=0 visualTotals=1 <location <pivotFields <rowFields <rowItems \
         <colFields <colItems <pageFields <dataFields <pivotTableStyleInfo <filters <extLst",
    ),
    ("location", "* colPageCount=1"),
    ("pivotFields", "count <pivotField"),
    (
        "pivotField",
        "name axis dataField compact outline subtotalTop showAll defaultSubtotal numFmtId \
         includeNewItemsInFilter sortType showDropDowns=1 dragToRow=1 dragToCol=1 \
         dragToPage=1 dragToData=1 dragOff=1 topAutoShow=1 itemPageCount=10 measureFilter \
         multipleItemSelectionAllowed=0 insertBlankRow insertPageBreak=0 hideNewItems=0 <items <autoSortScope <extLst",
    ),
    ("autoSortScope", "<pivotArea"),
    (
        "pivotArea",
        "dataOnly=0 outline=0 fieldPosition=0 <references",
    ),
    ("references", "count=1 <reference"),
    ("reference", "field=4294967294 count=1 selected=0 <x"),
    ("x", "v=0"),
    ("filters", "count <filter"),
    (
        "filter",
        "fld type id stringValue1 stringValue2 iMeasureFld=0 <autoFilter",
    ),
    ("autoFilter", "ref=A1 <filterColumn"),
    ("filterColumn", "colId=0 <top10 <customFilters"),
    ("top10", "val filterVal top=1 percent=0"),
    ("customFilters", "and <customFilter"),
    ("customFilter", "val operator"),
    ("items", "count <item"),
    ("item", "x t m s h=0 sd=1"),
    ("pageFields", "count <pageField"),
    ("pageField", "fld hier"),
    ("dataFields", "count <dataField"),
    (
        "dataField",
        "name fld subtotal showDataAs baseField baseItem numFmtId",
    ),
    ("extLst", "<ext"),
    (
        "pivotCacheDefinition",
        "* <cacheSource <cacheFields <extLst",
    ),
    ("cacheSource", "type=worksheet <worksheetSource"),
    ("worksheetSource", "ref name sheet"),
    ("cacheFields", "count <cacheField"),
    (
        "cacheField",
        "name numFmtId databaseField uniqueList sqlType hierarchy=0 level=0 <sharedItems",
    ),
];

// A fresh report does not inherit workbook-specific captions and formats.
// Use the same element and item checks as a structural edit.
pub(in crate::pivot) fn replayable(xml: &[u8]) -> bool {
    let Ok(root) = Element::parse(xml) else {
        return false;
    };
    lost(&root).is_none()
        && !root.flag("fieldPrintTitles", false)
        && root.attr("indent").is_none_or(|n| n == "0")
        && ![
            "rowHeaderCaption",
            "colHeaderCaption",
            "missingCaption",
            "errorCaption",
        ]
        .iter()
        .any(|name| root.attr(name).is_some())
        && root
            .list("pivotFields")
            .iter()
            .all(|f| f.attr("name").is_none() && !f.flag("showAll", true))
        && root
            .list("dataFields")
            .iter()
            .all(|f| f.attr("numFmtId").is_none())
}

/// The first thing in an element that a rewritten report would lose.
fn lost(element: &Element) -> Option<String> {
    let (_, known) = KNOWN.iter().find(|(name, _)| **name == *element.name)?;
    for (name, value) in &element.attrs {
        let rule = known.split_ascii_whitespace().find_map(|rule| {
            let rest = rule.strip_prefix(&**name)?;
            (rest.is_empty() || rest.starts_with('=')).then_some(rest)
        });
        let value = match &**value {
            "true" => "1",
            "false" => "0",
            value => value,
        };
        let fine = match rule {
            Some(rule) => rule.is_empty() || rule[1..] == *value,
            // A source with a relationship is in another workbook.
            None if name.contains(':') => known.starts_with('*') || !name.ends_with(":id"),
            None => known.starts_with('*') || &**name == "xmlns",
        };
        if !fine {
            return Some(format!("{name}=\"{value}\" in {}", element.name));
        }
    }
    // Excel saves a literal equality as a list. Only accept the singleton
    // that represents the same caption, with no additional criteria.
    if &*element.name == "filter"
        && element.attr("type") == Some("captionEqual")
        && let [auto] = element.children.as_slice()
        && let [column] = auto.children.as_slice()
        && let [list] = column.children.as_slice()
        && let [item] = list.children.as_slice()
        && &*auto.name == "autoFilter"
        && auto.attrs.len() == 1
        && auto.attr("ref") == Some("A1")
        && &*column.name == "filterColumn"
        && column.attrs.len() == 1
        && column.number("colId") == Some(0)
        && &*list.name == "filters"
        && list.attrs.is_empty()
        && &*item.name == "filter"
        && item.attrs.len() == 1
        && item.children.is_empty()
        && item
            .attr("val")
            .is_some_and(|v| Some(v) == element.attr("stringValue1"))
    {
        return None;
    }
    element.children.iter().find_map(|child| {
        let listed = |rule: &str| rule.strip_prefix('<') == Some(&*child.name);
        if known.split_ascii_whitespace().any(listed) {
            return lost(child);
        }
        Some(format!("the element {}", child.name))
    })
}

#[cold]
#[inline(never)]
fn unavailable(what: impl Into<String>) -> Error {
    Error::PivotContent(what.into())
}

fn layout(field: &Element) -> Layout {
    match (field.flag("compact", true), field.flag("outline", true)) {
        (_, false) => Layout::Tabular,
        (true, true) => Layout::Compact,
        (false, true) => Layout::Outline,
    }
}

/// The layout of the fields on the axes, since the table holds that of new
/// ones.
fn layout_of(root: &Element, table: Option<Layout>) -> Layout {
    let mut fields = root.list("pivotFields").iter();
    let field = fields.find(|f| matches!(f.attr("axis"), Some("axisRow" | "axisCol")));
    field.map_or(table.unwrap_or(Layout::Compact), layout)
}

/// The flags of a field and its members.
fn field(element: &Element, members: &[Item], table: Layout) -> Result<Kept> {
    let axis = element.attr("axis").map(AxisType::parse_str);
    if matches!(axis, Some(AxisType::AxisRow | AxisType::AxisCol)) {
        if layout(element) != table {
            return Err(unavailable("fields of different layouts"));
        }
        if element.flag("showAll", true) {
            return Err(unavailable("items without data"));
        }
        if axis == Some(AxisType::AxisRow)
            && table != Layout::Tabular
            && element.flag("defaultSubtotal", true)
            && !element.flag("subtotalTop", true)
        {
            return Err(unavailable("subtotals below their groups"));
        }
    }
    Ok(Kept {
        field: Field {
            name: element.text("name")?,
            include_new_items_in_filter: (element.attr("includeNewItemsInFilter"))
                .map(|_| element.flag("includeNewItemsInFilter", false)),
            default_subtotal: element.flag("defaultSubtotal", true),
            num_fmt_id: element.number("numFmtId").filter(|id| *id > 0),
            subtotal_top: element.flag("subtotalTop", true),
            axis,
            ..Field::default()
        },
        members: (element.list("items").iter())
            // A missing item is one that the source no longer holds.
            .filter(|item| !item.flag("m", false))
            .filter_map(|item| members.get(item.number("x")? as usize))
            .map(identity)
            .collect(),
    })
}

/// The members of a cache field.
pub(super) fn members(field: &Element) -> Result<Vec<Item>> {
    (field.list("sharedItems").iter())
        .map(|item| {
            let text = item.text("v")?.unwrap_or_default();
            Ok(match &*item.name {
                "s" => Item::String(text),
                "n" => Item::Number(text.parse().map_err(malformed)?),
                "b" => Item::Boolean(item.flag("v", false)),
                "d" => Item::DateTime(text),
                "e" => Item::Error(text),
                _ => Item::Missing,
            })
        })
        .collect()
}

/// The saved cells of a report, addressed from its top left cell.
struct Saved<'a> {
    sheet: &'a Worksheet,
    start: Address,
}

impl Saved<'_> {
    fn at(&self, row: u32, column: u32) -> Option<Address> {
        let start = self.start;
        Address::at(start.row().get() + row, start.column().get() + column).ok()
    }

    #[inline(never)]
    fn text(&self, row: u32, column: u32) -> Option<String> {
        match self.sheet.cell(self.at(row, column)?).ok()? {
            View::Stored(Cell::Value(Value::Text(text))) => Some(text.as_str().to_owned()),
            _ => None,
        }
    }

    /// The format of a cell and its number format, unless somebody gave the
    /// cell a font, fill or border.
    #[inline(never)]
    fn style(&self, row: u32, column: u32) -> Option<(u32, u32)> {
        let Some(style) = self.sheet.style(self.at(row, column)?).ok()? else {
            return Some((0, 0));
        };
        let format = style.format().ok()?;
        let number = crate::style::cell_format::raw::number_format_id(&format.number_format());
        let own =
            format.has_default_font() && format.has_default_fill() && format.has_default_border();
        own.then_some((style.raw(), number))
    }
}

pub(super) struct Stored {
    pub request: Create,
    pub keep: Keep,
    pub cache: PackURI,
    /// What the user and the program that saved the cache decided about it.
    pub refresh_on_load: bool,
    pub versions: [u8; 3],
}

impl Existing {
    /// Read the report with everything that shapes it. `before` is the
    /// definition that the saved cells show, and `report` the present one.
    pub(super) fn stored(
        &self,
        stage: &Staged,
        target: &Worksheet,
        before: &Element,
        report: &Report,
    ) -> Result<Stored> {
        let root = &self.definition;
        let part = stage.opc().get_part(&self.uri)?;
        if !part.blob()[root.span.start..].starts_with(b"<pivotTableDefinition") {
            return Err(unavailable("prefixed markup"));
        }
        let table = &report.table;
        let mut headless = false;
        let mut unknown = false;
        for child in root.list("extLst").iter().flat_map(|ext| &ext.children) {
            headless |= child.flag("hideValuesRow", false);
            unknown |= !child.children.is_empty();
        }
        if unknown
            || (table.data_layout.as_ref()).is_some_and(|(axis, at)| {
                !matches!(axis, PivotAxis::Column) || *at < table.column_fields.len()
            })
            || self.pages.len() != table.filter_fields.len()
        {
            return Err(unavailable(
                "extended content or an unusual place for its values or filters",
            ));
        }
        let cache = (part.rels().iter())
            .filter(|rel| !rel.is_external() && rel.reltype().ends_with("/pivotCacheDefinition"))
            .find_map(|rel| rel.target_partname().ok())
            .ok_or_else(|| unavailable("no cache"))?;
        let part = stage.opc().get_part(&cache)?;
        crate::source_limits::validate_xml_limits(part.blob(), stage.opc().read_limits())?;
        let source = Element::parse(part.blob())?;
        let columns = source.list("cacheFields");
        let fields = root.list("pivotFields");
        if let Some(what) = lost(root).or_else(|| lost(&source)) {
            return Err(unavailable(what));
        }
        if part.content_type() != ct::SML_PIVOT_CACHE_DEFINITION
            || fields.len() != columns.len()
            || table.field_names.len() != columns.len()
        {
            return Err(unavailable("a cache with other fields"));
        }

        if let Some(filters) = root.child("filters") {
            let n = usize::from(report.selection.top_n.is_some())
                + usize::from(report.selection.saved.is_some());
            if n == 0
                || n != filters.children.len()
                || (n > 1 && !root.flag("multipleFieldFilters", true))
                || root
                    .children
                    .iter()
                    .filter(|child| &*child.name == "filters")
                    .count()
                    != 1
                || root
                    .child("extLst")
                    .is_some_and(|ext| ext.span.start < filters.span.end)
            {
                return Err(unavailable("filters"));
            }
        }
        let by_value = report.selection.order.is_some_and(|order| order.by_value());
        let first = table.row_fields.first().map(|row| &row.field_name);
        for (name, field) in table.field_names.iter().zip(fields) {
            if field.flag("measureFilter", false)
                && (Some(name) != first || report.selection.top_n.is_none())
            {
                return Err(unavailable("measureFilter"));
            }
            if field.child("autoSortScope").is_some() && (!by_value || Some(name) != first) {
                return Err(unavailable("autoSortScope"));
            }
            if let Some(sort) = field.attr("sortType")
                && sort != "manual"
                && (!matches!(sort, "ascending" | "descending")
                    || !matches!(field.attr("axis"), Some("axisRow" | "axisCol")))
            {
                return Err(unavailable("sortType"));
            }
        }
        if !report.uniform_sort() {
            return Err(unavailable("mixed sortType settings"));
        }
        if report.settings.repeat_labels.is_none() {
            return Err(unavailable("field-specific repeated labels"));
        }
        let layout = layout_of(root, report.settings.layout);
        for (i, field) in fields.iter().enumerate() {
            if field.flag("insertBlankRow", false) && Some(&table.field_names[i]) != first {
                return Err(unavailable("inner blank rows"));
            }
            if let Some(list) = field.child("extLst") {
                let [ext] = list.children.as_slice() else {
                    return Err(unavailable("field extensions"));
                };
                if ext.attr("uri") != Some("{2946ED86-A175-432a-8AC1-64E0C546D7DE}")
                    || ext.children.len() != 1
                    || &*ext.children[0].name != "pivotField"
                    || !ext.children[0].attrs.iter().chain(&ext.attrs).any(|(name, value)| {
                        name.starts_with("xmlns:")
                            && &**value
                                == "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"
                    })
                    || ext.children[0]
                        .attrs
                        .iter()
                        .any(|(key, _)| !key.starts_with("xmlns") && &**key != "fillDownLabels")
                    || !ext.children[0].children.is_empty()
                {
                    return Err(unavailable("field extensions"));
                }
            }
        }
        let names: Vec<_> = table.field_names.iter().map(|name| key(name)).collect();
        let mut kept = HashMap::new();
        for ((element, column), name) in fields.iter().zip(columns).zip(&names) {
            kept.insert(name.clone(), field(element, &members(column)?, layout)?);
        }

        let saved = Saved {
            sheet: target,
            start: self.table.start(),
        };
        let location = before.child("location");
        let count = |name| location.and_then(|l| l.number(name)).unwrap_or(1);
        let (dy, dx) = (count("firstDataRow").max(1), count("firstDataCol"));
        let height = self.table.rows();
        let compact = layout_of(before, report.settings.layout) == Layout::Compact;
        let (rows, cols) = (
            !table.row_fields.is_empty(),
            !table.column_fields.is_empty(),
        );

        let mut measures = Vec::new();
        for (column, data) in (dx..).zip(root.list("dataFields")) {
            let name = data.number("fld").and_then(|x| names.get(x as usize));
            let subtotal = data.attr("subtotal").unwrap_or("sum");
            let display = crate::pivot::Display::parse(data.attr("showDataAs").unwrap_or("normal"));
            if display.is_none()
                || display.is_some_and(|mode| mode.relative())
                    && (data.number("baseField")
                        != root.list("rowFields").first().and_then(|f| f.number("x"))
                        || data.number("baseItem") != Some(0))
            {
                return Err(unavailable("showDataAs with another base field or item"));
            }
            let number_format = data.number("numFmtId").filter(|id| *id > 0);
            measures.push(Measure {
                field: name
                    .ok_or_else(|| unavailable("an unknown measure"))?
                    .clone(),
                subtotal: Subtotal::parse_str(subtotal)
                    .ok_or_else(|| unavailable("an unknown measure"))?,
                caption: data.text("name")?,
                number_format,
                // Later columns repeat the format, and blanks may have none.
                style: number_format.and_then(|format| {
                    (dy..height)
                        .filter_map(|row| saved.style(row, column))
                        .find(|(_, number)| *number == format)
                        .map(|(style, _)| style)
                }),
            });
        }

        // Each level of the row labels has a format, such as its indentation.
        let mut labels: Vec<Option<Label>> = Vec::new();
        labels.resize_with(table.row_fields.len(), || None);
        for (row, item) in (dy..).zip(before.list("rowItems")) {
            if item.attr("t").is_some_and(|kind| kind != "data") {
                continue;
            }
            let first = item.number("r").unwrap_or(0) as usize;
            for level in first..first + item.children.len() {
                // A compact report has all levels in one column.
                let column = (level as u32).min(dx.saturating_sub(1));
                let Some((label, (style, number))) =
                    labels.get_mut(level).zip(saved.style(row, column))
                else {
                    continue;
                };
                let plain = number == 0;
                match label {
                    None => {
                        let field = key(&table.row_fields[level].field_name);
                        *label = Some(Label {
                            style,
                            field,
                            plain,
                        });
                    },
                    Some(label) if label.style != style => {
                        // The labels differ, so that a number format is that of
                        // single ones. Later formats have higher numbers.
                        label.field = Box::default();
                        if plain && (!label.plain || style < label.style) {
                            (label.style, label.plain) = (style, plain);
                        }
                    },
                    _ => {},
                }
            }
        }
        for label in &mut labels {
            label.take_if(|label| label.style == 0);
        }

        let filters = self.pages.len() as u32;
        let page = Saved {
            sheet: target,
            start: self.start(),
        };
        let style = |saved: &Saved<'_>, row, column, shown: bool| {
            saved
                .style(row, column)
                .filter(|(style, _)| shown && *style > 0)
                .map(|(style, _)| style)
        };
        // Excel saves the captions in the language of the user.
        // Until a refresh, a report that has become compact shows field names
        // instead of the captions.
        let is_field = |text: &String| {
            kept.contains_key(&key(text))
                || (kept.values()).any(|kept| kept.field.name.as_ref() == Some(text))
        };
        let heading = |name, row, column, shown: bool| {
            let text = saved
                .text(row, column)
                .filter(|text| shown && !is_field(text));
            text.or_else(|| root.text(name).ok().flatten())
        };
        let row_caption = heading("rowHeaderCaption", dy - 1, 0, rows && compact);
        let col_caption = heading("colHeaderCaption", 0, dx, cols && compact);
        let outer = table.row_fields.first().or(table.column_fields.first());
        let mut settings = Settings {
            layout: Some(layout),
            ..report.settings.clone()
        };
        let total = || {
            // The setting can be newer than the cells.
            let last = before.list("rowItems").last();
            let shown = rows && last.is_some_and(|item| item.attr("t") == Some("grand"));
            saved.text(height - 1, 0).filter(|_| shown)
        };
        settings.grand_total_caption = settings.grand_total_caption.or_else(total);
        let keep = Keep {
            subtotal: outer
                .and_then(|outer| kept.get(&key(&outer.field_name)))
                .map(|kept| kept.field.default_subtotal),
            fields: kept,
            measures,
            row_caption,
            col_caption,
            data_caption: root.text("dataCaption")?,
            all: page.text(0, 1).filter(|_| filters > 0),
            headless,
            heads: [
                style(&saved, dy - 1, 0, rows),
                style(
                    &saved,
                    0,
                    dx,
                    cols || (table.data_fields.len() > 1 && !headless),
                ),
                style(&page, 0, 0, filters > 0),
                style(&page, 0, 1, filters > 0),
            ],
            labels,
        };
        let text = match (&table.source_name, &table.source_ref, &table.source_sheet) {
            (Some(name), _, None) => name.clone(),
            (Some(range), _, Some(sheet)) | (None, Some(range), Some(sheet)) => {
                format!("'{}'!{range}", sheet.replace('\'', "''"))
            },
            _ => return Err(unavailable("an external source")),
        };
        Ok(Stored {
            request: {
                let mut request = Create::default();
                request.source = text;
                request.settings = settings;
                request
            },
            keep,
            cache,
            refresh_on_load: source.flag("refreshOnLoad", false),
            versions: [
                "createdVersion",
                "refreshedVersion",
                "minRefreshableVersion",
            ]
            .map(|name| source.number(name).unwrap_or(0) as u8),
        })
    }

    /// The top left cell of the report with its filters.
    pub(super) fn start(&self) -> Address {
        self.pages.first().unwrap_or(&self.table).start()
    }
}
