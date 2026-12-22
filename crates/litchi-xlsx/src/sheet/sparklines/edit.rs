//! Physical spans from the same namespace-aware walk that resolves the members.

use super::{
    Color, ColorSlot, Context, EXCEL_MAIN_NAMESPACE, EmptyCells, Parser, SPARKLINE_EXT_URI,
    SPARKLINE_NAMESPACE, SparklineType, check_group_count, empty_cells_as_str,
    sparkline_type_as_str, write_color, write_item,
};
use crate::error::{invalid, malformed};
use crate::part_edit::{Staged, exclusively_owned};
use crate::sheet::settings::Commit;
use crate::workbook::settings::{qualifier, splice};
use crate::{EditOptions, Package, Result, WorksheetKind};
use litchi_core::edit::RefusalKind;
use litchi_core::xml::escape_xml;
use litchi_ooxml_common::xml::attributes::BytesStartExt as _;
use litchi_sheet::{Cell, Rect};
use quick_xml::events::Event;
use quick_xml::name::{Namespace, NamespaceResolver, QName, ResolveResult};
use std::ops::Range;

/// A member in document order across all the worksheet's groups.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum Target {
    /// Append a new group with one member.
    Add,
    /// Select a zero-based member.
    At(usize),
    /// Select the final member.
    Last,
}

/// Assignments to one member and its shared group. An outer `None` preserves
/// the property. An inner `None` removes its explicit setting.
#[derive(Debug, Default)]
pub struct Change {
    pub location: Option<Cell>,
    pub data_range: Option<String>,
    pub kind: Option<Option<SparklineType>>,
    pub line_weight: Option<Option<f64>>,
    pub empty_cells: Option<Option<EmptyCells>>,
    pub markers: Option<Option<bool>>,
    pub high: Option<Option<bool>>,
    pub low: Option<Option<bool>>,
    pub first: Option<Option<bool>>,
    pub last: Option<Option<bool>>,
    pub negative: Option<Option<bool>>,
    pub display_x_axis: Option<Option<bool>>,
    pub right_to_left: Option<Option<bool>>,
    pub date_axis: Option<Option<bool>>,
    pub series_color: Option<Option<Color>>,
    pub negative_color: Option<Option<Color>>,
    pub markers_color: Option<Option<Color>>,
    pub first_color: Option<Option<Color>>,
    pub last_color: Option<Option<Color>>,
    pub high_color: Option<Option<Color>>,
    pub low_color: Option<Option<Color>>,
}

pub(super) struct Span {
    kind: Context,
    start: Range<usize>,
    end: Range<usize>,
    bound: [bool; 3],
}

pub(super) fn record(
    out: &mut Vec<Span>,
    kind: Context,
    start: Range<usize>,
    end: Range<usize>,
    resolver: &NamespaceResolver,
) {
    if kind == Context::Other {
        return;
    }
    let mut bound = [false; 3];
    if matches!(
        kind,
        Context::Worksheet | Context::ExtensionList | Context::Groups
    ) {
        let has = |name: &[u8], uri: &[u8]| matches!(resolver.resolve_element(QName(name)).0, ResolveResult::Bound(Namespace(ns)) if ns == uri);
        bound = [
            has(b"x14:sparklineGroup", SPARKLINE_NAMESPACE),
            has(b"xm:f", EXCEL_MAIN_NAMESPACE),
            has(b"xr2:uid", super::REVISION_NAMESPACE),
        ];
    }
    out.push(Span {
        kind,
        start,
        end,
        bound,
    });
}

// The reader can project a wrapped child into a different parent. An edit
// must know its physical position before deciding a property is absent.
pub(super) fn indirect_markup(
    stack: &[Context],
    namespace: ResolveResult<'_>,
    tag: QName<'_>,
) -> bool {
    // Ranges hold only text, so a child element hides part of the value.
    if matches!(stack.last(), Some(Context::Formula | Context::Location)) {
        return true;
    }
    let ResolveResult::Bound(Namespace(uri)) = namespace else {
        return false;
    };
    let inside = stack.starts_with(&[
        Context::Worksheet,
        Context::ExtensionList,
        Context::SparklineExtension,
    ]);
    match uri {
        SPARKLINE_NAMESPACE | EXCEL_MAIN_NAMESPACE if inside => true,
        // A wrapper around the extension itself can also hide whole groups.
        SPARKLINE_NAMESPACE => matches!(
            tag.local_name().as_ref(),
            b"sparklineGroups" | b"sparklineGroup" | b"sparkline"
        ),
        b"http://schemas.openxmlformats.org/markup-compatibility/2006" => {
            inside && tag.local_name().as_ref() == b"AlternateContent"
        },
        _ => false,
    }
}

pub(super) fn conditional_markup() -> crate::Error {
    crate::Error::refused(
        RefusalKind::UnsupportedContent,
        "edit_sparkline",
        "cannot edit conditional sparkline markup",
    )
}

fn missing() -> crate::Error {
    invalid("missing worksheet sparkline markup")
}

type Edits = Vec<(Range<usize>, String)>;
type Attributes = Vec<(&'static str, Option<String>)>;
type ColorUpdate<'a> = (ColorSlot, &'static str, &'a Option<Option<Color>>);

fn invalid_value(property: &'static str, reason: &'static str) -> crate::Error {
    crate::Error::InvalidSparklineProperty { property, reason }
}

// Excel colours are reported with a signed percentage rounded to two
// decimal places. Reapplying that spelling must keep the original tint.
fn same_color(original: &Color, update: &Color) -> bool {
    fn tint(value: &Color) -> f64 {
        let t = (value.tint.unwrap_or_default() * 1e9).round() / 1e9;
        if t.abs() < 0.005 {
            0.0
        } else {
            (t * 100.0 * 100.0).round_ties_even()
        }
    }
    original.theme == update.theme
        && (original.theme.is_some() || original.rgb.eq_ignore_ascii_case(&update.rgb))
        && tint(original) == tint(update)
}

impl Span {
    fn whole(&self) -> Range<usize> {
        self.start.start..self.end.end
    }

    fn name<'a>(&self, xml: &'a str) -> Result<&'a str> {
        xml[self.start.clone()]
            .trim_start_matches('<')
            .split([' ', '\t', '\r', '\n', '/', '>'])
            .next()
            .ok_or_else(missing)
    }

    fn prefix<'a>(&self, xml: &'a str) -> Result<&'a str> {
        let name = self.name(xml)?;
        Ok(name.rfind(':').map_or("", |i| &name[..=i]))
    }

    // Offsets of the borrowed key and value preserve whitespace, quotes and
    // namespace declarations on the same tag.
    fn attributes(
        &self,
        xml: &str,
        attrs: &[(&str, Option<String>)],
        edits: &mut Edits,
    ) -> Result<()> {
        let mut reader = quick_xml::Reader::from_str(&xml[self.start.clone()]);
        let (Event::Start(tag) | Event::Empty(tag)) = reader.read_event().map_err(malformed)?
        else {
            return Err(missing());
        };
        for (key, value) in attrs {
            let mut found = false;
            for attr in tag.checked_attributes() {
                let attr = attr.map_err(malformed)?;
                if attr.key.as_ref() != key.as_bytes() {
                    continue;
                }
                let offset = |p: &[u8]| {
                    (p.as_ptr() as usize)
                        .checked_sub(xml.as_ptr() as usize)
                        .ok_or_else(missing)
                };
                let at = offset(&attr.value)?;
                let end = at + attr.value.len();
                if let Some(v) = value {
                    edits.push((at..end, v.clone()));
                } else {
                    edits.push((offset(attr.key.as_ref())?..end + 1, String::new()));
                }
                found = true;
            }
            if !found && let Some(v) = value {
                let at = self.start.start + 1 + tag.name().as_ref().len();
                edits.push((at..at, format!(" {key}=\"{v}\"")));
            }
        }
        Ok(())
    }
}

fn data_formula(book: &crate::Workbook, sheet: usize, raw: &str) -> Result<String> {
    let bad = || {
        invalid_value(
            "dataRange",
            "expected a single row or column on an existing worksheet",
        )
    };
    let (source, reference) = if raw.contains('!') {
        let (name, range) = qualifier(raw).map_err(|_| bad())?;
        (book.sheet(name.as_str())?, range)
    } else {
        (book.sheet(sheet)?, raw)
    };
    let source = source
        .filter(|s| s.kind() == WorksheetKind::Worksheet)
        .ok_or_else(bad)?;
    let range = Rect::from_a1(reference).map_err(|_| bad())?;
    if range.rows() > 1 && range.columns() > 1 {
        return Err(bad());
    }
    if raw.contains('!') {
        return Ok(raw.to_owned());
    }
    let name = source.name();
    Ok(if litchi_sheet::formula::text::needs_quotes(name) {
        format!("'{}'!{reference}", name.replace('\'', "''"))
    } else {
        format!("{name}!{reference}")
    })
}

fn append_group(
    xml: &str,
    spans: &[Span],
    contents: String,
    revision: bool,
) -> Result<(Range<usize>, String)> {
    use Context::*;
    // Recognized elements are recorded at close, so the innermost parent
    // comes first. Declare missing prefixes once for the new subtree.
    let parent = spans
        .iter()
        .find(|s| matches!(s.kind, Groups | ExtensionList | Worksheet))
        .ok_or_else(missing)?;
    let [x14, xm, xr2] = parent.bound;
    let mut declarations = String::new();
    if !x14 {
        declarations.push_str(
            r#" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main""#,
        );
    }
    if !xm {
        declarations.push_str(r#" xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main""#);
    }
    if revision && !xr2 {
        declarations.push_str(
            r#" xmlns:xr2="http://schemas.microsoft.com/office/spreadsheetml/2015/revision2""#,
        );
    }
    let mut text = String::new();
    let p = parent.prefix(xml)?;
    if parent.kind == Worksheet {
        text.push_str(&format!("<{p}extLst>"));
    }
    if parent.kind != Groups {
        text.push_str(&format!(
            r#"<{p}ext uri="{SPARKLINE_EXT_URI}"><x14:sparklineGroups{declarations}>"#
        ));
        declarations.clear();
    }
    text.push_str("<x14:sparklineGroup");
    text.push_str(&declarations);
    if revision {
        text.push_str(&format!(r#" xr2:uid="{}""#, super::generate_guid_braced()));
    }
    text.push_str(&contents);
    if parent.kind != Groups {
        text.push_str(&format!("</x14:sparklineGroups></{p}ext>"));
    }
    if parent.kind == Worksheet {
        text.push_str(&format!("</{p}extLst>"));
    }
    let at = parent.end.start;
    if parent.end.is_empty() {
        Ok((at - 2..at, format!(">{text}</{}>", parent.name(xml)?)))
    } else {
        Ok((at..at, text))
    }
}

impl Package {
    /// Edit one sparkline and its group's shared presentation, or remove
    /// the member when `change` is absent. Returns its zero-based position.
    ///
    /// # Errors
    /// Rejects missing targets, invalid ranges, duplicate destinations and
    /// ambiguous worksheet ownership.
    pub fn edit_sparkline(
        &self,
        sheet: usize,
        target: Target,
        change: Option<&Change>,
        options: EditOptions,
    ) -> Result<(Commit, usize)> {
        use Context::*;
        let mut staged = Staged::new_with_options(self, "edit_sparkline", options)?;
        let uri = staged.worksheet(sheet)?;
        if !exclusively_owned(staged.opc(), [&uri])? {
            return Err(invalid("shared worksheet cannot be edited"));
        }
        let xml = std::str::from_utf8(staged.blob(&uri)?).map_err(malformed)?;
        let mut spans = Vec::new();
        let groups = Parser::parse(xml, Some(&mut spans))?;
        let count: usize = groups.iter().map(|g| g.sparklines.len()).sum();
        let index = match target {
            Target::Add => count,
            Target::Last => count.saturating_sub(1),
            Target::At(i) => i,
        };
        let find = |kind| spans.iter().find(|s| s.kind == kind);
        let item = spans.iter().filter(|s| s.kind == Item).nth(index);
        let selected = item.and_then(|m| {
            spans
                .iter()
                .filter(|s| s.kind == Group)
                .zip(&groups)
                .find(|(s, _)| s.whole().contains(&m.start.start))
        });
        let (group, current) = selected.unzip();
        if group.is_none() && target != Target::Add {
            return Err(crate::Error::refused(
                RefusalKind::NotFound,
                "edit_sparkline",
                "sparkline does not exist",
            ));
        }
        let mut edits = Vec::new();
        if let Some(change) = change {
            let member = groups.iter().flat_map(|g| &g.sparklines).nth(index);
            let location = change
                .location
                .filter(|cell| member.is_none_or(|m| Cell::from_a1(&m.location) != Ok(*cell)));
            if let Some(cell) = location
                && groups
                    .iter()
                    .flat_map(|g| &g.sparklines)
                    .enumerate()
                    .any(|(i, s)| i != index && Cell::from_a1(&s.location) == Ok(cell))
            {
                return Err(invalid_value(
                    "location",
                    "another sparkline occupies the destination",
                ));
            }
            let data = change
                .data_range
                .as_deref()
                .filter(|raw| member.is_none_or(|m| m.data_range != *raw))
                .map(|r| data_formula(self.workbook_ref(), sheet, r))
                .transpose()?
                .filter(|data| member.is_none_or(|m| m.data_range != *data));
            let attrs = change.attributes(current)?;
            let colors = change.edit_colors(xml, &spans, selected, &mut edits)?;
            if let (Some(group), Some(item)) = (group, item) {
                if !attrs.is_empty() {
                    group.attributes(xml, &attrs, &mut edits)?;
                }
                for (kind, value) in [(Formula, data), (Location, location.map(Cell::a1))] {
                    if let Some(value) = value {
                        let node = spans
                            .iter()
                            .find(|s| s.kind == kind && item.whole().contains(&s.start.start))
                            .ok_or_else(missing)?;
                        edits.push((node.start.end..node.end.start, escape_xml(&value)));
                    }
                }
            } else {
                check_group_count(groups.len() + 1)?;
                let data = data
                    .ok_or_else(|| invalid_value("dataRange", "a sparkline requires dataRange"))?;
                let location = location
                    .ok_or_else(|| invalid_value("location", "a sparkline requires location"))?
                    .a1();
                let revision = groups
                    .iter()
                    .any(|g| g.extra_attributes.iter().any(|(k, _)| k == "xr2:uid"));
                let mut text = String::new();
                for (key, value) in attrs {
                    if let Some(v) = value {
                        text.push_str(&format!(" {key}=\"{v}\""));
                    }
                }
                text.push('>');
                text.push_str(&colors);
                text.push_str("<x14:sparklines>");
                write_item(&mut text, &data, &location);
                text.push_str("</x14:sparklines></x14:sparklineGroup>");
                edits.push(append_group(xml, &spans, text, revision)?);
            }
        } else {
            let group = group.ok_or_else(missing)?;
            let remove = if count == 1 {
                let ext = find(SparklineExtension).ok_or_else(missing)?;
                spans
                    .iter()
                    .find(|s| {
                        s.kind == ExtensionList
                            && s.whole().contains(&ext.start.start)
                            && xml[s.start.end..ext.start.start].trim().is_empty()
                            && xml[ext.end.end..s.end.start].trim().is_empty()
                    })
                    .unwrap_or(ext)
            } else if spans
                .iter()
                .filter(|s| s.kind == Item && group.whole().contains(&s.start.start))
                .count()
                == 1
            {
                group
            } else {
                item.ok_or_else(missing)?
            };
            edits.push((remove.whole(), String::new()));
        }
        if !edits.is_empty() {
            let bytes = splice(xml.as_bytes(), edits)?;
            staged.replace_blob(&uri, bytes)?;
        }
        Ok((Commit::new(staged.commit()?), index))
    }
}

impl Change {
    fn edit_colors(
        &self,
        xml: &str,
        spans: &[Span],
        selected: Option<(&Span, &super::Group)>,
        edits: &mut Edits,
    ) -> Result<String> {
        use Context::*;
        let (group, current) = selected.unzip();
        let mut colors = String::new();
        // Insert before the next color in schema order, including the
        // untouched axis color, or before the date formula / member list.
        for (slot, name, update) in self.colors() {
            let Some(color) = update else { continue };
            let mut text = String::new();
            if let Some(color) = color {
                if color.automatic.is_some()
                    || color.indexed.is_some()
                    || color.theme.is_some_and(|t| t > 11)
                    || color.rgb.is_empty() != color.theme.is_some()
                {
                    return Err(invalid("expected an RGB or theme sparkline color"));
                }
                if let Some(old) = current {
                    let c = &old.colors;
                    let before = match slot {
                        ColorSlot::Series => &c.series,
                        ColorSlot::Negative => &c.negative,
                        ColorSlot::Axis => &c.axis,
                        ColorSlot::Markers => &c.markers,
                        ColorSlot::First => &c.first,
                        ColorSlot::Last => &c.last,
                        ColorSlot::High => &c.high,
                        ColorSlot::Low => &c.low,
                    };
                    if before.as_ref().is_some_and(|v| same_color(v, color)) {
                        continue;
                    }
                }
                let prefix = group.map(|g| g.prefix(xml)).transpose()?.unwrap_or("x14:");
                write_color(&mut text, prefix, name, color)?;
            }
            if let Some(group) = group {
                let next = spans
                    .iter()
                    .find(|s| {
                        group.whole().contains(&s.start.start)
                            && match s.kind {
                                Color(c) => c as u8 >= slot as u8,
                                Dates | Sparklines => true,
                                _ => false,
                            }
                    })
                    .ok_or_else(missing)?;
                let at = next.start.start;
                if next.kind != Color(slot) {
                    if color.is_some() {
                        edits.push((at..at, text));
                    }
                } else if let Some(color) = color {
                    let attrs = [
                        ("rgb", (!color.rgb.is_empty()).then(|| color.rgb.clone())),
                        ("theme", color.theme.map(|t| t.to_string())),
                        ("tint", color.tint.map(|t| t.to_string())),
                        ("auto", None),
                        ("indexed", None),
                    ];
                    next.attributes(xml, &attrs, edits)?;
                } else {
                    edits.push((next.whole(), String::new()));
                }
            } else {
                colors.push_str(&text);
            }
        }

        Ok(colors)
    }

    fn attributes(&self, current: Option<&super::Group>) -> Result<Attributes> {
        let mut attrs = Vec::new();
        let options = current.map(|g| &g.options);
        if let Some(kind) = self.kind
            && current.is_none_or(|g| Some(g.sparkline_type) != kind)
        {
            attrs.push(("type", kind.map(|v| sparkline_type_as_str(v).to_owned())));
        }
        if let Some(mode) = self.empty_cells
            && options.is_none_or(|o| Some(o.display_empty_cells_as) != mode)
        {
            attrs.push((
                "displayEmptyCellsAs",
                mode.map(|v| empty_cells_as_str(v).to_owned()),
            ));
        }
        if let Some(weight) = self.line_weight
            && options.is_none_or(|o| Some(o.line_weight.unwrap_or(0.75)) != weight)
        {
            if weight.is_some_and(|w| !(0.0..=1584.0).contains(&w)) {
                return Err(invalid_value(
                    "lineWeight",
                    "sparkline line weight must be between 0 and 1584 points",
                ));
            }
            attrs.push(("lineWeight", weight.map(|v| v.to_string())));
        }
        for (name, flag, previous) in [
            ("markers", self.markers, options.map(|o| o.markers)),
            ("high", self.high, options.map(|o| o.high)),
            ("low", self.low, options.map(|o| o.low)),
            ("first", self.first, options.map(|o| o.first)),
            ("last", self.last, options.map(|o| o.last)),
            ("negative", self.negative, options.map(|o| o.negative)),
            (
                "displayXAxis",
                self.display_x_axis,
                options.map(|o| o.display_x_axis),
            ),
            (
                "rightToLeft",
                self.right_to_left,
                options.map(|o| o.right_to_left),
            ),
            ("dateAxis", self.date_axis, options.map(|o| o.date_axis)),
        ] {
            if let Some(flag) = flag
                && (flag.is_none() || flag != previous)
            {
                attrs.push((name, flag.map(|b| u8::from(b).to_string())));
            }
        }
        Ok(attrs)
    }

    fn colors(&self) -> [ColorUpdate<'_>; 7] {
        use ColorSlot::*;
        [
            (Series, "colorSeries", &self.series_color),
            (Negative, "colorNegative", &self.negative_color),
            (Markers, "colorMarkers", &self.markers_color),
            (First, "colorFirst", &self.first_color),
            (Last, "colorLast", &self.last_color),
            (High, "colorHigh", &self.high_color),
            (Low, "colorLow", &self.low_color),
        ]
    }
}
