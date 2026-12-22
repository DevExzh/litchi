//! Physical spans from the same namespace-aware walk that resolves the members.

use super::{
    Color, ColorSlot, Context, EmptyCells, MAX_SPARKLINE_GROUPS, Parser, SPARKLINE_EXT_URI,
    SparklineType, empty_cells_as_str, sparkline_type_as_str, write_color, write_item,
};
use crate::error::{invalid, malformed};
use crate::part_edit::{Staged, exclusively_owned};
use crate::sheet::settings::Commit;
use crate::workbook::settings::{qualifier, splice};
use crate::{EditOptions, Package, Result, WorksheetKind};
use litchi_core::xml::escape_xml;
use litchi_ooxml_common::xml::attributes::BytesStartExt as _;
use litchi_sheet::{Cell, Rect};
use quick_xml::events::Event;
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
}

pub(super) fn record(out: &mut Vec<Span>, kind: Context, start: Range<usize>, end: Range<usize>) {
    if kind != Context::Other {
        out.push(Span { kind, start, end });
    }
}

fn missing() -> crate::Error {
    invalid("missing worksheet sparkline markup")
}

type Edits = Vec<(Range<usize>, String)>;
type Attributes = Vec<(&'static str, Option<String>)>;
type ColorUpdate<'a> = (ColorSlot, &'static str, &'a Option<Option<Color>>);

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
    let bad = || invalid("expected a single row or column on an existing worksheet");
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

fn append_group(xml: &str, spans: &[Span], mut text: String) -> Result<(Range<usize>, String)> {
    use Context::*;
    let find = |kind| spans.iter().find(|s| s.kind == kind);
    let mut parent = find(Groups);
    if parent.is_none() {
        let list = find(ExtensionList);
        let root = find(Worksheet).ok_or_else(missing)?;
        let p = list.unwrap_or(root).prefix(xml)?;
        text = format!(
            "<{p}ext uri=\"{SPARKLINE_EXT_URI}\"><x14:sparklineGroups xmlns:x14=\"http://schemas.microsoft.com/office/spreadsheetml/2009/9/main\">{text}</x14:sparklineGroups></{p}ext>"
        );
        if list.is_none() {
            text = format!("<{p}extLst>{text}</{p}extLst>");
        }
        parent = Some(list.unwrap_or(root));
    }
    let parent = parent.ok_or_else(missing)?;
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
        let group = item.and_then(|m| {
            spans
                .iter()
                .find(|s| s.kind == Group && s.whole().contains(&m.start.start))
        });
        if group.is_none() && target != Target::Add {
            return Err(crate::Error::refused(
                litchi_core::edit::RefusalKind::NotFound,
                "edit_sparkline",
                "sparkline does not exist",
            ));
        }
        let mut edits = Vec::new();
        if let Some(change) = change {
            let location = change.location;
            if let Some(cell) = location
                && groups
                    .iter()
                    .flat_map(|g| &g.sparklines)
                    .enumerate()
                    .any(|(i, s)| i != index && Cell::from_a1(&s.location) == Ok(cell))
            {
                return Err(invalid("another sparkline occupies the destination"));
            }
            let data = change
                .data_range
                .as_deref()
                .map(|r| data_formula(self.workbook_ref(), sheet, r))
                .transpose()?;
            let attrs = change.attributes()?;
            let colors = change.edit_colors(xml, &spans, group, &mut edits)?;
            if let (Some(group), Some(item)) = (group, item) {
                group.attributes(xml, &attrs, &mut edits)?;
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
                if groups.len() >= MAX_SPARKLINE_GROUPS {
                    return Err(invalid("too many sparkline groups"));
                }
                let data = data.ok_or_else(|| invalid("a sparkline requires dataRange"))?;
                let location = location
                    .ok_or_else(|| invalid("a sparkline requires location"))?
                    .a1();
                let mut text = String::from(
                    r#"<x14:sparklineGroup xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main""#,
                );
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
                edits.push(append_group(xml, &spans, text)?);
            }
        } else {
            let group = group.ok_or_else(missing)?;
            let remove = if count == 1 {
                find(SparklineExtension).ok_or_else(missing)?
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
        let bytes = splice(xml.as_bytes(), edits)?;
        staged.replace_blob(&uri, bytes)?;
        Ok((Commit::new(staged.commit()?), index))
    }
}

impl Change {
    fn edit_colors(
        &self,
        xml: &str,
        spans: &[Span],
        group: Option<&Span>,
        edits: &mut Edits,
    ) -> Result<String> {
        use Context::*;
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
                    edits.push((at..at, text));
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

    fn attributes(&self) -> Result<Attributes> {
        let mut attrs = Vec::new();
        if let Some(kind) = self.kind {
            attrs.push(("type", kind.map(|v| sparkline_type_as_str(v).to_owned())));
        }
        if let Some(mode) = self.empty_cells {
            attrs.push((
                "displayEmptyCellsAs",
                mode.map(|v| empty_cells_as_str(v).to_owned()),
            ));
        }
        if let Some(weight) = self.line_weight {
            if weight.is_some_and(|w| !(0.0..=1584.0).contains(&w)) {
                return Err(invalid(
                    "sparkline line weight must be between 0 and 1584 points",
                ));
            }
            attrs.push(("lineWeight", weight.map(|v| v.to_string())));
        }
        for (name, flag) in [
            ("markers", self.markers),
            ("high", self.high),
            ("low", self.low),
            ("first", self.first),
            ("last", self.last),
            ("negative", self.negative),
            ("displayXAxis", self.display_x_axis),
            ("rightToLeft", self.right_to_left),
            ("dateAxis", self.date_axis),
        ] {
            if let Some(flag) = flag {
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
