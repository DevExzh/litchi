//! Reading worksheet features from one substream.

use super::drawing::{self, Block, Object};
use super::stream::{
    self, AUTO_FILTER_INFO, COND_FMT, COND_FMT12, DV, DVAL, Globals, HORIZONTAL_PAGE_BREAKS, LBL,
    Sheet, VERTICAL_PAGE_BREAKS, u16_at, u32_at,
};
use super::{Area, FeatureSet, PageBreak};
use crate::formula::FormulaContext;
use crate::{Result, SourceLimits};

/// The features of one worksheet a [`FeatureSet`] selected.
#[derive(Debug, Clone, Default)]
pub struct Features {
    /// Legacy notes, in record order.
    pub notes: Vec<Note>,
    /// Hyperlinks, in record order.
    pub hyperlinks: Vec<crate::hyperlinks::Hyperlink>,
    /// Pictures and shapes, in drawing order.
    pub drawings: Vec<Drawing>,
    /// Conditional formats (`CondFmt` and `CondFmt12`), in record order.
    pub formats: Vec<ConditionalFormat>,
    /// Data validations (`Dv`), in record order.
    pub validations: Vec<Validation>,
    /// The auto-filter.
    pub auto_filter: Option<AutoFilter>,
    /// Manual row breaks (`HorizontalPageBreaks`).
    pub row_breaks: Vec<PageBreak>,
    /// Manual column breaks (`VerticalPageBreaks`).
    pub column_breaks: Vec<PageBreak>,
}

/// A drawing object and the additional information needed to publish it.
#[derive(Debug, Clone)]
#[non_exhaustive]
pub struct DrawingObject {
    /// Ordered source markers, including zero-width or zero-height drawings.
    pub markers: Option<(
        crate::AnchorPoint,
        crate::AnchorPoint,
        crate::AnchorBehavior,
    )>,
    /// A visible fill or stroke has paint or dashing beyond the solid-color projection.
    pub approximated_paint: bool,
    /// Shape metadata, text and appearance.
    pub drawing: Drawing,
    /// Index in the source drawing.
    pub order: usize,
    /// One-based reference into the workbook picture store.
    pub picture_id: Option<u32>,
    /// OfficeArt identifies the picture as the preview of an OLE object.
    pub ole_preview: bool,
    /// Freeform geometry, if present.
    pub geometry: Option<CustomGeometry>,
}

/// Positioned chart frames and OfficeArt objects in one worksheet.
#[derive(Debug, Clone, Default)]
#[non_exhaustive]
pub struct DrawingContent {
    /// Shapes and pictures in stacking order.
    pub drawings: Vec<DrawingObject>,
    /// Chart frame anchors and object identifiers.
    pub chart_anchors: Vec<ChartAnchor>,
    /// A drawing was present but unreadable.
    pub drawing_unreadable: bool,
    /// Groups without a top-level shape projection.
    pub drawing_groups: usize,
}

/// Host object and placement of an embedded chart in OfficeArt stacking order.
#[derive(Debug, Clone)]
#[non_exhaustive]
pub struct ChartAnchor {
    /// BIFF chart object identifier.
    pub object_id: u16,
    /// Index in the worksheet drawing.
    pub order: usize,
    /// The shape's name, if present.
    pub name: Option<String>,
    /// Source cell markers and movement behavior.
    pub anchor: Option<crate::SheetAnchor>,
}

/// One legacy note (`Note` with its comment shape and `TXO`).
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct Note {
    /// The note's row.
    pub row: u16,
    /// The note's column.
    pub column: u16,
    /// `NoteSh.stAuthor`; `None` for a note of an Excel 4.0 worksheet or an
    /// Excel 5.0/95 workbook, whose `NOTE` records have no author.
    pub author: Option<String>,
    /// The note text.
    pub text: String,
    /// Whether the note is shown.
    pub visible: bool,
    /// The comment shape's `Obj` identifier; zero for a note of an Excel 4.0
    /// worksheet or an Excel 5.0/95 workbook, which has no comment shape.
    pub object_id: u16,
}

/// Whether a drawing is a picture or another shape.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum DrawingKind {
    /// A picture (`ot` 8).
    Picture,
    /// A line, rectangle, oval, arc, polygon, text box or OfficeArt shape.
    Shape,
}

/// A shape's fill.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum Fill {
    /// No fill.
    None,
    /// A solid RGB fill (`0xRRGGBB`).
    Solid(u32),
}

/// A shape's outline.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum Line {
    /// No outline.
    None,
    /// A solid RGB outline and its width in EMU.
    Solid {
        /// `0xRRGGBB`.
        color: u32,
        /// The width in EMU.
        width: u32,
    },
}

/// The path coordinate system, vertices and MSOPATHINFO instructions of a freeform.
#[derive(Debug, Clone, PartialEq)]
#[non_exhaustive]
pub struct CustomGeometry {
    /// Left, top, right and bottom of the coordinate system.
    pub bounds: [i32; 4],
    /// MSOSHAPEPATH value.
    pub kind: u32,
    /// Vertices in path coordinates.
    pub vertices: Vec<(i32, i32)>,
    /// Encoded path instructions in source order.
    pub segments: Vec<u16>,
}

fn custom_geometry(object: &Object) -> Option<CustomGeometry> {
    use litchi_odraw::prop::Array;
    let array = |id| Array::new(object.prop(id)?.complex.as_deref()?).ok();
    let coords = array(0x145)?;
    let vertices = coords
        .elements()
        .map(|data| match data {
            [a, b, c, d] => Some((
                i32::from(i16::from_le_bytes([*a, *b])),
                i32::from(i16::from_le_bytes([*c, *d])),
            )),
            [a, b, c, d, e, f, g, h] => Some((
                i32::from_le_bytes([*a, *b, *c, *d]),
                i32::from_le_bytes([*e, *f, *g, *h]),
            )),
            _ => None,
        })
        .collect::<Option<Vec<_>>>()?;
    let segments = if let Some(array) = array(0x146) {
        array
            .elements()
            .map(|v| Some(u16::from_le_bytes(v.try_into().ok()?)))
            .collect::<Option<Vec<_>>>()?
    } else {
        Vec::new()
    };
    let coord = |id, fallback| object.prop(id).map_or(fallback, |p| p.value.cast_signed());
    let mut bounds = [
        coord(0x140, 0),
        coord(0x141, 0),
        coord(0x142, 21600),
        coord(0x143, 21600),
    ];
    // A zero-width or zero-height coordinate space uses the vertices' extent.
    if bounds[0] == bounds[2] {
        bounds[2] = vertices.iter().map(|p| p.0).max()?;
    }
    if bounds[1] == bounds[3] {
        bounds[3] = vertices.iter().map(|p| p.1).max()?;
    }
    Some(CustomGeometry {
        bounds,
        kind: object.prop(0x144).map_or(1, |p| p.value),
        vertices,
        segments,
    })
}

/// A picture or shape of a worksheet drawing.
#[derive(Debug, Clone, PartialEq)]
pub struct Drawing {
    /// Picture or shape.
    pub kind: DrawingKind,
    /// The `Obj` identifier.
    pub object_id: u16,
    /// The OfficeArt shape identifier.
    pub shape_id: u32,
    /// The OfficeArt shape type (`MSOSPT`).
    pub shape_type: u16,
    /// `wzName`.
    pub name: Option<String>,
    /// `wzDescription` (alternative text).
    pub description: Option<String>,
    /// The `TXO` text.
    pub text: Option<String>,
    /// The cell anchor.
    pub anchor: Option<crate::SheetAnchor>,
    /// The rotation in degrees.
    pub rotation: f64,
    /// Horizontal flip.
    pub flip_h: bool,
    /// Vertical flip.
    pub flip_v: bool,
    /// The fill of a shape.
    pub fill: Option<Fill>,
    /// The outline of a shape.
    pub line: Option<Line>,
    /// A picture's MIME type and size from its blip store entry.
    pub image: Option<(&'static str, u32)>,
}

/// A conditional-format value object (`CFVO`).
#[derive(Debug, Clone, PartialEq)]
pub struct Threshold {
    /// `cfvoType`: 1 number, 2 min, 3 max, 4 percent, 5 percentile, 7
    /// formula.
    pub kind: u8,
    /// The number or the rendered formula.
    pub value: Option<String>,
}

/// A CFColor retaining the original palette index or theme and tint.
#[derive(Debug, Clone, Copy, PartialEq)]
#[non_exhaustive]
pub struct FormatColor {
    /// XColorType (indexed, RGB, or theme).
    pub kind: u32,
    /// IcvXF, LongRGBA, or ColorTheme according to the type.
    pub value: u32,
    /// Tint or shade in the interval from minus one through one.
    pub tint: f64,
}
/// A color scale.
#[derive(Debug, Clone, PartialEq)]
pub struct ColorScale {
    /// Each control point and its color (`0xRRGGBB`).
    pub points: Vec<(Threshold, Option<u32>)>,
}

/// A data bar.
#[derive(Debug, Clone, PartialEq)]
pub struct DataBar {
    /// The bar color (`0xRRGGBB`).
    pub color: Option<u32>,
    /// The minimum.
    pub min: Threshold,
    /// The maximum.
    pub max: Threshold,
    /// `iPercentMin`.
    pub min_length: u8,
    /// `iPercentMax`.
    pub max_length: u8,
    /// `fShowValue`.
    pub show_value: bool,
}

/// An icon set.
#[derive(Debug, Clone, PartialEq)]
pub struct IconSet {
    /// `iIconSet`.
    pub icon_set: u8,
    /// `fReverse`.
    pub reverse: bool,
    /// Whether the value is shown (`!fIconOnly`).
    pub show_value: bool,
    /// The thresholds.
    pub thresholds: Vec<Threshold>,
}

/// The type of a conditional-format rule.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum RuleType {
    /// A cell-value comparison.
    CellIs,
    /// A formula (and the formula templates).
    Expression,
    /// A color scale.
    ColorScale,
    /// A data bar.
    DataBar,
    /// An icon set.
    IconSet,
    /// A top/bottom N filter.
    TopN,
}

/// The formatting a rule applies.
#[derive(Debug, Clone, Default, PartialEq, Eq)]
pub struct Style {
    /// The solid fill (`0xRRGGBB`).
    pub fill: Option<u32>,
    /// The font color.
    pub font_color: Option<u32>,
    /// Bold.
    pub bold: Option<bool>,
    /// Italic.
    pub italic: Option<bool>,
    /// Strikethrough.
    pub strike: Option<bool>,
    /// `uls`: 1 single, 2 double, 0x21/0x22 accounting.
    pub underline: Option<u8>,
    /// The font height in twips.
    pub size_twips: Option<u32>,
    /// The font name.
    pub font_name: Option<String>,
}

/// The first rule of a conditional format.
#[derive(Debug, Clone, PartialEq)]
pub struct Rule {
    /// The rule type.
    pub rule_type: RuleType,
    /// `cp` for a cell-value rule (1–8).
    pub operator: Option<u8>,
    /// The rendered formulas.
    pub formulas: Vec<String>,
    /// The priority (a classic rule's position when no `CFEx` gives one).
    pub priority: u16,
    /// `fStopIfTrue`.
    pub stop_if_true: bool,
    /// `icfTemplate` (1 for a classic formula rule, 0 for a classic cell
    /// rule).
    pub template: u16,
    /// The text of a text rule (from its formula).
    pub text: Option<String>,
    /// The text operator (`ctp`).
    pub text_operator: u16,
    /// The rank of a top/bottom rule, or the standard deviations of an
    /// average rule.
    pub parameter: u16,
    /// A percent top/bottom rule.
    pub percent: bool,
    /// A bottom rule.
    pub bottom: bool,
    /// The color scale.
    pub color_scale: Option<ColorScale>,
    /// The data bar.
    pub data_bar: Option<DataBar>,
    /// The icon set.
    pub icon_set: Option<IconSet>,
    /// The formatting.
    pub style: Style,
}

/// One conditional format: its ranges and its first rule.
#[derive(Debug, Clone, PartialEq)]
pub struct ConditionalFormat {
    /// The ranges it applies to.
    pub ranges: Vec<Area>,
    /// A `CondFmt12` (Office 2007) format.
    pub future: bool,
    /// The number of rules.
    pub rule_count: usize,
    /// The first rule.
    pub rule: Option<Rule>,
}

/// One data validation (`Dv`).
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct Validation {
    /// The ranges it applies to.
    pub ranges: Vec<Area>,
    /// `valType`: 0 any, 1 whole, 2 decimal, 3 list, 4 date, 5 time, 6 text
    /// length, 7 custom.
    pub kind: u8,
    /// `typOperator`: 0 between … 7 less than or equal.
    pub operator: u8,
    /// `errStyle`: 0 stop, 1 warning, 2 information.
    pub error_style: u8,
    /// The first formula, rendered; an explicit list as `"a,b"`.
    pub formula1: Option<String>,
    /// The second formula, rendered.
    pub formula2: Option<String>,
    /// `fAllowBlank`.
    pub allow_blank: bool,
    /// `fSuppressCombo`.
    pub suppress_dropdown: bool,
    /// `fShowInputMsg`.
    pub show_input: bool,
    /// `fShowErrorMsg`.
    pub show_error: bool,
    /// The input title.
    pub prompt_title: Option<String>,
    /// The input message.
    pub prompt: Option<String>,
    /// The error title.
    pub error_title: Option<String>,
    /// The error message.
    pub error: Option<String>,
}

/// The auto-filter of a worksheet.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct AutoFilter {
    /// The filter range (from the sheet's `_FilterDatabase` name).
    pub area: Option<Area>,
    /// `AutoFilterInfo.cEntries`.
    pub columns: u16,
}

/// A formula context for rendering CF and DV formulas: the tab names and the
/// globals' supporting books and `ExternSheet`.
pub(super) fn formula_context(stream_bytes: &[u8], globals: &Globals) -> FormulaContext {
    let mut context = FormulaContext::default();
    let mut names = Vec::with_capacity(globals.bounds.len());
    for bound in &globals.bounds {
        names.push(sheet_name(bound.record.payload(stream_bytes)).unwrap_or_default());
    }
    for record in &globals.records {
        match record.kind {
            stream::SUP_BOOK => context.add_sup_book(record.payload(stream_bytes)),
            stream::EXTERN_SHEET => {
                let _ = context.add_extern_sheet(record.payload(stream_bytes));
            },
            _ => {},
        }
    }
    context.set_sheet_names(names);
    context
}

/// The name of a `BoundSheet8` payload.
pub(super) fn sheet_name(payload: &[u8]) -> Option<String> {
    let count = usize::from(*payload.get(6)?);
    let wide = payload.get(7)? & 1 == 1;
    let chars = payload.get(8..)?;
    Some(if wide {
        let units: Vec<u16> = chars
            .chunks_exact(2)
            .take(count)
            .map(|pair| u16::from_le_bytes([pair[0], pair[1]]))
            .collect();
        String::from_utf16_lossy(&units)
    } else {
        chars
            .iter()
            .take(count)
            .map(|byte| char::from(*byte))
            .collect()
    })
}

pub(super) fn palette(stream_bytes: &[u8], globals: &Globals) -> crate::Palette {
    globals
        .first(stream::PALETTE)
        .and_then(|index| {
            let mut report = crate::ToleranceReport::default();
            crate::Palette::parse_tolerant(
                globals.records[index].payload(stream_bytes),
                0,
                &mut report,
            )
            .ok()
        })
        .unwrap_or_default()
}

fn rgb_of(palette: &crate::Palette, icv: u32) -> Option<u32> {
    let color = palette.color(u16::try_from(icv).ok()?)?;
    Some((u32::from(color.red()) << 16) | (u32::from(color.green()) << 8) | u32::from(color.blue()))
}

/// The first worksheet window's display settings and grid protection.
#[derive(Clone, Copy, Debug, Default, PartialEq, Eq)]
#[non_exhaustive]
pub struct SheetSettings {
    /// Worksheet filter area, excluding custom views.
    pub auto_filter: Option<Area>,
    /// Frozen columns and rows, in that order.
    pub frozen_panes: Option<(u16, u16)>,
    /// Whether the worksheet contents are protected.
    pub protected: bool,
    /// Current scale rounded to a whole percent, when stored.
    pub zoom: Option<u16>,
    /// Whether columns run from right to left.
    pub right_to_left: bool,
    /// Whether gridlines are hidden.
    pub gridlines_hidden: bool,
    /// Whether row and column headings are hidden.
    pub headings_hidden: bool,
}

impl SheetSettings {
    pub(super) fn from_view(view: Option<&crate::view::View>, protected: bool) -> Self {
        let Some(view) = view else {
            return Self {
                protected,
                ..Self::default()
            };
        };
        Self {
            auto_filter: None,
            frozen_panes: view
                .pane()
                .filter(|_| view.has_frozen_panes())
                .map(|p| (p.horizontal_split(), p.vertical_split())),
            protected,
            zoom: view
                .zoom_fraction()
                .and_then(|(n, d)| {
                    let d = u32::from(d);
                    let percent = (100 * u32::from(n) + d / 2) / d;
                    u16::try_from(percent).ok()
                })
                .or_else(|| {
                    if view.is_page_break_preview() {
                        view.page_break_zoom_percent()
                    } else {
                        view.normal_zoom_percent()
                    }
                }),
            right_to_left: view.is_right_to_left(),
            gridlines_hidden: !view.shows_gridlines(),
            headings_hidden: !view.shows_row_column_headers(),
        }
    }
}

pub(super) fn settings(
    bytes: &[u8],
    sheet: usize,
) -> Result<(SheetSettings, super::edit::PrintSettings)> {
    let globals = Globals::parse(bytes)?;
    let mut views = crate::view::ViewCollector::new();
    let mut protection = crate::protection::SheetProtectionCollector::new();
    let records = stream::substream(bytes, globals.worksheet(sheet)?)?;
    let print = super::edit::PrintSettings::read(bytes, &globals, sheet, &records);
    let filter = records
        .iter()
        .take_while(|r| r.kind != stream::DIMENSIONS)
        .find(|r| r.kind == AUTO_FILTER_INFO)
        .and_then(|_| filter_database(bytes, &globals, sheet))
        .map(|(_, area)| area);
    for record in records {
        let offset = u32::try_from(record.start)
            .map_err(|_| crate::Error::InvalidData("worksheet record offset exceeds u32".into()))?;
        views.feed_record_at(record.kind, record.payload(bytes), offset)?;
        protection.feed_record(record.kind, record.payload(bytes), offset)?;
    }
    let (views, _) = views.finish_reporting()?;
    Ok((
        SheetSettings {
            auto_filter: filter,
            ..SheetSettings::from_view(
                views.first(),
                protection
                    .finish(&mut crate::ToleranceReport::default())?
                    .is_protected(),
            )
        },
        print,
    ))
}

/// Every feature `select` names on the worksheet at catalog position `sheet`.
pub(super) fn read(
    stream_bytes: &[u8],
    globals: &Globals,
    layout: &Sheet,
    sheet: usize,
    select: FeatureSet,
    limits: &SourceLimits,
) -> Result<Features> {
    let mut out = Features::default();
    let needs_context = layout.tail().any(|(_, record)| match record.kind {
        DV => select.contains(FeatureSet::VALIDATIONS),
        COND_FMT | COND_FMT12 => select.contains(FeatureSet::FORMATS),
        _ => false,
    });
    let context = needs_context.then(|| formula_context(stream_bytes, globals));
    if select.contains(FeatureSet::NOTES) {
        let mut collector = crate::comments::CommentCollector::new();
        for (_, record) in layout.tail() {
            if record.kind != stream::BOF {
                collector.feed_record(record.kind, record.payload(stream_bytes))?;
            }
        }
        out.notes = collector
            .finish()?
            .into_iter()
            .map(|comment| Note {
                row: comment.row(),
                column: u16::from(comment.column()),
                author: Some(comment.author().to_owned()),
                text: comment.text().to_owned(),
                visible: comment.visibility() == crate::comments::Visibility::Visible,
                object_id: comment.identity().object_id(),
            })
            .collect();
    }
    if select.contains(FeatureSet::HYPERLINKS) {
        let mut collector = crate::hyperlinks::HyperlinkCollector::new(*limits);
        // The workbook open already recorded the repairs these records need.
        let mut repairs = crate::leniency::ToleranceReport::default();
        for (_, record) in layout.tail() {
            if record.kind != stream::BOF {
                collector.feed_record(
                    record.kind,
                    record.payload(stream_bytes),
                    &mut crate::leniency::RecordRepairs::new(&mut repairs, 0),
                )?;
            }
        }
        out.hyperlinks = collector.finish();
    }
    if select.contains(FeatureSet::DRAWINGS)
        && let Some(block) = Block::parse(stream_bytes, layout)?
    {
        let store = drawing_store(stream_bytes, globals)?;
        out.drawings = block
            .objects
            .iter()
            .filter_map(|object| drawing_of(object, &store))
            .collect();
    }
    if select.contains(FeatureSet::FORMATS) {
        out.formats = formats(stream_bytes, globals, layout, context.as_ref())?;
    }
    if select.contains(FeatureSet::VALIDATIONS) {
        for (_, record) in layout.tail() {
            if record.kind == DV {
                let rule = crate::data_validation::parse_dv(
                    record.payload(stream_bytes),
                    context.as_ref(),
                )?;
                out.validations
                    .push(validation_of(record.payload(stream_bytes), &rule));
            }
        }
    }
    if select.contains(FeatureSet::AUTO_FILTER) {
        if let Some(index) = layout.find(AUTO_FILTER_INFO) {
            let columns = u16_at(layout.records[index].payload(stream_bytes), 0);
            out.auto_filter = Some(AutoFilter {
                area: filter_database(stream_bytes, globals, sheet).map(|(_, area)| area),
                columns,
            });
        }
    }
    if select.contains(FeatureSet::PAGE_BREAKS) {
        for record in &layout.records[..layout.dimensions] {
            match record.kind {
                HORIZONTAL_PAGE_BREAKS => out.row_breaks = breaks(record.payload(stream_bytes)),
                VERTICAL_PAGE_BREAKS => out.column_breaks = breaks(record.payload(stream_bytes)),
                _ => {},
            }
        }
    }
    let _ = DVAL;
    Ok(out)
}

pub(super) fn drawing_content(stream: &[u8], layout: &Sheet) -> DrawingContent {
    let mut out = DrawingContent::default();
    let block = match Block::parse(stream, layout) {
        Ok(Some(block)) => block,
        Ok(None) => return out,
        Err(_) => {
            out.drawing_unreadable = true;
            return out;
        },
    };
    for (order, object) in block.objects.iter().enumerate() {
        if let Some(drawing) = drawing_of(object, &[]) {
            let non_default = |id| object.prop(id).is_some_and(|p| p.value != 0);
            let approximated_paint = (matches!(drawing.fill, Some(Fill::Solid(_)))
                && non_default(0x0180))
                || (matches!(drawing.line, Some(Line::Solid { .. }))
                    && [0x01c4, 0x01cd, 0x01ce, 0x01cf]
                        .into_iter()
                        .any(non_default));
            let markers = drawing
                .anchor
                .map(|a| (a.top_left(), a.bottom_right(), a.behavior()))
                .or_else(|| object.anchor.as_ref().and_then(anchor_markers));
            out.drawings.push(DrawingObject {
                markers,
                approximated_paint,
                drawing,
                order,
                picture_id: object.prop(0x0104).map(|p| p.value),
                ole_preview: object.ole.is_some() || object.flags & 0x10 != 0,
                geometry: object.prop(0x0145).and_then(|_| custom_geometry(object)),
            });
        } else if let Some((5, id)) = object.obj {
            out.chart_anchors.push(ChartAnchor {
                object_id: id,
                order,
                name: object.complex_text(0x0380),
                anchor: object.anchor.as_ref().and_then(sheet_anchor),
            });
        } else if object.group {
            out.drawing_groups += 1;
        }
    }
    out
}

pub(super) fn breaks(payload: &[u8]) -> Vec<PageBreak> {
    let count = usize::from(u16_at(payload, 0));
    (0..count)
        .filter(|index| 2 + index * 6 + 6 <= payload.len())
        .map(|index| PageBreak {
            index: u16_at(payload, 2 + index * 6),
            min: u16_at(payload, 4 + index * 6),
            max: u16_at(payload, 6 + index * 6),
        })
        .collect()
}

/// The `_FilterDatabase` name of `sheet`: its `Lbl` record index in the
/// globals and its range.
pub(super) fn filter_database(
    stream_bytes: &[u8],
    globals: &Globals,
    sheet: usize,
) -> Option<(usize, Area)> {
    globals
        .records
        .iter()
        .enumerate()
        .find_map(|(index, record)| {
            if record.kind != LBL {
                return None;
            }
            let payload = record.payload(stream_bytes);
            let flags = u16_at(payload, 0);
            let cch = usize::from(*payload.get(3)?);
            let cce = usize::from(u16_at(payload, 4));
            let itab = usize::from(u16_at(payload, 8));
            if flags & 0x0020 == 0 || cch != 1 || itab != sheet + 1 {
                return None;
            }
            // Name: one built-in code after its fHighByte.
            let wide = payload.get(14)? & 1 == 1;
            if *payload.get(15)? != 0x0d {
                return None;
            }
            let rgce = 15 + if wide { 2 } else { 1 };
            let tokens = payload.get(rgce..rgce + cce)?;
            let area = area3d(tokens)?;
            Some((index, area))
        })
}

/// The rectangle of a lone `PtgArea3d` formula.
pub(super) fn area3d(tokens: &[u8]) -> Option<Area> {
    let ptg = *tokens.first()?;
    if !matches!(ptg, 0x3b | 0x5b | 0x7b) || tokens.len() < 11 {
        return None;
    }
    Some(Area {
        first_row: u16_at(tokens, 3),
        last_row: u16_at(tokens, 5),
        first_column: u16_at(tokens, 7) & 0x3fff,
        last_column: u16_at(tokens, 9) & 0x3fff,
    })
}

fn validation_of(payload: &[u8], rule: &crate::DataValidationRule) -> Validation {
    let flags = u32_at(payload, 0);
    let text = |value: Option<&str>| {
        value
            .filter(|value| !value.is_empty() && *value != "\u{0}")
            .map(str::to_owned)
    };
    let render = |formula: Option<&crate::DataValidationFormula>| {
        formula.and_then(|formula| formula.rendered().map(|text| bare(text).to_owned()))
    };
    let list = flags & 0x80 != 0;
    let mut formula1 = render(rule.formula1());
    if list {
        // An explicit list renders as a quoted string with NUL separators.
        formula1 = formula1.map(|value| value.replace('\0', ","));
    }
    Validation {
        ranges: rule
            .ranges()
            .iter()
            .map(|range| Area {
                first_row: range.first_row(),
                last_row: range.last_row(),
                first_column: u16::from(range.first_column()),
                last_column: u16::from(range.last_column()),
            })
            .collect(),
        kind: (flags & 0x0f) as u8,
        operator: ((flags >> 20) & 0x0f) as u8,
        error_style: ((flags >> 4) & 0x07) as u8,
        formula1,
        formula2: render(rule.formula2()),
        allow_blank: flags & 0x100 != 0,
        suppress_dropdown: flags & 0x200 != 0,
        show_input: flags & 0x0004_0000 != 0,
        show_error: flags & 0x0008_0000 != 0,
        prompt_title: text(rule.prompt_title()),
        prompt: text(rule.prompt()),
        error_title: text(rule.error_title()),
        error: text(rule.error()),
    }
}

/// The blip store entries (type and size) by one-based `pib`.
pub(super) fn drawing_store(stream_bytes: &[u8], globals: &Globals) -> Result<Vec<(u8, u32)>> {
    let Some(group) = drawing::Group::parse(stream_bytes, globals)? else {
        return Ok(Vec::new());
    };
    Ok(group
        .store()?
        .map(|(_, entries)| {
            entries
                .iter()
                .map(|entry| (entry.win, entry.size))
                .collect()
        })
        .unwrap_or_default())
}

/// The cell anchor of an `OfficeArtClientAnchorSheet` payload.
pub(super) fn sheet_anchor(bytes: &[u8; 18]) -> Option<crate::SheetAnchor> {
    let (from, to, behavior) = anchor_markers(bytes)?;
    crate::SheetAnchor::new(from, to, behavior).ok()
}

fn anchor_markers(
    bytes: &[u8; 18],
) -> Option<(
    crate::AnchorPoint,
    crate::AnchorPoint,
    crate::AnchorBehavior,
)> {
    let point = |at: usize| {
        crate::AnchorPoint::new(
            u16_at(bytes, at),
            u16_at(bytes, at + 4),
            i16::from_le_bytes([bytes[at + 2], bytes[at + 3]]),
            i16::from_le_bytes([bytes[at + 6], bytes[at + 7]]),
        )
        .ok()
    };
    let behavior = match u16_at(bytes, 0) & 3 {
        0 => crate::AnchorBehavior::MoveAndResize,
        2 => crate::AnchorBehavior::MoveWithoutResize,
        _ => crate::AnchorBehavior::Absolute,
    };
    let from = point(2)?;
    let to = point(10)?;
    ((from.column(), from.x()) <= (to.column(), to.x())
        && (from.row(), from.y()) <= (to.row(), to.y()))
        .then_some((from, to, behavior))
}

/// The drawing an object projects: a picture or a plain shape; comments,
/// form controls, charts, groups and OLE equations are not drawings here.
pub(super) fn drawing_of(object: &Object, store: &[(u8, u32)]) -> Option<Drawing> {
    let (ot, object_id) = object.obj?;
    // An OLE equation is listed as an equation, not as a picture.
    if object.group
        || object
            .ole
            .as_ref()
            .is_some_and(drawing::OleLink::is_equation)
    {
        return None;
    }
    let kind = match ot {
        8 => DrawingKind::Picture,
        1 | 2 | 3 | 4 | 6 | 9 | 0x1e => DrawingKind::Shape,
        _ => return None,
    };
    let anchor = object.anchor.as_ref().and_then(sheet_anchor);
    let rotation = object
        .prop(0x0004)
        .map_or(0.0, |prop| f64::from(prop.value as i32) / 65_536.0);
    let bool_prop = |id: u16, bit: u32, default: bool| {
        object.prop(id).map_or(default, |prop| {
            let use_bit = bit << 16;
            if prop.value & use_bit != 0 {
                prop.value & bit != 0
            } else {
                default
            }
        })
    };
    let colorref = |value: u32| {
        // OfficeArtCOLORREF: 0x00BBGGRR.
        ((value & 0xff) << 16) | (value & 0xff00) | ((value >> 16) & 0xff)
    };
    let (fill, line) = if kind == DrawingKind::Shape {
        let filled = bool_prop(0x01bf, 0x10, true);
        let fill = if filled {
            Fill::Solid(
                object
                    .prop(0x0181)
                    .map_or(0x00ff_ffff, |prop| colorref(prop.value)),
            )
        } else {
            Fill::None
        };
        let lined = bool_prop(0x01ff, 0x08, true);
        let line = if lined {
            Line::Solid {
                color: object.prop(0x01c0).map_or(0, |prop| colorref(prop.value)),
                width: object.prop(0x01cb).map_or(9_525, |prop| prop.value),
            }
        } else {
            Line::None
        };
        (Some(fill), Some(line))
    } else {
        (None, None)
    };
    let image = (kind == DrawingKind::Picture)
        .then(|| object.prop(0x0104))
        .flatten()
        .and_then(|prop| store.get((prop.value as usize).checked_sub(1)?))
        .map(|(win, size)| (drawing::content_type(*win), *size));
    Some(Drawing {
        kind,
        object_id,
        shape_id: object.shape_id,
        shape_type: object.shape_type,
        name: object.complex_text(0x0380),
        description: object.complex_text(0x0381),
        text: object.text.clone().filter(|text| !text.is_empty()),
        anchor,
        rotation,
        flip_h: object.flags & 0x40 != 0,
        flip_v: object.flags & 0x80 != 0,
        fill,
        line,
        image,
    })
}

// ---------------------------------------------------------------------------
// Conditional formats

fn formats(
    stream_bytes: &[u8],
    globals: &Globals,
    layout: &Sheet,
    context: Option<&FormulaContext>,
) -> Result<Vec<ConditionalFormat>> {
    let mut collector = crate::conditional_format::ConditionalFormatCollector::new();
    let mut order = Vec::new();
    for (_, record) in layout.tail() {
        match record.kind {
            COND_FMT => order.push(false),
            COND_FMT12 => order.push(true),
            _ => {},
        }
        if record.kind != stream::BOF {
            collector.feed_record(record.kind, record.payload(stream_bytes), context)?;
        }
    }
    let (legacy, future, extensions) = collector.finish()?;
    let palette = palette(stream_bytes, globals);
    let mut legacy = legacy.into_iter();
    let mut future = future.into_iter();
    let mut out = Vec::with_capacity(order.len());
    for (position, is_future) in order.into_iter().enumerate() {
        if is_future {
            let Some(formatting) = future.next() else {
                break;
            };
            out.push(ConditionalFormat {
                ranges: formatting.ranges().iter().map(area_of).collect(),
                future: true,
                rule_count: formatting.rules().len(),
                rule: formatting.rules().first().and_then(|rule| {
                    rule12(
                        rule,
                        &palette,
                        None,
                        FormulaOrigin::new(context, formatting.ranges()),
                    )
                }),
            });
        } else {
            let Some(formatting) = legacy.next() else {
                break;
            };
            let extension = extensions.iter().find(|extension| {
                extension.identifier() == formatting.identifier()
                    && extension.legacy_rule_index() == Some(0)
            });
            out.push(ConditionalFormat {
                ranges: formatting.ranges().iter().map(area_of).collect(),
                future: false,
                rule_count: formatting.rules().len(),
                rule: formatting.rules().first().and_then(|rule| {
                    let priority = extension.map_or_else(
                        || u16::try_from(position + 1).unwrap_or(u16::MAX),
                        crate::ConditionalExtension::priority,
                    );
                    legacy_rule(
                        rule,
                        priority,
                        extension,
                        &palette,
                        FormulaOrigin::new(context, formatting.ranges()),
                    )
                }),
            });
        }
    }
    Ok(out)
}

/// Additional colors and options for publishing an Office 2007 visual rule.
#[derive(Debug, Clone, Default)]
#[non_exhaustive]
pub struct VisualDetails {
    /// BIFF colors with their source kind and tint, in threshold order.
    pub colors: Vec<FormatColor>,
    /// Data bars grow from the right edge.
    pub right_to_left: bool,
    /// Per-icon equality flags.
    pub inclusive: Vec<bool>,
}

impl crate::Worksheet {
    /// Project every conditional rule from the parsed worksheet, including CF12
    /// rules attached to a legacy range by CFEx. Rules are in priority order.
    pub fn visual_rules<R: std::io::Read + std::io::Seek>(
        &self,
        workbook: &crate::raw::Reader<R>,
    ) -> Vec<(ConditionalFormat, VisualDetails)> {
        self.project_visual_rules(workbook, None)
    }

    /// Projects conditional rules and visual thresholds using the supplied
    /// workbook name and external-sheet indices. A missing rule indicates
    /// a formula the projection could not represent. Range lists are ordered
    /// by position and relative operands count from the smallest row and column
    /// over all output ranges.
    pub fn visual_rules_with_context<R: std::io::Read + std::io::Seek>(
        &self,
        workbook: &crate::raw::Reader<R>,
        context: &dyn crate::formula_expr::DecodeContext,
    ) -> Vec<(ConditionalFormat, VisualDetails)> {
        self.project_visual_rules(workbook, Some(context))
    }

    fn project_visual_rules<R: std::io::Read + std::io::Seek>(
        &self,
        workbook: &crate::raw::Reader<R>,
        context: Option<&dyn crate::formula_expr::DecodeContext>,
    ) -> Vec<(ConditionalFormat, VisualDetails)> {
        let palette = workbook.palette();
        let extensions = self.conditional_format_extensions();
        enum Source<'a> {
            Classic(
                &'a crate::ConditionalRule,
                u16,
                Option<&'a crate::ConditionalExtension>,
            ),
            Future(&'a crate::ConditionalRule12),
        }
        let mut sources = Vec::new();
        let mut ordinal = 0_u16;
        let explicit: std::collections::HashSet<_> = self
            .conditional_formattings12()
            .iter()
            .flat_map(|group| group.rules().iter().map(|r| r.priority()))
            .chain(extensions.iter().map(|ext| {
                ext.future_rule()
                    .map_or_else(|| ext.priority(), |r| r.priority())
            }))
            .collect();
        for group in self.conditional_formattings() {
            for (index, rule) in group.rules().iter().enumerate() {
                let extension = extensions.iter().find(|ext| {
                    ext.identifier() == group.identifier()
                        && ext.legacy_rule_index().map(usize::from) == Some(index)
                });
                let priority = extension.map_or_else(
                    || {
                        ordinal = ordinal.saturating_add(1);
                        while ordinal < u16::MAX && explicit.contains(&ordinal) {
                            ordinal += 1;
                        }
                        ordinal
                    },
                    crate::ConditionalExtension::priority,
                );
                sources.push((group.ranges(), Source::Classic(rule, priority, extension)));
            }
            for rule in extensions
                .iter()
                .filter(|ext| ext.identifier() == group.identifier())
                .filter_map(crate::ConditionalExtension::future_rule)
            {
                sources.push((group.ranges(), Source::Future(rule)));
            }
        }
        for group in self.conditional_formattings12() {
            for rule in group.rules() {
                sources.push((group.ranges(), Source::Future(rule)));
            }
        }
        let canonical = |ranges: &[crate::ConditionalFormatRange]| {
            let mut key = ranges.to_vec();
            litchi_core::sort::by_key(&mut key, |v| {
                (
                    v.first_column(),
                    v.first_row(),
                    v.last_column(),
                    v.last_row(),
                )
            });
            key
        };
        let mut split_ranges = std::collections::HashSet::new();
        if let Some(ctx) = context {
            for (ranges, rule) in &sources {
                if ranges.len() < 2 {
                    continue;
                }
                let operands = match rule {
                    Source::Classic(r, ..) => [r.formula1_tokens(), r.formula2_tokens()],
                    Source::Future(r) => [r.formula1_tokens(), r.formula2_tokens()],
                };
                let (row, column) = corner(ranges);
                let mut origins = Vec::with_capacity(ranges.len() + 1);
                origins.push((row.into(), column.into()));
                for range in ranges.iter() {
                    origins.push((range.last_row().into(), range.last_column().into()));
                }
                if crate::formula_expr::rule_needs_separate_origins(&operands, &origins, ctx) {
                    split_ranges.insert(canonical(ranges));
                }
            }
        }
        let mut formats = Vec::new();
        for (ranges, rule) in sources {
            let split = !split_ranges.is_empty() && split_ranges.contains(&canonical(ranges));
            for part in ranges.chunks(if split { 1 } else { ranges.len().max(1) }) {
                let mut origin = FormulaOrigin::new(Some(workbook.cf_formula_context()), ranges);
                origin.decode = context;
                origin.split = split;
                let mut output: Vec<_> = part.iter().map(area_of).collect();
                if context.is_some() {
                    litchi_core::sort::by_key(&mut output, |r| {
                        (r.first_column, r.first_row, r.last_column, r.last_row)
                    });
                    origin.output = corner(part);
                }
                let mut details = VisualDetails::default();
                let converted = match rule {
                    Source::Classic(r, priority, ext) => {
                        legacy_rule(r, priority, ext, palette, origin)
                    },
                    Source::Future(r) => rule12(r, palette, Some(&mut details), origin),
                };
                formats.push((
                    ConditionalFormat {
                        ranges: output,
                        future: matches!(rule, Source::Future(_)),
                        rule_count: 1,
                        rule: converted,
                    },
                    details,
                ));
            }
        }
        litchi_core::sort::by_key(&mut formats, |(format, _)| {
            format.rule.as_ref().map(|rule| rule.priority)
        });
        formats
    }
}

fn area_of(range: &crate::ConditionalFormatRange) -> Area {
    Area {
        first_row: range.first_row(),
        last_row: range.last_row(),
        first_column: u16::from(range.first_column()),
        last_column: u16::from(range.last_column()),
    }
}

fn legacy_rule(
    rule: &crate::ConditionalRule,
    priority: u16,
    extension: Option<&crate::ConditionalExtension>,
    palette: &crate::Palette,
    origin: FormulaOrigin<'_>,
) -> Option<Rule> {
    let (rule_type, operator) = match rule.kind() {
        crate::ConditionalRuleKind::CellValue(comparison) => {
            (RuleType::CellIs, Some(comparison_code(comparison)))
        },
        _ => (RuleType::Expression, None),
    };
    let formulas = origin.formulas([
        (rule.formula1_tokens(), rule.formula1_rendered()),
        (rule.formula2_tokens(), rule.formula2_rendered()),
    ])?;
    let mut out = Rule {
        rule_type,
        operator,
        formulas,
        priority,
        stop_if_true: extension.is_some_and(crate::ConditionalExtension::stop_if_true),
        template: if rule_type == RuleType::CellIs { 0 } else { 1 },
        text: None,
        text_operator: 0,
        parameter: 0,
        percent: false,
        bottom: false,
        color_scale: None,
        data_bar: None,
        icon_set: None,
        style: style_of(rule.style(), palette),
    };
    if let Some(extension) = extension {
        out.template = u16::from(extension.template());
        apply_template(&mut out, extension.template_parameters());
    }
    Some(out)
}

fn comparison_code(comparison: crate::ConditionalComparison) -> u8 {
    use crate::ConditionalComparison as C;
    match comparison {
        C::Between => 1,
        C::NotBetween => 2,
        C::Equal => 3,
        C::NotEqual => 4,
        C::GreaterThan => 5,
        C::LessThan => 6,
        C::GreaterThanOrEqual => 7,
        _ => 8,
    }
}

fn style_of(style: &crate::ConditionalStyle, palette: &crate::Palette) -> Style {
    let mut out = Style::default();
    if let Some(pattern) = style.pattern() {
        if pattern.fill_pattern() != 0 {
            let icv = if style.is_pattern_background_modified() {
                pattern.background_color_index()
            } else {
                pattern.foreground_color_index()
            };
            out.fill = rgb_of(palette, u32::from(icv));
        }
    }
    if let Some(font) = style.font() {
        let raw = font.raw_data();
        font_of(raw, palette, &mut out);
    }
    out
}

/// Project a `DXFFntD` (118 bytes).
fn font_of(raw: &[u8], palette: &crate::Palette, out: &mut Style) {
    if raw.len() < 118 {
        return;
    }
    let count = usize::from(raw[0]);
    if count > 0 {
        let wide = raw[1] & 1 == 1;
        let chars = &raw[2..64];
        out.font_name = Some(if wide {
            let units: Vec<u16> = chars
                .chunks_exact(2)
                .take(count)
                .map(|pair| u16::from_le_bytes([pair[0], pair[1]]))
                .collect();
            String::from_utf16_lossy(&units)
        } else {
            chars
                .iter()
                .take(count)
                .map(|byte| char::from(*byte))
                .collect()
        });
    }
    let height = u32_at(raw, 64);
    if height != u32::MAX && height != 0 {
        out.size_twips = Some(height);
    }
    let ts = u32_at(raw, 68);
    let ts_ninch = u32_at(raw, 88);
    if ts_ninch & 0x02 == 0 {
        out.italic = Some(ts & 0x02 != 0);
    }
    if ts_ninch & 0x80 == 0 {
        out.strike = Some(ts & 0x80 != 0);
    }
    if u32_at(raw, 100) == 0 {
        out.bold = Some(u16_at(raw, 72) >= 700);
    }
    if u32_at(raw, 96) == 0 && raw[76] != 0 {
        out.underline = Some(raw[76]);
    }
    let icv = u32_at(raw, 80);
    if icv != u32::MAX && icv != 0x7fff {
        out.font_color = rgb_of(palette, icv);
    }
}

fn rule12(
    rule: &crate::ConditionalRule12,
    palette: &crate::Palette,
    details: Option<&mut VisualDetails>,
    origin: FormulaOrigin<'_>,
) -> Option<Rule> {
    use crate::ConditionalRule12Kind as K;
    if origin.decode.is_some() && !rule.active_formula_tokens().is_empty() {
        return None;
    }
    let (rule_type, operator) = match rule.kind() {
        K::CellValue(comparison) => (RuleType::CellIs, Some(comparison_code(comparison))),
        K::ColorScale => (RuleType::ColorScale, None),
        K::DataBar => (RuleType::DataBar, None),
        K::IconSet => (RuleType::IconSet, None),
        K::Filter => (RuleType::TopN, None),
        _ => (RuleType::Expression, None),
    };
    let formulas = origin.formulas([
        (rule.formula1_tokens(), rule.formula1_rendered()),
        (rule.formula2_tokens(), rule.formula2_rendered()),
    ])?;
    let mut out = Rule {
        rule_type,
        operator,
        formulas,
        priority: rule.priority(),
        stop_if_true: rule.stop_if_true(),
        template: rule.template(),
        text: None,
        text_operator: 0,
        parameter: 0,
        percent: false,
        bottom: false,
        color_scale: None,
        data_bar: None,
        icon_set: None,
        style: dxfn12(rule.differential_format(), palette),
    };
    apply_template(&mut out, rule.template_parameters());
    let payload = rule.rule_payload();
    match rule_type {
        RuleType::ColorScale => out.color_scale = color_scale(payload, details, origin),
        RuleType::DataBar => out.data_bar = data_bar(payload, details, origin),
        RuleType::IconSet => out.icon_set = icon_set(payload, details, origin),
        RuleType::TopN => {
            // CFFilter: cbFilter, reserved, flags, iParam.
            if payload.len() >= 6 {
                out.bottom = payload[3] & 1 == 0;
                out.percent = payload[3] & 2 != 0;
                out.parameter = u16_at(payload, 4);
            }
        },
        _ => {},
    }
    Some(out)
}

fn apply_template(rule: &mut Rule, params: &[u8; 16]) {
    match rule.template {
        5 => {
            rule.rule_type = RuleType::TopN;
            rule.bottom = params[0] & 1 == 0;
            rule.percent = params[0] & 2 != 0;
            rule.parameter = u16_at(params, 1);
        },
        8 => {
            rule.text_operator = u16_at(params, 0);
            rule.text = rule.formulas.first().and_then(|formula| quoted(formula));
        },
        0x19 | 0x1a | 0x1d | 0x1e => rule.parameter = u16_at(params, 0),
        _ => {},
    }
}

/// The first string literal of a rendered formula.
fn quoted(formula: &str) -> Option<String> {
    let start = formula.find('"')? + 1;
    let mut out = String::new();
    let mut chars = formula[start..].chars().peekable();
    while let Some(char) = chars.next() {
        if char == '"' {
            if chars.peek() == Some(&'"') {
                out.push('"');
                chars.next();
                continue;
            }
            return Some(out);
        }
        out.push(char);
    }
    None
}

fn dxfn12(bytes: &[u8], palette: &crate::Palette) -> Style {
    let size = u32_at(bytes, 0) as usize;
    if size == 0 || bytes.len() < 4 + size {
        return Style::default();
    }
    // A CF record shape around the DXFN lets the classic parser read it.
    let mut record = vec![2u8, 0, 0, 0, 0, 0];
    record.extend_from_slice(&bytes[4..4 + size]);
    match crate::conditional_format::parse_cf(&record, None) {
        Ok(rule) => style_of(rule.style(), palette),
        Err(_) => Style::default(),
    }
}

#[derive(Clone, Copy)]
struct FormulaOrigin<'a> {
    decode: Option<&'a dyn crate::formula_expr::DecodeContext>,
    context: Option<&'a FormulaContext>,
    row: u16,
    column: u8,
    output: (u16, u8),
    split: bool,
}

/// The cell a conditional format's relative references count from: the
/// smallest row and column over all its ranges.
#[inline(never)]
fn corner(ranges: &[crate::ConditionalFormatRange]) -> (u16, u8) {
    let cells = ranges
        .iter()
        .map(|range| (range.first_row().into(), range.first_column().into()));
    let (row, column) = litchi_sheet::formula::rule_origin(cells).unwrap_or_default();
    (row as u16, column as u8)
}

impl<'a> FormulaOrigin<'a> {
    fn new(context: Option<&'a FormulaContext>, ranges: &[crate::ConditionalFormatRange]) -> Self {
        let (row, column) = corner(ranges);
        Self {
            decode: None,
            context,
            row,
            column,
            output: (row, column),
            split: false,
        }
    }

    fn render(self, tokens: &[u8]) -> Option<String> {
        if let Some(context) = self.decode {
            let decode = if self.split {
                crate::formula_expr::decode_rule_area
            } else {
                crate::formula_expr::decode_rebased_rule
            };
            let expr = decode(
                tokens,
                (self.row.into(), self.column.into()),
                (self.output.0.into(), self.output.1.into()),
                context,
            )
            .ok()?;
            Some(litchi_sheet::formula::text::print(&expr))
        } else {
            crate::formula::render_shared_formula(
                tokens,
                self.context,
                self.row,
                self.column.into(),
            )
            .map(|text| bare(&text).to_owned())
        }
    }

    fn formulas(self, operands: [(&[u8], Option<&str>); 2]) -> Option<Vec<String>> {
        let mut result = Vec::new();
        for (tokens, rendered) in operands {
            if tokens.is_empty() {
                continue;
            }
            if self.decode.is_some() {
                result.push(self.render(tokens)?);
            } else if let Some(value) = self
                .render(tokens)
                .or_else(|| rendered.map(|text| bare(text).to_owned()))
            {
                result.push(value);
            }
        }
        Some(result)
    }
}

/// Parse one `CFVO` at `at`; returns it and the offset after it.
fn cfvo(bytes: &[u8], at: usize, origin: FormulaOrigin<'_>) -> Option<(Threshold, usize)> {
    let kind = *bytes.get(at)?;
    let cce = usize::from(u16_at(bytes, at + 1));
    let mut next = at + 3;
    let tokens = bytes.get(next..next + cce)?;
    next += cce;
    let value = if cce > 0 {
        origin.render(tokens)
    } else if matches!(kind, 2 | 3) {
        None
    } else {
        let number = f64::from_le_bytes(bytes.get(next..next + 8)?.try_into().ok()?);
        next += 8;
        Some(format_number(number))
    };
    Some((Threshold { kind, value }, next))
}

/// A rendered formula without its leading `=`.
fn bare(formula: &str) -> &str {
    formula.strip_prefix('=').unwrap_or(formula)
}

/// A number in its shortest round-trip spelling, integers without a
/// fraction.
pub(super) fn format_number(number: f64) -> String {
    if number.fract() == 0.0 && number.abs() < 1e15 {
        let integer = number as i64;
        integer.to_string()
    } else {
        number.to_string()
    }
}

/// A `CFColor` (16 bytes) as RGB, when it is one.
fn format_color(bytes: &[u8], at: usize) -> Option<FormatColor> {
    let bytes = bytes.get(at..at + 16)?;
    let tint = f64::from_le_bytes(bytes[8..16].try_into().ok()?);
    Some(FormatColor {
        kind: u32_at(bytes, 0),
        value: u32_at(bytes, 4),
        tint,
    })
}

fn cf_color(bytes: &[u8], at: usize) -> Option<u32> {
    let kind = u32_at(bytes, at);
    let value = u32_at(bytes, at + 4);
    match kind {
        // XCLRRGB: LongRGBA (R, G, B, A bytes).
        2 => Some(((value & 0xff) << 16) | (value & 0xff00) | ((value >> 16) & 0xff)),
        1 => rgb_of(&crate::Palette::default(), value),
        _ => None,
    }
}

fn color_scale(
    bytes: &[u8],
    mut details: Option<&mut VisualDetails>,
    origin: FormulaOrigin<'_>,
) -> Option<ColorScale> {
    let count = usize::from(*bytes.get(3)?);
    let mut at = 6;
    let mut thresholds = Vec::with_capacity(count);
    for _ in 0..count {
        let (threshold, next) = cfvo(bytes, at, origin)?;
        thresholds.push(threshold);
        at = next + 8;
    }
    let mut points = Vec::with_capacity(count);
    for threshold in thresholds {
        if let Some(d) = details.as_deref_mut() {
            d.colors.push(format_color(bytes, at + 8)?);
        }
        let color = cf_color(bytes, at + 8);
        points.push((threshold, color));
        at += 24;
    }
    Some(ColorScale { points })
}

fn data_bar(
    bytes: &[u8],
    details: Option<&mut VisualDetails>,
    origin: FormulaOrigin<'_>,
) -> Option<DataBar> {
    let flags = *bytes.get(3)?;
    let min_length = *bytes.get(4)?;
    let max_length = *bytes.get(5)?;
    let color = cf_color(bytes, 6);
    let (min, next) = cfvo(bytes, 22, origin)?;
    let (max, _) = cfvo(bytes, next, origin)?;
    if let Some(d) = details {
        d.colors.push(format_color(bytes, 6)?);
        d.right_to_left = flags & 1 != 0;
    }
    Some(DataBar {
        color,
        min,
        max,
        min_length,
        max_length,
        // Excel writes the second CFDatabar option bit for a bar-only cell.
        show_value: flags & 2 == 0,
    })
}

fn icon_set(
    bytes: &[u8],
    mut details: Option<&mut VisualDetails>,
    origin: FormulaOrigin<'_>,
) -> Option<IconSet> {
    let count = usize::from(*bytes.get(3)?);
    let set = *bytes.get(4)?;
    let flags = *bytes.get(5)?;
    let mut at = 6;
    let mut thresholds = Vec::with_capacity(count);
    for _ in 0..count {
        let (threshold, next) = cfvo(bytes, at, origin)?;
        thresholds.push(threshold);
        if let Some(d) = details.as_deref_mut() {
            d.inclusive.push(*bytes.get(next)? != 0);
        }
        at = next + 5;
    }
    Some(IconSet {
        icon_set: set,
        reverse: flags & 4 != 0,
        show_value: flags & 1 == 0,
        thresholds,
    })
}

#[test]
fn scl_zoom_uses_the_full_numerator_and_rejects_excessive_ratios() {
    use crate::view::{SCL_RECORD_TYPE, ViewCollector, WINDOW2_RECORD_TYPE};
    let mut collector = ViewCollector::new();
    collector
        .feed_record(WINDOW2_RECORD_TYPE, &[0; 18])
        .unwrap();
    // 65600% would truncate to 64% in u16. SCL rejects it before projection.
    assert!(
        collector
            .feed_record(SCL_RECORD_TYPE, &[0x90, 2, 1, 0])
            .is_err()
    );
    collector
        .feed_record(SCL_RECORD_TYPE, &[0xff, 0x7f, 0, 0x20])
        .unwrap();
    let views = collector.finish().unwrap();
    assert_eq!(
        SheetSettings::from_view(views.first(), false).zoom,
        Some(400)
    );
}
