//! Values of a shape's text and tables, in OfficeCLI's spellings
//! (`PowerPointHandler.NodeBuilder.cs`).
//!
//! Text values come from the leaf's DrawingML text-body reader,
//! which reports local properties only; table values come from
//! the leaf's table reader over the graphic frame. Every function here
//! borrows the leaf value and allocates only where OfficeCLI's text is
//! composed (`1.5x`, `33%`, a cell's text).

use std::borrow::Cow;

use litchi_drawingml::color::{
    self as drawing, Base as DrawingBase, Transform as DrawingTransform,
};
use litchi_drawingml::text::body::{
    Body, Paragraph, ParagraphProperties, Run, RunKind, RunProperties, Spacing,
};
use litchi_drawingml::text::{Alignment, Strike, Underline};
use litchi_pptx::shape::owned::Handle as ShapeHandle;
use litchi_pptx::table::shape::TableIndex;

use super::node::TableItem;
use super::spec::{Kind, ParagraphKey, RunKey, ShapeKey};
use super::write::text::glyph::{Part as OutlinePart, outline_text};
use crate::error::Result;
use crate::node::Value;
use crate::value::{Color, Rgba, Scheme, System, Transform, TransformKind};

/// What a listed run is: a text run (`run[N]`) or a line break
/// (`linebreak[N]`). Fields are not listed, as in OfficeCLI.
pub(crate) fn listed_run(run: &Run) -> Option<Kind> {
    match run.kind {
        RunKind::Text => Some(Kind::Run),
        RunKind::Break => Some(Kind::LineBreak),
        _ => None,
    }
}

/// A paragraph's text: its runs, line breaks (`\n`) and field results, as
/// the leaf joins them; borrowed when one run holds it all.
pub(crate) fn paragraph_text(paragraph: &Paragraph) -> Cow<'_, str> {
    let mut texts = paragraph.runs.iter().filter(|run| !run.text.is_empty());
    match (texts.next(), texts.next()) {
        (None, _) => Cow::Borrowed(""),
        (Some(only), None) => Cow::Borrowed(only.text.as_str()),
        (Some(_), Some(_)) => Cow::Owned(paragraph.text()),
    }
}

impl super::node::Node<'_> {
    /// Flattened shape text uses LF for both types of breaks. Replay needs VT for a:br.
    pub(crate) fn replay_text(&self, flat: String) -> String {
        let super::node::Item::Tree(tree) = self.item() else {
            return flat;
        };
        let Ok(Some(body)) = tree.body() else {
            return flat;
        };
        if !body
            .paragraphs
            .iter()
            .flat_map(|p| &p.runs)
            .any(|r| r.kind == RunKind::Break)
        {
            return flat;
        }
        let mut text = String::with_capacity(flat.len());
        for (index, paragraph) in body.paragraphs.iter().enumerate() {
            if index > 0 {
                text.push('\n');
            }
            for run in &paragraph.runs {
                if run.kind == RunKind::Break {
                    text.push('\u{b}');
                } else {
                    text.push_str(&run.text);
                }
            }
        }
        text
    }
}

/// A table's row count and its first row's cell count.
pub(crate) fn table_shape(handle: &ShapeHandle) -> Result<(usize, usize)> {
    let table = TableIndex::read(handle)?;
    Ok((table.row_count()?, table.cell_count(0)?))
}

/// The text of a table cell, paragraphs separated by line feeds.
pub(crate) fn cell_text(item: &TableItem) -> Result<String> {
    match item
        .table
        .table_index()?
        .cell(item.row as usize, item.column as usize)?
    {
        Some(cell) => Ok(cell.text()?),
        None => Ok(String::new()),
    }
}

/// A table cell's text body with its local properties;
/// `None` for a missing cell or a cell without a body.
pub(crate) fn cell_body(item: &TableItem) -> Result<Option<Body>> {
    let table = item.table.table_index()?;
    match table.cell(item.row as usize, item.column as usize)? {
        Some(cell) => Ok(cell.text_body()?),
        None => Ok(None),
    }
}

/// The value of a table cell property.
pub(crate) fn cell_value(
    properties: &litchi_pptx::table::CellProperties,
    key: super::spec::CellKey,
) -> Option<Value<'static>> {
    use super::spec::CellKey;
    use litchi_drawingml::text::Anchor;
    use litchi_pptx::opened::CellFill;
    let inset = |index: usize| {
        properties.margins[index].map(|emu| Value::Length(crate::value::Length::from_emu(emu)))
    };
    match key {
        CellKey::TextDirection => {
            let direction = properties.direction?;
            Some(Value::Token(match direction {
                litchi_drawingml::text::Direction::Horizontal => "horizontal",
                litchi_drawingml::text::Direction::Vertical => "vertical90",
                litchi_drawingml::text::Direction::Vertical270 => "vertical270",
                litchi_drawingml::text::Direction::WordArtVertical => "stacked",
                _ => direction.token(),
            }))
        },
        CellKey::BorderAll => {
            let first = properties.borders[0]?;
            properties.borders[..4]
                .iter()
                .all(|b| *b == Some(first))
                .then_some(())?;
            super::borders::display(first).map(|s| Value::Text(Cow::Owned(s)))
        },
        CellKey::BorderLeft
        | CellKey::BorderRight
        | CellKey::BorderTop
        | CellKey::BorderBottom
        | CellKey::BorderDown
        | CellKey::BorderUp => super::borders::display(
            properties.borders[key as usize - CellKey::BorderLeft as usize]?,
        )
        .map(|s| Value::Text(Cow::Owned(s))),
        CellKey::Baseline => None,
        CellKey::Opacity => Value::number(f64::from(properties.opacity?) / 100_000.),
        CellKey::Bevel => Some(Value::Text(Cow::Owned(super::style::bevel_text(
            properties.bevel?,
        )))),
        CellKey::Image => properties.picture.then_some(Value::Token("true")),
        CellKey::Colspan
        | CellKey::Rowspan
        | CellKey::Hmerge
        | CellKey::Vmerge
        | CellKey::Direction
        | CellKey::Wrap
        | CellKey::LineSpacing
        | CellKey::SpaceBefore
        | CellKey::SpaceAfter => None,
        CellKey::Fill => match properties.fill? {
            CellFill::Rgb(rgb) => Some(Value::Color(Color::rgba(
                rgb.0[0],
                rgb.0[1],
                rgb.0[2],
                properties.fill_alpha.unwrap_or(255),
            ))),
            CellFill::Linear([a, b], angle) => {
                use crate::format::chart::formatting::color_name;
                Some(Value::Text(Cow::Owned(format!(
                    "linear;{};{};{angle}",
                    color_name(a).trim_start_matches('#'),
                    color_name(b).trim_start_matches('#')
                ))))
            },
            CellFill::Scheme(scheme) => Some(Value::Color(Color::scheme(scheme_of(scheme)))),
            // An explicit no-fill has no colour to report.
            _ => None,
        },
        CellKey::Valign => match properties.anchor? {
            Anchor::Top => Some(Value::Token("top")),
            Anchor::Center => Some(Value::Token("center")),
            Anchor::Bottom => Some(Value::Token("bottom")),
            Anchor::Justified | Anchor::Distributed => None,
        },
        CellKey::PaddingLeft => inset(0),
        CellKey::PaddingRight => inset(1),
        CellKey::PaddingTop => inset(2),
        CellKey::PaddingBottom => inset(3),
    }
}

/// The text of every cell of a table, row by row.
pub(crate) fn table_cells(handle: &ShapeHandle) -> Result<Vec<String>> {
    let table = TableIndex::read(handle)?;
    let mut cells = Vec::new();
    for row in 0..table.row_count()? {
        for column in 0..table.cell_count(row)? {
            if let Some(cell) = table.cell(row, column)? {
                cells.push(cell.text()?);
            }
        }
    }
    Ok(cells)
}

// ---------------------------------------------------------------------------
// Shape-level text facts
// ---------------------------------------------------------------------------

/// Display the first text run and first paragraph using the established
/// PowerPoint projection. This is independent of the wider set of fields,
/// breaks and paragraph marks targeted by a formatting write.
pub(crate) struct Facts<'a> {
    paragraphs: &'a [Paragraph],
    first: Option<&'a RunProperties>,
    mixed_size: bool,
    mixed_color: bool,
    mixed_bold: bool,
    mixed_italic: bool,
}

/// A broadcast edits every run, break and field. A paragraph without any
/// runs targets its paragraph mark, even if the edit would create that mark.
pub(super) fn character_targets(
    paragraph: &Paragraph,
) -> impl Iterator<Item = Option<&RunProperties>> {
    let mark = paragraph
        .runs
        .is_empty()
        .then_some(paragraph.end_properties.as_deref());
    paragraph
        .runs
        .iter()
        .map(|run| Some(&run.properties))
        .chain(mark)
}

pub(super) fn uniform_character<'a>(paragraphs: &'a [Paragraph], key: RunKey) -> Option<Value<'a>> {
    let mut targets = paragraphs.iter().flat_map(character_targets);
    let first = targets.next()??;
    let reported = run_value(first, key)?;
    targets
        .all(|target| target.is_some_and(|props| run_value(props, key).as_ref() == Some(&reported)))
        .then_some(reported)
}

impl<'a> Facts<'a> {
    pub(crate) fn of(body: &'a Body) -> Self {
        let mut runs = body
            .paragraphs
            .iter()
            .flat_map(|paragraph| paragraph.runs.iter())
            .filter(|run| run.is_text())
            .map(|run| &run.properties);
        let first = runs.next();
        let (mut mixed_size, mut mixed_color, mut mixed_bold, mut mixed_italic) =
            (false, false, false, false);
        if let Some(first) = first {
            for run in runs {
                mixed_size |= run.size != first.size;
                mixed_color |= run.color() != first.color();
                mixed_bold |= run.bold != first.bold;
                mixed_italic |= run.italic != first.italic;
            }
        }
        Self {
            paragraphs: &body.paragraphs,
            first,
            mixed_size,
            mixed_color,
            mixed_bold,
            mixed_italic,
        }
    }

    pub(crate) fn value(&self, key: ShapeKey, dumping: bool) -> Option<Value<'a>> {
        let paragraph = |key| {
            if dumping && self.paragraphs.len() > 1 {
                uniform_paragraph(self.paragraphs, key)
            } else {
                paragraph_properties_value(&self.paragraphs.first()?.properties, key)
            }
        };
        let character = |key| {
            let props = self
                .first
                .or_else(|| self.paragraphs.first()?.end_properties.as_deref())?;
            run_value(props, key)
        };
        match key {
            ShapeKey::List => paragraph(ParagraphKey::List),
            ShapeKey::Align => paragraph(ParagraphKey::Align),
            ShapeKey::LineSpacing => paragraph(ParagraphKey::LineSpacing),
            ShapeKey::SpaceBefore => paragraph(ParagraphKey::SpaceBefore),
            ShapeKey::SpaceAfter => paragraph(ParagraphKey::SpaceAfter),
            ShapeKey::Indent => paragraph(ParagraphKey::Indent),
            ShapeKey::MarginLeft => paragraph(ParagraphKey::MarginLeft),
            ShapeKey::MarginRight => paragraph(ParagraphKey::MarginRight),
            ShapeKey::Direction => paragraph(ParagraphKey::Direction),
            ShapeKey::Font | ShapeKey::FontLatin => character(RunKey::FontLatin),
            ShapeKey::FontEa => character(RunKey::FontEa),
            ShapeKey::FontCs => character(RunKey::FontCs),
            ShapeKey::Size if !self.mixed_size => character(RunKey::Size),
            ShapeKey::Bold if !self.mixed_bold => character(RunKey::Bold),
            ShapeKey::Italic if !self.mixed_italic => character(RunKey::Italic),
            ShapeKey::Cap => character(RunKey::Cap),
            ShapeKey::Underline => character(RunKey::Underline),
            ShapeKey::Strike => character(RunKey::Strike),
            ShapeKey::Highlight => run_value(self.first?, RunKey::Highlight),
            ShapeKey::Spacing => run_value(self.first?, RunKey::Spacing),
            ShapeKey::Color if !self.mixed_color => character(RunKey::Color),
            ShapeKey::Lang => uniform_character(self.paragraphs, RunKey::Lang),
            ShapeKey::TextFill => uniform_character(self.paragraphs, RunKey::TextFill),
            ShapeKey::TextOutline => uniform_character(self.paragraphs, RunKey::TextOutline),
            ShapeKey::TextOutlineColor => {
                uniform_character(self.paragraphs, RunKey::TextOutlineColor)
            },
            ShapeKey::TextOutlineWidth => {
                uniform_character(self.paragraphs, RunKey::TextOutlineWidth)
            },
            ShapeKey::Kern => uniform_character(self.paragraphs, RunKey::Kern),
            _ => None,
        }
    }
}

/// The value of a paragraph key.
pub(crate) fn paragraph_value(paragraph: &Paragraph, key: ParagraphKey) -> Option<Value<'_>> {
    if key == ParagraphKey::Lang {
        return run_value(paragraph.properties.default_run.as_deref()?, RunKey::Lang);
    }
    if key == ParagraphKey::Size {
        // An empty paragraph's mark size: a spacer line's height (OfficeCLI).
        if paragraph.runs.iter().any(Run::is_text) {
            return None;
        }
        return paragraph
            .end_properties
            .as_deref()
            .and_then(|end| run_value(end, RunKey::Size));
    }
    paragraph_properties_value(&paragraph.properties, key)
}

pub(super) fn paragraph_properties_value(
    properties: &ParagraphProperties,
    key: ParagraphKey,
) -> Option<Value<'static>> {
    match key {
        ParagraphKey::List => {
            use litchi_drawingml::text::body::Bullet;
            let value = match properties.bullet.as_ref()? {
                Bullet::None => "none",
                Bullet::Character(c) => match c.as_str() {
                    "•" | "●" | "○" => "bullet",
                    "-" | "–" | "—" => "dash",
                    "►" | "▶" | "▸" | "➤" => "arrow",
                    "✓" | "✔" => "check",
                    "★" | "☆" | "⭐" => "star",
                    other => other,
                },
                Bullet::AutoNumber { scheme, .. } => match scheme.token() {
                    "arabicPeriod" | "arabicParenR" | "arabicParenBoth" | "arabicPlain" => {
                        "numbered"
                    },
                    "romanLcPeriod" | "romanLcParenR" | "romanLcParenBoth" => "romanLc",
                    "romanUcPeriod" | "romanUcParenR" | "romanUcParenBoth" => "romanUc",
                    "alphaLcPeriod" | "alphaLcParenR" | "alphaLcParenBoth" => "alphaLc",
                    "alphaUcPeriod" | "alphaUcParenR" | "alphaUcParenBoth" => "alphaUc",
                    other => other,
                },
                _ => return None,
            };
            Some(Value::Text(Cow::Owned(value.to_owned())))
        },
        ParagraphKey::Align => properties.alignment.map(|alignment| {
            Value::Token(match alignment {
                Alignment::Left => "left",
                Alignment::Center => "center",
                Alignment::Right => "right",
                Alignment::Justified => "justify",
                Alignment::JustifiedLow => "justLow",
                Alignment::Distributed => "dist",
                Alignment::ThaiDistributed => "thaiDist",
            })
        }),
        ParagraphKey::Level => properties.level.map(|level| Value::Int(level.into())),
        ParagraphKey::Indent => properties.indent.map(emu),
        ParagraphKey::MarginLeft => properties.margin_left.map(emu),
        ParagraphKey::MarginRight => properties.margin_right.map(emu),
        ParagraphKey::Direction => properties
            .right_to_left
            .map(|rtl| Value::Token(if rtl { "rtl" } else { "ltr" })),
        ParagraphKey::LineSpacing => properties.line_spacing.map(|spacing| match spacing {
            Spacing::Percent(percent) => Value::Text(Cow::Owned(format!(
                "{}x",
                decimal(f64::from(percent) / 100_000.0, 5)
            ))),
            Spacing::Points(points) => Value::Text(Cow::Owned(format!(
                "{}pt",
                decimal(f64::from(points) / 100.0, 2)
            ))),
            _ => Value::Text(Cow::Borrowed("")),
        }),
        ParagraphKey::SpaceBefore => points_spacing(properties.space_before),
        ParagraphKey::SpaceAfter => points_spacing(properties.space_after),
        ParagraphKey::Tabs => {
            use litchi_drawingml::text::TabAlignment;
            let mut items = Vec::new();
            for stop in properties.tab_stops.as_ref()? {
                let pos = stop.position.as_ref()?;
                let mut text = match pos.as_emu() {
                    Some(emu) if emu % 635 == 0 && (-31680..=31680).contains(&(emu / 635)) => {
                        (emu / 635).to_string()
                    },
                    Some(emu) => format!("{emu}emu"),
                    None => pos.to_string(),
                };
                text.push_str(match stop.alignment.unwrap_or(TabAlignment::Left) {
                    TabAlignment::Left => "",
                    TabAlignment::Center => ":center",
                    TabAlignment::Right => ":right",
                    TabAlignment::Decimal => ":decimal",
                });
                items.push(text);
            }
            Some(Value::List(Cow::Owned(items)))
        },
        ParagraphKey::Size | ParagraphKey::Lang => None,
    }
}

/// OfficeCLI reads exact spacing (`a:spcPts`) only.
pub(super) fn uniform_paragraph_value(body: &Body, key: ParagraphKey) -> Option<Value<'static>> {
    uniform_paragraph(&body.paragraphs, key)
}

fn uniform_paragraph(paragraphs: &[Paragraph], key: ParagraphKey) -> Option<Value<'static>> {
    let mut paragraphs = paragraphs.iter();
    let reported = paragraph_properties_value(&paragraphs.next()?.properties, key)?;
    paragraphs
        .all(|p| paragraph_properties_value(&p.properties, key).as_ref() == Some(&reported))
        .then_some(reported)
}

fn points_spacing(spacing: Option<Spacing>) -> Option<Value<'static>> {
    match spacing? {
        Spacing::Points(points) => Some(centipoints(i64::from(points))),
        _ => None,
    }
}

/// The value of a run key.
pub(crate) fn run_value(properties: &RunProperties, key: RunKey) -> Option<Value<'_>> {
    fn font(font: Option<&litchi_drawingml::text::body::Font>) -> Option<Value<'_>> {
        font.map(|font| Value::Text(Cow::Borrowed(font.typeface.as_str())))
    }
    match key {
        RunKey::FontLatin => font(properties.latin.as_ref()),
        RunKey::FontEa => font(properties.east_asian.as_ref()),
        RunKey::FontCs => font(properties.complex_script.as_ref()),
        RunKey::Size => properties
            .size
            .map(|size| centipoints(i64::from(size.get()))),
        RunKey::Bold => properties.bold.map(Value::Bool),
        RunKey::Italic => properties.italic.map(Value::Bool),
        RunKey::Underline => properties
            .underline
            .and_then(underline_token)
            .map(Value::Token),
        RunKey::Strike => properties.strike.map(|strike| {
            Value::Token(match strike {
                Strike::None => "none",
                Strike::Single => "single",
                Strike::Double => "double",
            })
        }),
        RunKey::Spacing => properties
            .spacing
            .and_then(|spacing| Value::number(f64::from(spacing.get()) / 100.0)),
        RunKey::Baseline => properties.baseline.filter(|v| *v != 0).map(|baseline| {
            Value::Text(Cow::Owned(format!(
                "{}%",
                decimal(f64::from(baseline) / 1_000.0, 2)
            )))
        }),
        RunKey::Color => properties.color().and_then(drawing_color).map(Value::Color),
        RunKey::Highlight => properties
            .highlight
            .as_ref()
            .and_then(drawing_color)
            .map(Value::Color),
        RunKey::Cap => properties
            .caps
            .filter(|caps| *caps != litchi_drawingml::text::Caps::None)
            .map(|caps| Value::Token(caps.token())),
        RunKey::Kern => properties
            .kerning
            .map(|kerning| Value::Int(i64::from(kerning.get()))),
        RunKey::TextFill => match properties.fill.as_ref()? {
            litchi_drawingml::text::body::TextFill::None => Some(Value::Token("none")),
            litchi_drawingml::text::body::TextFill::Gradient => {
                let gradient = properties.paint.as_ref()?.gradient.as_ref()?;
                crate::format::paint::gradient_text(gradient, false)
                    .map(|text| Value::Text(Cow::Owned(text)))
            },
            _ => None,
        },
        RunKey::TextOutline | RunKey::TextOutlineColor | RunKey::TextOutlineWidth => {
            let part = match key {
                RunKey::TextOutline => OutlinePart::Whole,
                RunKey::TextOutlineColor => OutlinePart::Color,
                _ => OutlinePart::Width,
            };
            let outline = properties.paint.as_ref()?.outline.as_ref()?;
            outline_text(outline, part).map(|text| Value::Text(Cow::Owned(text)))
        },
        // Resolved through the slide's relationships by the node layer.
        RunKey::Link | RunKey::Tooltip => None,
        RunKey::Lang => properties
            .language
            .as_deref()
            .map(|language| Value::Text(Cow::Borrowed(language))),
    }
}

/// OfficeCLI's underline names: `single` and `double` for `sng` and `dbl`,
/// the token as written for the others; no value for `none`.
fn underline_token(underline: Underline) -> Option<&'static str> {
    Some(match underline {
        Underline::None => return None,
        Underline::Words => "words",
        Underline::Single => "single",
        Underline::Double => "double",
        Underline::Heavy => "heavy",
        Underline::Dotted => "dotted",
        Underline::DottedHeavy => "dottedHeavy",
        Underline::Dash => "dash",
        Underline::DashHeavy => "dashHeavy",
        Underline::DashLong => "dashLong",
        Underline::DashLongHeavy => "dashLongHeavy",
        Underline::DotDash => "dotDash",
        Underline::DotDashHeavy => "dotDashHeavy",
        Underline::DotDotDash => "dotDotDash",
        Underline::DotDotDashHeavy => "dotDotDashHeavy",
        Underline::Wavy => "wavy",
        Underline::WavyHeavy => "wavyHeavy",
        Underline::WavyDouble => "wavyDbl",
    })
}

fn emu(value: i32) -> Value<'static> {
    Value::Length(crate::value::Length::from_emu(i64::from(value)))
}

/// A length of hundredths of a point (127 EMU each).
fn centipoints(value: i64) -> Value<'static> {
    Value::Length(crate::value::Length::from_emu(value.saturating_mul(127)))
}

pub(crate) use super::super::presentation_values::decimal;

// ---------------------------------------------------------------------------
// Colours
// ---------------------------------------------------------------------------

/// A DrawingML colour as the node view writes it: `#RRGGBB` (with alpha,
/// `#RRGGBBAA`), a scheme name, a system or preset colour, each with the
/// transforms OfficeCLI encodes (`accent1+lumMod75`). Colours OfficeCLI does
/// not print (scRGB, HSL, unknown extensions) have no value.
pub(crate) fn drawing_color(value: &drawing::Value) -> Option<Color> {
    match value {
        drawing::Value::Rgb(rgb) => Some(Color::rgb(rgb.red(), rgb.green(), rgb.blue())),
        drawing::Value::Scheme(scheme) => Some(Color::scheme(scheme_of(*scheme))),
        drawing::Value::System(system) => System::from_token(system.token()).map(Color::system),
        drawing::Value::Preset(preset) => {
            Rgba::preset(preset.token()).map(|rgba| Color::new(crate::value::Base::Rgb(rgba)))
        },
        drawing::Value::Transformed(transformed) => {
            let mut color = match transformed.base() {
                DrawingBase::Rgb(rgb) => Color::rgb(rgb.red(), rgb.green(), rgb.blue()),
                DrawingBase::Scheme(scheme) => Color::scheme(scheme_of(*scheme)),
                DrawingBase::System(system) => Color::system(System::from_token(system.token())?),
                DrawingBase::Preset(preset) => {
                    Color::new(crate::value::Base::Rgb(Rgba::preset(preset.token())?))
                },
                _ => return None,
            };
            for transform in transformed.transforms() {
                let (kind, value) = match *transform {
                    DrawingTransform::LumMod(value) => (TransformKind::LumMod, value.value()),
                    DrawingTransform::LumOff(value) => (TransformKind::LumOff, value.value()),
                    DrawingTransform::SatMod(value) => (TransformKind::SatMod, value.value()),
                    DrawingTransform::SatOff(value) => (TransformKind::SatOff, value.value()),
                    DrawingTransform::HueMod(value) => {
                        (TransformKind::HueMod, i32::try_from(value.value()).ok()?)
                    },
                    DrawingTransform::HueOff(value) => (TransformKind::HueOff, value.value()),
                    DrawingTransform::Shade(value) => {
                        (TransformKind::Shade, i32::try_from(value.value()).ok()?)
                    },
                    DrawingTransform::Tint(value) => {
                        (TransformKind::Tint, i32::try_from(value.value()).ok()?)
                    },
                    DrawingTransform::Alpha(value) => {
                        let alpha = i32::try_from(value.value()).ok()?;
                        // OfficeCLI writes an RGB colour's alpha as `#RRGGBBAA`.
                        if let crate::value::Base::Rgb(rgba) = color.base() {
                            if color.transforms().is_empty() {
                                let channel = (f64::from(alpha) * 255.0 / 100_000.0).round();
                                let channel = channel.clamp(0.0, 255.0) as u8;
                                color =
                                    Color::new(crate::value::Base::Rgb(rgba.with_alpha(channel)));
                                continue;
                            }
                        }
                        (TransformKind::Alpha, alpha)
                    },
                    // OfficeCLI encodes only the transforms above.
                    _ => continue,
                };
                if let Some(transform) = Transform::new(kind, value) {
                    color = color.with_transform(transform)?;
                }
            }
            Some(color)
        },
        _ => None,
    }
}

fn scheme_of(scheme: drawing::Scheme) -> Scheme {
    match scheme {
        drawing::Scheme::Background => Scheme::Background1,
        drawing::Scheme::Text => Scheme::Text1,
        drawing::Scheme::Background2 => Scheme::Background2,
        drawing::Scheme::Text2 => Scheme::Text2,
        drawing::Scheme::Accent1 => Scheme::Accent1,
        drawing::Scheme::Accent2 => Scheme::Accent2,
        drawing::Scheme::Accent3 => Scheme::Accent3,
        drawing::Scheme::Accent4 => Scheme::Accent4,
        drawing::Scheme::Accent5 => Scheme::Accent5,
        drawing::Scheme::Accent6 => Scheme::Accent6,
        drawing::Scheme::Hyperlink => Scheme::Hyperlink,
        drawing::Scheme::FollowedHyperlink => Scheme::FollowedHyperlink,
        drawing::Scheme::Dark1 => Scheme::Dark1,
        drawing::Scheme::Light1 => Scheme::Light1,
        drawing::Scheme::Dark2 => Scheme::Dark2,
        drawing::Scheme::Light2 => Scheme::Light2,
        drawing::Scheme::Placeholder => Scheme::Placeholder,
    }
}

#[cfg(test)]
mod tests {
    use super::decimal;

    #[test]
    fn decimals_print_like_dotnet() {
        assert_eq!(decimal(1.5, 5), "1.5");
        assert_eq!(decimal(1.0, 5), "1");
        assert_eq!(decimal(0.001, 5), "0.001");
        assert_eq!(decimal(33.0, 2), "33");
        assert_eq!(decimal(-25.5, 2), "-25.5");
        assert_eq!(decimal(-0.0001, 2), "0");
    }
}
