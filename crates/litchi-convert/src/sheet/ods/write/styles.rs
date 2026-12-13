//! Automatic styles shared by cells, rich text runs and sheet dimensions.

use std::collections::{BTreeSet, HashMap};
use std::fmt::Write as _;

use crate::shared::odf::{
    names::{AutoStyles, Names},
    units::twips_to_pt,
    xml::escaped,
};
use crate::sheet::{model::*, numfmt};
use crate::{Category, Location, Reason, Result, report::Recorder};

use super::numfmt::{Kind, export_style};

pub(super) struct Styles {
    pub xml: String,
    pub data: String,
    cells: HashMap<u32, (String, Kind)>,
    fonts: HashMap<u32, String>,
}

impl Styles {
    pub(super) fn new(book: &Workbook, rec: &mut Recorder<'_>) -> Result<Self> {
        let mut used = BTreeSet::from([0]);
        let mut heights = BTreeSet::new();
        let mut widths = BTreeSet::new();
        // A sheet may store millions of blanks cycling through the same
        // few column formats. Insert each recently seen XF only once. Zero
        // is already in the ordered set, and collisions just evict a hint.
        let mut recent = [0u32; 64];
        for sheet in &book.sheets {
            for cell in &sheet.cells {
                let slot = cell.xf as usize % recent.len();
                if recent[slot] != cell.xf {
                    used.insert(cell.xf);
                    recent[slot] = cell.xf;
                }
            }
            used.extend(sheet.columns.iter().filter_map(|col| col.xf));
            used.extend(sheet.rows.values().filter_map(|row| row.xf));
            heights.extend(sheet.default_row_height);
            heights.extend(sheet.rows.values().filter_map(|row| row.height));
            widths.extend(sheet.default_column_width.map(width_twips));
            widths.extend(
                sheet
                    .columns
                    .iter()
                    .filter_map(|col| col.width.map(width_twips)),
            );
        }
        let mut names = Names::new();
        let mut cell_styles = AutoStyles::new("ce");
        let mut text_styles = AutoStyles::new("T");
        let mut formats: HashMap<String, (String, Kind)> = HashMap::new();
        let mut result = Self {
            xml: String::new(),
            data: String::new(),
            fonts: HashMap::new(),
            cells: HashMap::new(),
        };
        for id in used {
            let Some(xf) = book.styles.cell_xfs.get(id as usize) else {
                rec.degraded(
                    Category::CellStyles,
                    Location::Document,
                    Reason::UnreadableSource,
                )?;
                continue;
            };
            let mut data = String::new();
            let mut kind = Kind::Number;
            if xf.number_format != 0 {
                if let Some(code) = book.styles.number_format_code(xf.number_format) {
                    if !code.eq_ignore_ascii_case("general") {
                        let entry = match formats.entry(code) {
                            std::collections::hash_map::Entry::Occupied(e) => e.into_mut(),
                            std::collections::hash_map::Entry::Vacant(e) => {
                                let name = names.automatic("N");
                                let (kind, approximate) = export_style(
                                    e.key(),
                                    &name,
                                    &mut result.data,
                                    super::super::extended_export(rec),
                                );
                                if approximate {
                                    rec.degraded(
                                        Category::NumberFormats,
                                        Location::Document,
                                        Reason::Approximated,
                                    )?;
                                } else {
                                    rec.converted(Category::NumberFormats, 1);
                                }
                                e.insert((name, kind))
                            },
                        };
                        data = format!(r#" style:data-style-name="{}""#, entry.0);
                        kind = entry.1;
                    }
                } else {
                    rec.dropped(
                        Category::NumberFormats,
                        Location::Document,
                        Reason::NotYetSupported,
                    )?;
                }
            }
            let (properties, approximate) = cell_properties(book, xf);
            if approximate {
                rec.degraded(
                    Category::CellStyles,
                    Location::Document,
                    Reason::Approximated,
                )?;
            }
            let key = (data, properties);
            let name = cell_styles.name(&key, &mut names).to_owned();
            result.cells.insert(id, (name, kind));
        }
        for ((data, properties), name) in cell_styles.iter() {
            let _ = write!(
                result.xml,
                r#"<style:style style:name="{name}" style:family="table-cell"{data}>{properties}</style:style>"#
            );
        }
        rec.converted(Category::CellStyles, cell_styles.len() as u64);
        for string in &book.strings {
            for run in &string.runs {
                if let Some(font) = book.styles.fonts.get(run.font as usize) {
                    result.fonts.entry(run.font).or_insert_with(|| {
                        text_styles
                            .name(&text_properties(book, font), &mut names)
                            .to_owned()
                    });
                }
            }
        }
        for (props, name) in text_styles.iter() {
            let _ = write!(
                result.xml,
                r#"<style:style style:name="{name}" style:family="text">{props}</style:style>"#
            );
        }
        for height in heights.into_iter().filter(|h| *h != 0) {
            let _ = write!(
                result.xml,
                r#"<style:style style:name="ro{height}" style:family="table-row"><style:table-row-properties style:row-height="{}"/></style:style>"#,
                twips_to_pt(i64::from(height))
            );
        }
        for width in widths.into_iter().filter(|w| *w != 0) {
            let _ = write!(
                result.xml,
                r#"<style:style style:name="co{width}" style:family="table-column"><style:table-column-properties style:column-width="{}"/></style:style>"#,
                twips_to_pt(i64::from(width))
            );
        }
        if book
            .sheets
            .iter()
            .any(|s| s.visibility != Visibility::Visible)
        {
            result.xml.push_str(r#"<style:style style:name="hidden" style:family="table"><style:table-properties table:display="false"/></style:style>"#);
        }
        Ok(result)
    }

    pub(super) fn cell(&self, id: u32) -> (&str, Kind) {
        self.cells
            .get(&id)
            .map_or(("", Kind::Number), |(name, kind)| (name, *kind))
    }

    pub(super) fn font(&self, id: u32) -> Option<&str> {
        self.fonts.get(&id).map(String::as_str)
    }
}

/// Excel column widths use the default font's maximum digit width. At 96
/// dpi the standard 11-point Calibri digit is seven pixels (ECMA-376 §18.3.1.13).
pub(super) fn width_twips(width: f64) -> u32 {
    ((width * 7.0 + 0.5).floor() * 15.0) as u32
}

fn color(book: &Workbook, c: Color) -> Option<String> {
    let rgb = match c {
        Color::Auto => return None,
        Color::Rgb(rgb) => rgb,
        Color::Indexed(i) => usize::from(i)
            .checked_sub(8)
            .and_then(|n| book.palette.as_ref()?.get(n))
            .copied()
            .or_else(|| numfmt::default_color(usize::from(i)))?,
        Color::Theme { slot, tint } => {
            let i = usize::from(slot);
            let base = book
                .theme_colors
                .as_ref()
                .and_then(|v| v.get(i))
                .copied()
                .or_else(|| {
                    numfmt::DEFAULT_THEME
                        .get(i)
                        .map(|&(r, g, b)| litchi_core::RGBColor::new(r, g, b))
                })?;
            numfmt::apply_tint(base, tint)
        },
    };
    Some(litchi_odf_common::value::format_color(rgb))
}

fn text_properties(book: &Workbook, font: &Font) -> String {
    let mut s = format!(
        r#"<style:text-properties fo:font-family="{}" fo:font-size="{}""#,
        escaped(&font.name),
        twips_to_pt(i64::from(font.height))
    );
    if font.bold {
        s.push_str(r#" fo:font-weight="bold""#);
    }
    if font.italic {
        s.push_str(r#" fo:font-style="italic""#);
    }
    if font.strike {
        s.push_str(r#" style:text-line-through-style="solid""#);
    }
    if font.outline {
        s.push_str(r#" style:text-outline="true""#);
    }
    if font.shadow {
        s.push_str(r#" fo:text-shadow="1pt 1pt""#);
    }
    if font.underline != Underline::None {
        let kind = if matches!(
            font.underline,
            Underline::Double | Underline::DoubleAccounting
        ) {
            "double"
        } else {
            "single"
        };
        let _ = write!(
            s,
            r#" style:text-underline-style="solid" style:text-underline-type="{kind}""#
        );
    }
    match font.script {
        Script::Superscript => s.push_str(r#" style:text-position="super 58%""#),
        Script::Subscript => s.push_str(r#" style:text-position="sub 58%""#),
        Script::Baseline => {},
    }
    if let Some(c) = color(book, font.color) {
        let _ = write!(s, r#" fo:color="{c}""#);
    }
    s.push_str("/>");
    s
}

fn border(out: &mut String, attr: &str, line: Line, book: &Workbook) {
    use LineStyle::*;
    let (points, dashes) = match line.style {
        None => return,
        Thin => (0.75, "solid"),
        Medium => (1.5, "solid"),
        Thick => (2.25, "solid"),
        Hair => (0.25, "solid"),
        Double => (2.25, "double"),
        Dotted => (0.75, "dotted"),
        Dashed => (0.75, "dashed"),
        MediumDashed => (1.5, "dashed"),
        DashDot | MediumDashDot | SlantDashDot => {
            (if line.style == DashDot { 0.75 } else { 1.5 }, "dash-dot")
        },
        DashDotDot | MediumDashDotDot => (
            if line.style == DashDotDot { 0.75 } else { 1.5 },
            "dash-dot-dot",
        ),
    };
    let c = color(book, line.color);
    let _ = write!(
        out,
        r#" {attr}="{points}pt {dashes} {}""#,
        c.as_deref().unwrap_or("#000000")
    );
}

fn cell_properties(book: &Workbook, xf: &Xf) -> (String, bool) {
    let a = xf.alignment;
    let mut approximate = xf.quote_prefix;
    let mut s = String::from("<style:table-cell-properties");
    if let Some(fill) = book.styles.fills.get(xf.fill as usize) {
        approximate |= fill.gradient || !matches!(fill.pattern, Pattern::Solid | Pattern::None);
        if fill.pattern != Pattern::None
            && let Some(c) = color(book, fill.foreground).or_else(|| color(book, fill.background))
        {
            let _ = write!(s, r#" fo:background-color="{c}""#);
        }
    }
    if let Some(b) = book.styles.borders.get(xf.border as usize) {
        for (attr, line) in [
            ("fo:border-left", b.left),
            ("fo:border-right", b.right),
            ("fo:border-top", b.top),
            ("fo:border-bottom", b.bottom),
        ] {
            border(&mut s, attr, line, book);
        }
        if b.diagonal_up {
            border(&mut s, "style:diagonal-bl-tr", b.diagonal, book);
        }
        if b.diagonal_down {
            border(&mut s, "style:diagonal-tl-br", b.diagonal, book);
        }
    }
    if a.wrap {
        s.push_str(r#" fo:wrap-option="wrap""#);
    }
    if a.shrink {
        s.push_str(r#" style:shrink-to-fit="true""#);
    }
    if a.rotation == 255 {
        s.push_str(r#" style:direction="ttb""#);
    } else if a.rotation != 0 {
        let degrees = if a.rotation <= 90 {
            u16::from(a.rotation)
        } else {
            450 - u16::from(a.rotation)
        };
        let _ = write!(s, r#" style:rotation-angle="{degrees}""#);
    }
    let vertical = match a.vertical {
        VAlign::Top => "top",
        VAlign::Center => "middle",
        VAlign::Bottom => "bottom",
        _ => {
            approximate = true;
            "middle"
        },
    };
    let protection = match (xf.locked, xf.hidden) {
        (true, true) => "protected formula-hidden",
        (false, true) => "formula-hidden",
        (true, false) => "protected",
        (false, false) => "none",
    };
    let _ = write!(
        s,
        r#" style:vertical-align="{vertical}" style:cell-protect="{protection}"/>"#
    );
    let h = match a.horizontal {
        HAlign::Left => Some("start"),
        HAlign::Right => Some("end"),
        HAlign::Center => Some("center"),
        HAlign::Justify => Some("justify"),
        HAlign::General => None,
        HAlign::CenterContinuous => {
            approximate = true;
            Some("center")
        },
        HAlign::Distributed => {
            approximate = true;
            Some("justify")
        },
        HAlign::Fill => {
            approximate = true;
            None
        },
    };
    if h.is_some() || a.indent != 0 || a.reading_order != 0 {
        s.push_str("<style:paragraph-properties");
        if let Some(h) = h {
            let _ = write!(s, r#" fo:text-align="{h}""#);
        }
        if a.indent != 0 {
            let _ = write!(s, r#" fo:margin-left="{}pt""#, u16::from(a.indent) * 10);
            approximate = true;
        }
        if a.reading_order != 0 {
            let _ = write!(
                s,
                r#" style:writing-mode="{}""#,
                if a.reading_order == 2 {
                    "rl-tb"
                } else {
                    "lr-tb"
                }
            );
        }
        s.push_str("/>");
    }
    if let Some(font) = book.styles.fonts.get(xf.font as usize) {
        approximate |= matches!(
            font.underline,
            Underline::SingleAccounting | Underline::DoubleAccounting
        );
        s.push_str(&text_properties(book, font));
    }
    (s, approximate)
}
