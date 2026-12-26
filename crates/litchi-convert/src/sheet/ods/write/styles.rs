//! Automatic styles shared by cells, rich text runs and sheet dimensions.

use std::collections::{BTreeSet, HashMap, HashSet};
use std::fmt::Write as _;

use crate::shared::odf::{
    names::{AutoStyles, Names},
    units::twips_to_pt,
    xml::escaped,
};
use crate::sheet::{model::*, numfmt};
use crate::{Category, Location, Reason, Result, report::Recorder};

use super::numfmt::{Kind, data_style};

pub(super) struct Styles {
    pub xml: String,
    pub faces: String,
    pub data: String,
    cells: HashMap<u32, (String, Kind)>,
    fonts: HashMap<u32, String>,
}

impl Styles {
    pub(super) fn new(book: &Workbook, rec: &mut Recorder<'_>) -> Result<Self> {
        let mut used = BTreeSet::from([0]);
        let mut heights = BTreeSet::new();
        let mut widths = BTreeSet::new();
        for sheet in &book.sheets {
            used.extend(sheet.cells.iter().map(|cell| cell.xf));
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
            faces: String::new(),
            data: String::new(),
            fonts: HashMap::new(),
            cells: HashMap::new(),
        };
        let mut faces = HashSet::new();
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
                                let (kind, approximate) =
                                    data_style(e.key(), &name, &mut result.data);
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
            if let Some(font) = book.styles.fonts.get(xf.font as usize) {
                face(&mut result.faces, &mut faces, font);
            }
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
                        face(&mut result.faces, &mut faces, font);
                        text_styles
                            .name(&text_properties(book, font, true), &mut names)
                            .to_owned()
                    });
                }
            }
        }
        if !result.faces.is_empty() {
            result.faces.push_str("</office:font-face-decls>");
        }
        for (props, name) in text_styles.iter() {
            let _ = write!(
                result.xml,
                r#"<style:style style:name="{name}" style:family="text">{props}</style:style>"#
            );
        }
        // Excel hides a row only if the row has a style.
        if book.sheets.iter().any(|sheet| {
            sheet.default_row_height == Some(0)
                || sheet
                    .rows
                    .values()
                    .any(|row| row.height == Some(0) || (row.hidden && row.height.is_none()))
        }) {
            result.xml.push_str(
                r#"<style:style style:name="ro0" style:family="table-row"><style:table-row-properties/></style:style>"#,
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

/// Declare the typeface of a font once.
fn face(out: &mut String, known: &mut HashSet<String>, font: &Font) {
    if font.name.is_empty() || known.contains(&font.name) {
        return;
    }
    known.insert(font.name.clone());
    if out.is_empty() {
        out.push_str("<office:font-face-decls>");
    }
    let name = escaped(&font.name);
    let _ = write!(
        out,
        r#"<style:font-face style:name="{name}" svg:font-family="{name}"/>"#
    );
}

#[inline(never)]
fn text_properties(book: &Workbook, font: &Font, run: bool) -> String {
    let family = escaped(&font.name);
    let size = twips_to_pt(i64::from(font.height));
    let mut s = String::from("<style:text-properties");
    // Calc resolves span typefaces through content.xml's face declarations,
    // and Excel reads no other name of a typeface.
    use litchi_ods::advanced::sheet_features::runs::Property as P;
    for (key, value) in [
        (P::Family, Some(family.as_str())),
        (P::FontName, (!family.is_empty()).then_some(family.as_str())),
        (P::Size, Some(size.as_str())),
        (P::Weight, font.bold.then_some("bold")),
        (P::Slant, font.italic.then_some("italic")),
    ] {
        if let Some(value) = value {
            let names = key.names();
            for name in if run && key != P::Family {
                names
            } else {
                &names[..1]
            } {
                let _ = write!(s, r#" {name}="{value}""#);
            }
        }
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
        s.push_str(&text_properties(book, font, false));
    }
    (s, approximate)
}

#[cfg(test)]
#[test]
fn rich_fonts_share_a_face_and_apply_to_all_scripts() {
    let mut book = Workbook::default();
    for bold in [false, true] {
        let font = book.styles.fonts.len() as u32;
        book.styles.fonts.push(Font {
            name: "A & B".into(),
            height: 400,
            bold,
            italic: true,
            ..Font::default()
        });
        book.strings.push(RichText {
            text: "Latin東京سلام".into(),
            runs: vec![Run { start: 0, font }],
            phonetic: None,
        });
    }
    let styles = Styles::new(&book, &mut Recorder::new(&crate::Options::new())).unwrap();
    let face = r#"<style:font-face style:name="A &amp; B""#;
    assert_eq!(styles.faces.matches(face).count(), 1);
    assert!(styles.faces.contains(r#"svg:font-family="A &amp; B""#));
    assert!(styles.xml.contains(r#"style:font-name="A &amp; B""#));
    for script in ["asian", "complex"] {
        for (key, value) in [
            ("name", "A &amp; B"),
            ("weight", "bold"),
            ("style", "italic"),
            ("size", "20pt"),
        ] {
            assert!(
                styles
                    .xml
                    .contains(&format!(r#"style:font-{key}-{script}="{value}""#))
            );
        }
    }
}

#[cfg(test)]
#[test]
fn excel_finds_the_font_of_a_cell_and_the_style_of_a_hidden_row() {
    let mut book = Workbook::default();
    book.styles.fonts.push(Font {
        name: "Georgia".into(),
        ..Font::default()
    });
    book.styles.cell_xfs.push(Xf {
        font: book.styles.fonts.len() as u32 - 1,
        ..Xf::default()
    });
    let mut sheet = Sheet::default();
    sheet.columns.push(ColumnInfo {
        xf: Some(book.styles.cell_xfs.len() as u32 - 1),
        first: 0,
        last: 0,
        width: None,
        hidden: false,
        outline: 0,
        collapsed: false,
    });
    book.sheets.push(sheet);
    let new =
        |book: &Workbook| Styles::new(book, &mut Recorder::new(&crate::Options::new())).unwrap();
    let styles = new(&book);
    assert!(styles.faces.contains(r#"style:name="Georgia""#));
    assert!(styles.xml.contains(r#"style:font-name="Georgia""#));
    assert!(!styles.xml.contains("ro0"));
    let hidden = RowInfo {
        hidden: true,
        ..RowInfo::default()
    };
    book.sheets[0].rows.insert(3, hidden);
    assert!(new(&book).xml.contains(r#"style:name="ro0""#));
}
