//! ODF table-cell styles and number styles as Excel format records.

use super::super::formula;
use crate::shared::odf::read::Node;
use crate::shared::odf::{
    read::{Styles as OdfStyles, child},
    units::parse_length,
};
use crate::sheet::model::*;
use crate::{Category, FileFormat, Location, Reason, Result, report::Recorder};
use litchi_odf_common::namespace::*;
use std::collections::{HashMap, HashSet};

pub(super) struct Formats<'a> {
    pub(super) styles: OdfStyles<'a>,
    resolved: HashMap<String, Vec<(u16, u32)>>,
    named_xfs: HashMap<String, u32>,
    fallback_formats: HashMap<(u32, u16), u32>,
    scientific: HashMap<u16, u8>,
    locked_columns: HashMap<u32, u32>,
    clock: Option<u16>,
    timestamp: Option<u16>,
    audited: HashSet<Node<'a, 'a>>,
}

impl<'a> Formats<'a> {
    pub(super) fn new(styles: OdfStyles<'a>) -> Self {
        Self {
            styles,
            resolved: HashMap::new(),
            named_xfs: HashMap::new(),
            fallback_formats: HashMap::new(),
            scientific: HashMap::new(),
            locked_columns: HashMap::new(),
            clock: None,
            timestamp: None,
            audited: HashSet::new(),
        }
    }
    /// Excel's implicit columns can be narrower than Calc's. Size only
    /// columns which actually display a scientific number and which have
    /// no explicit width. Split repeated bands without widening their peers.
    pub(super) fn fit_exponents(&self, sheet: &mut Sheet, styles: &Styles) {
        if self.scientific.is_empty() {
            return;
        }
        let mut widths = Vec::<u8>::new();
        for c in &sheet.cells {
            if !matches!(c.value, Value::Number(_)) {
                continue;
            }
            let format = styles.cell_xfs[c.xf as usize].number_format;
            if let Some(&width) = self.scientific.get(&format) {
                let col = c.column as usize;
                if widths.len() <= col {
                    widths.resize(col + 1, 0);
                }
                widths[col] = widths[col].max(width);
            }
        }
        if widths.is_empty() {
            return;
        }
        for mut band in std::mem::take(&mut sheet.columns) {
            if band.width.is_none() {
                while let Some(&width) = widths.get(band.first as usize) {
                    let mut last = band.first;
                    while last < band.last && widths.get(last as usize + 1) == Some(&width) {
                        last += 1
                    }
                    sheet.columns.push(ColumnInfo {
                        last,
                        width: (width > 0).then_some(f64::from(width)),
                        ..band
                    });
                    band.first = last + 1;
                    if band.first > band.last {
                        break;
                    }
                }
            }
            if band.first <= band.last {
                sheet.columns.push(band);
            }
        }
    }

    /// Check only properties effective on a style actually used by an exported cell or span.
    fn audit_style(
        &mut self,
        family: &str,
        name: &str,
        loc: Location,
        rec: &mut Recorder<'_>,
    ) -> Result<()> {
        let root = self
            .styles
            .get(family, name)
            .or_else(|| self.styles.get(family, ""));
        if !root.is_some_and(|n| self.audited.insert(n)) {
            return Ok(());
        }
        let typography = |ns, key| {
            self.styles
                .property(family, name, "text-properties", ns, key)
        };
        if typography(FONS, "font-weight")
            .is_some_and(|v| !matches!(v, "normal" | "bold" | "400" | "700"))
            || typography(FONS, "font-style").is_some_and(|v| !matches!(v, "normal" | "italic"))
            || typography(STYLENS, "text-underline-style")
                .is_some_and(|v| !matches!(v, "solid" | "none"))
            || typography(STYLENS, "text-line-through-style")
                .is_some_and(|v| !matches!(v, "solid" | "none"))
        {
            rec.degraded(Category::CharacterFormatting, loc, Reason::Approximated)?;
        }
        if [
            "border",
            "border-left",
            "border-right",
            "border-top",
            "border-bottom",
        ]
        .iter()
        .any(|key| {
            self.styles
                .property(family, name, "table-cell-properties", FONS, key)
                .is_some_and(|v| {
                    v != "none"
                        && (v
                            .split_whitespace()
                            .next()
                            .and_then(parse_length)
                            .and_then(|l| l.twips())
                            .is_some_and(|v| v.value > 50)
                            || !matches!(
                                v.split_whitespace().nth(1),
                                Some("solid" | "double" | "dashed" | "dotted" | "none")
                            ))
                })
        }) {
            rec.degraded(Category::CellStyles, loc, Reason::Approximated)?;
        }
        // Remaining properties are checked against their actual consumption
        // after all sheets have resolved the style.
        Ok(())
    }

    pub(super) fn named_styles(
        &mut self,
        docs: impl Iterator<Item = &'a crate::shared::odf::read::Document<'a>>,
        book: &mut Workbook,
        target: FileFormat,
        rec: &mut Recorder<'_>,
    ) -> Result<()> {
        let mut images = Vec::new();
        let mut display_names = book
            .styles
            .cell_styles
            .iter()
            .map(|s| s.name.to_lowercase())
            .collect::<HashSet<_>>();
        for doc in docs {
            let Some(common) = child(doc.root(), OFFICENS, "styles") else {
                continue;
            };
            for n in common.children().filter(|n| {
                n.has_tag_name((STYLENS, "style"))
                    && n.attribute((STYLENS, "family")) == Some("table-cell")
            }) {
                let Some(name) = n.copied((STYLENS, "name")) else {
                    continue;
                };
                let display = n.copied((STYLENS, "display-name")).unwrap_or(name);
                if name == "Default" && display == "Default" {
                    // Calc writes explicit Default cells across the unused grid.
                    // They have the same identity as an unstyled cell.
                    self.named_xfs.insert(name.to_owned(), 0);
                    let mut normal = book.styles.cell_xfs[0].clone();
                    normal.parent = None;
                    book.styles.style_xfs[0] = normal;
                    continue;
                }
                if self.styles.get("table-cell", name) != Some(n) {
                    rec.degraded(
                        Category::CellStyles,
                        Location::Document,
                        Reason::NotRepresentable,
                    )?;
                    continue;
                }
                if target == FileFormat::Xlsb && n.attribute((STYLENS, "data-style-name")).is_none()
                {
                    rec.dropped(
                        Category::CellStyles,
                        Location::Document,
                        Reason::NotYetSupported,
                    )?;
                    continue;
                }
                if !display_names.insert(display.to_lowercase())
                    || self.named_xfs.contains_key(name)
                {
                    rec.degraded(
                        Category::CellStyles,
                        Location::Document,
                        Reason::NotRepresentable,
                    )?;
                    continue;
                }
                let idx = book.styles.style_xfs.len() as u32;
                book.styles.style_xfs.push(Xf::default());
                book.styles.cell_styles.push(CellStyle {
                    name: display.to_owned(),
                    xf: idx,
                    builtin: None,
                    hidden: false,
                });
                self.named_xfs.insert(name.to_owned(), idx);
                self.resolved.remove(name);
                images.push((name, idx));
            }
        }
        for (name, idx) in images {
            let mut style = self.build_xf(name, 0, book, Location::Document, rec)?;
            style.parent = None;
            book.styles.style_xfs[idx as usize] = style;
        }
        Ok(())
    }
    pub(super) fn set_default(
        &mut self,
        book: &mut Workbook,
        rec: &mut Recorder<'_>,
    ) -> Result<()> {
        let name = if self.styles.get("table-cell", "Default").is_some() {
            "Default"
        } else {
            ""
        };
        let id = self.xf(name, 0, book, Location::Document, rec)? as usize;
        book.styles.cell_xfs[0] = book.styles.cell_xfs[id].clone();
        self.resolved.insert(name.to_owned(), vec![(0, 0)]);
        Ok(())
    }
    pub(super) fn xf(
        &mut self,
        name: &str,
        fallback: u16,
        book: &mut Workbook,
        loc: Location,
        rec: &mut Recorder<'_>,
    ) -> Result<u32> {
        if let Some(&(_, xf)) = self
            .resolved
            .get(name)
            .and_then(|ids| ids.iter().find(|(f, _)| *f == fallback))
        {
            return Ok(xf);
        }
        let xf = if let Some(&id) = self.named_xfs.get(name) {
            let mut xf = book.styles.style_xfs[id as usize].clone();
            xf.parent = Some(id);
            if fallback != 0
                && xf.number_format == 0
                && self
                    .styles
                    .property("table-cell", name, "", STYLENS, "data-style-name")
                    .is_none()
            {
                xf.number_format = fallback;
            }
            xf
        } else {
            self.build_xf(name, fallback, book, loc, rec)?
        };
        let xf = intern(&mut book.styles.cell_xfs, xf);
        self.resolved
            .entry(name.to_owned())
            .or_default()
            .push((fallback, xf));
        Ok(xf)
    }

    fn build_xf(
        &mut self,
        name: &str,
        fallback: u16,
        book: &mut Workbook,
        loc: Location,
        rec: &mut Recorder<'_>,
    ) -> Result<Xf> {
        if !name.is_empty() && self.styles.get("table-cell", name).is_none() {
            rec.dropped(Category::CellStyles, loc, Reason::UnreadableSource)?;
        }
        self.audit_style("table-cell", name, loc, rec)?;
        // Parent maps need their own precedence and base address.
        let mut ancestor = self.styles.get("table-cell", name);
        for _ in 0..64 {
            let Some(parent) = ancestor.and_then(|n| n.attribute((STYLENS, "parent-style-name")))
            else {
                break;
            };
            if self.conditional_style(parent).is_some() {
                rec.degraded(
                    Category::ConditionalFormatting,
                    loc,
                    Reason::NotRepresentable,
                )?;
                break;
            }
            ancestor = self.styles.get("table-cell", parent);
        }
        let prop = |el, ns, key| self.styles.property("table-cell", name, el, ns, key);
        let cell = |ns, k| prop("table-cell-properties", ns, k);
        let font = self.font("table-cell", name, book.styles.fonts[0].clone());
        let mut xf = Xf {
            font: intern(&mut book.styles.fonts, font),
            ..Default::default()
        };
        if let Some(rgb) = cell(FONS, "background-color").and_then(color) {
            xf.fill = intern(
                &mut book.styles.fills,
                Fill {
                    pattern: Pattern::Solid,
                    foreground: rgb,
                    ..Default::default()
                },
            );
        }
        let border = |edge| {
            cell(FONS, edge)
                .or_else(|| cell(FONS, "border"))
                .map_or_else(Line::default, |s| {
                    let mut p = s.split_whitespace();
                    let width = p
                        .next()
                        .and_then(parse_length)
                        .and_then(|l| l.twips())
                        .map_or(0, |v| v.value);
                    let style = match p.next() {
                        Some("double" | "groove" | "ridge") => LineStyle::Double,
                        Some("dashed") => LineStyle::Dashed,
                        Some("dotted") => LineStyle::Dotted,
                        Some("solid") if width > 40 => LineStyle::Thick,
                        Some("solid") if width > 18 => LineStyle::Medium,
                        Some("solid") => LineStyle::Thin,
                        _ => LineStyle::None,
                    };
                    Line {
                        style,
                        color: p.next().and_then(color).unwrap_or_default(),
                    }
                })
        };
        if !self.named_xfs.is_empty() {
            let mut parent = Some(name);
            for _ in 0..64 {
                let Some(current) = parent else { break };
                if let Some(&idx) = self.named_xfs.get(current) {
                    xf.parent = Some(idx);
                    break;
                }
                parent = self
                    .styles
                    .get("table-cell", current)
                    .and_then(|n| n.copied((STYLENS, "parent-style-name")));
            }
        }
        xf.border = intern(
            &mut book.styles.borders,
            Border {
                left: border("border-left"),
                right: border("border-right"),
                top: border("border-top"),
                bottom: border("border-bottom"),
                ..Default::default()
            },
        );
        xf.alignment.horizontal = match prop("paragraph-properties", FONS, "text-align") {
            Some("start" | "left") => HAlign::Left,
            Some("end" | "right") => HAlign::Right,
            Some(v) => HAlign::from_xml(v),
            None => HAlign::General,
        };
        if let Some(v) = cell(STYLENS, "vertical-align") {
            xf.alignment.vertical = VAlign::from_xml(if v == "middle" { "center" } else { v });
        }
        if let Some(raw) = cell(STYLENS, "rotation-angle") {
            let degrees = raw
                .parse::<litchi_odf_common::value::Angle>()
                .ok()
                .map(|v| v.degrees().rem_euclid(360.));
            match degrees {
                Some(d)
                    if (d - d.round()).abs() < 1e-9 && (d.round() <= 90. || d.round() >= 270.) =>
                {
                    let angle = d.round() as u16 % 360;
                    xf.alignment.rotation = if angle <= 90 { angle } else { 450 - angle } as u8;
                },
                _ => rec.degraded(Category::CellStyles, loc, Reason::NotRepresentable)?,
            }
        }
        if cell(STYLENS, "direction") == Some("ttb") {
            if xf.alignment.rotation != 0 {
                rec.degraded(Category::CellStyles, loc, Reason::NotRepresentable)?;
            }
            xf.alignment.rotation = 255;
        }
        xf.alignment.wrap = cell(FONS, "wrap-option") == Some("wrap");
        xf.alignment.shrink = cell(STYLENS, "shrink-to-fit") == Some("true");
        if let Some(v) = cell(STYLENS, "cell-protect") {
            xf.locked = v
                .split_whitespace()
                .any(|s| matches!(s, "protected" | "hidden-and-protected"));
            xf.hidden = v
                .split_whitespace()
                .any(|s| matches!(s, "formula-hidden" | "hidden-and-protected"));
            if v == "hidden-and-protected"
                || !v
                    .split_whitespace()
                    .all(|s| matches!(s, "none" | "protected" | "formula-hidden"))
            {
                // Excel hides the formula bar, while Calc can hide the displayed value as well.
                rec.degraded(Category::Protection, loc, Reason::NotRepresentable)?;
            }
        }
        let data = prop("", STYLENS, "data-style-name");
        xf.number_format = fallback;
        if let Some(data) = data {
            let node = [
                "number-style",
                "date-style",
                "time-style",
                "percentage-style",
                "currency-style",
                "text-style",
                "boolean-style",
            ]
            .iter()
            .find_map(|kind| self.styles.get(kind, data));
            if let Some(node) = node {
                let (code, loss) = number_format(node);
                if loss {
                    rec.degraded(Category::NumberFormats, loc, Reason::Approximated)?;
                }
                if !code.is_empty() {
                    xf.number_format = format_id(&mut book.styles, &code);
                    if node
                        .children()
                        .any(|c| c.has_tag_name((NUMBERNS, "scientific-number")))
                    {
                        // Reserve a sign, both exponent punctuation characters
                        // and the digit padding used by the binary writers.
                        let digits = code.bytes().filter(|c| matches!(c, b'0' | b'#')).count();
                        let width = u8::try_from(digits.saturating_add(6)).unwrap_or(u8::MAX);
                        self.scientific.insert(xf.number_format, width);
                    }
                }
            } else {
                rec.dropped(Category::NumberFormats, loc, Reason::UnreadableSource)?;
            }
        }
        Ok(xf)
    }

    /// The built-in Excel clocks can drop hour padding or switch to a
    /// 24-hour display. Preserve Calc's implicit clock when no style wins.
    pub(super) fn clock_format(&mut self, styles: &mut Styles, fallback: u16) -> u16 {
        match fallback {
            19 | 21 => *self
                .clock
                .get_or_insert_with(|| format_id(styles, "hh:mm:ss AM/PM")),
            22 => *self
                .timestamp
                .get_or_insert_with(|| format_id(styles, "mm/dd/yy hh:mm AM/PM")),
            _ => fallback,
        }
    }

    pub(super) fn with_number_format(
        &mut self,
        styles: &mut Styles,
        base: u32,
        format: u16,
    ) -> u32 {
        if styles.cell_xfs[base as usize].number_format != 0 {
            return base;
        }
        *self
            .fallback_formats
            .entry((base, format))
            .or_insert_with(|| {
                let mut xf = styles.cell_xfs[base as usize].clone();
                xf.number_format = format;
                intern(&mut styles.cell_xfs, xf)
            })
    }
    /// Retain the selected column's visual format when an incompatible
    /// row lock prevents opening the cell to edits.
    pub(super) fn with_lock(&mut self, styles: &mut Styles, base: u32) -> u32 {
        *self.locked_columns.entry(base).or_insert_with(|| {
            let mut xf = styles.cell_xfs[base as usize].clone();
            xf.locked = true;
            // Keep a nonzero XF. The binary writer's implicit Normal
            // uses different font metrics from an explicit Calc style.
            let index = styles.cell_xfs.len() as u32;
            styles.cell_xfs.push(xf);
            index
        })
    }
    fn font(&self, family: &str, name: &str, mut font: Font) -> Font {
        let a = |ns, key| {
            self.styles
                .property(family, name, "text-properties", ns, key)
        };
        if let Some(v) = self
            .styles
            .font_family(a(STYLENS, "font-name"), a(FONS, "font-family"))
        {
            font.name = v.trim_matches(['\'', '"']).to_owned();
        }
        if let Some(t) = a(FONS, "font-size")
            .and_then(parse_length)
            .and_then(|v| v.twips())
        {
            font.height = u16::try_from(t.value).unwrap_or(font.height);
        }
        if let Some(v) = a(FONS, "font-weight") {
            font.bold = v == "bold" || v.parse::<u16>().is_ok_and(|w| w >= 600);
        }
        if let Some(v) = a(FONS, "font-style") {
            font.italic = matches!(v, "italic" | "oblique");
        }
        if let Some(v) = a(STYLENS, "text-line-through-style") {
            font.strike = v != "none";
        }
        if let Some(v) = a(STYLENS, "text-underline-style") {
            font.underline = if v == "none" {
                Underline::None
            } else if a(STYLENS, "text-underline-type") == Some("double") {
                Underline::Double
            } else {
                Underline::Single
            };
        }
        if let Some(c) = a(FONS, "color").and_then(color) {
            font.color = c;
        }
        if let Some(v) = a(STYLENS, "text-position").and_then(|s| s.split_whitespace().next()) {
            font.script = if v.starts_with('-') || v == "sub" {
                Script::Subscript
            } else if v == "0%" {
                Script::Baseline
            } else {
                Script::Superscript
            };
        }
        font
    }

    pub(super) fn rich_text(
        &mut self,
        cell: Node<'_, '_>,
        base: u32,
        book: &mut Workbook,
        index: u32,
        loc: Location,
        rec: &mut Recorder<'_>,
    ) -> Result<()> {
        if !cell.descendants().any(|n| n.has_tag_name((TEXTNS, "span"))) {
            return Ok(());
        }
        let base = book.styles.cell_xfs[base as usize].font;
        let mut runs = Vec::<Run>::new();
        let mut start = 0u32;
        for (i, p) in cell
            .children()
            .filter(|n| n.has_tag_name((TEXTNS, "p")))
            .enumerate()
        {
            if i > 0 {
                start = start.saturating_add(1);
            }
            for leaf in p.descendants() {
                let count = if leaf.is_text() {
                    leaf.text().unwrap_or("").encode_utf16().count() as u32
                } else if leaf.has_tag_name((TEXTNS, "s")) {
                    leaf.map_attribute((TEXTNS, "c"), |s| s.parse().ok())
                        .unwrap_or(1)
                } else if leaf.has_tag_name((TEXTNS, "tab"))
                    || leaf.has_tag_name((TEXTNS, "line-break"))
                {
                    1
                } else {
                    continue;
                };
                if count == 0 {
                    continue;
                }
                let mut font = book.styles.fonts[base as usize].clone();
                let chain: Vec<_> = leaf
                    .ancestors()
                    .take_while(|n| *n != p)
                    .filter_map(|n| {
                        if n.has_tag_name((TEXTNS, "span")) || n.has_tag_name((TEXTNS, "a")) {
                            n.consumed();
                        }
                        n.copied((TEXTNS, "style-name"))
                    })
                    .collect();
                for name in chain.into_iter().rev() {
                    self.audit_style("text", name, loc, rec)?;
                    font = self.font("text", name, font);
                }
                let font = intern(&mut book.styles.fonts, font);
                if runs.last().is_none_or(|r| r.font != font) {
                    runs.push(Run { start, font });
                }
                start = start.saturating_add(count);
            }
        }
        let rich = &mut book.strings[index as usize];
        if start as usize == rich.text.encode_utf16().count() {
            rich.runs = runs;
        } else {
            rec.degraded(Category::CharacterFormatting, loc, Reason::NotRepresentable)?;
        }
        Ok(())
    }
    pub(super) fn conditional_style(&self, name: &str) -> Option<Node<'a, 'a>> {
        self.styles
            .get("table-cell", name)
            .filter(|node| node.children().any(|c| c.has_tag_name((STYLENS, "map"))))
    }

    pub(super) fn conditional(
        &mut self,
        sheet: &mut Sheet,
        book: &mut Workbook,
        rule: Node<'_, '_>,
        ranges: Vec<Range>,
        loc: Location,
        rec: &mut Recorder<'_>,
    ) -> Result<()> {
        let value = rule
            .copied((CALCEXTNS, "value"))
            .or_else(|| rule.copied((STYLENS, "condition")))
            .unwrap_or("");
        let style = rule
            .copied((CALCEXTNS, "apply-style-name"))
            .or_else(|| rule.copied((STYLENS, "apply-style-name")))
            .unwrap_or("");
        let cond = if let Some(s) = value
            .strip_prefix("is-true-formula(")
            .and_then(|s| s.strip_suffix(')'))
        {
            formula::parse(&format!("of:={s}"))
                .ok()
                .map(CfRule::Expression)
        } else {
            let text = value
                .strip_prefix("cell-content()")
                .unwrap_or(value)
                .trim_start();
            [
                (">=", CompareOp::GreaterOrEqual),
                ("<=", CompareOp::LessOrEqual),
                ("!=", CompareOp::NotEqual),
                ("<>", CompareOp::NotEqual),
                ("=", CompareOp::Equal),
                (">", CompareOp::Greater),
                ("<", CompareOp::Less),
            ]
            .into_iter()
            .find_map(|(prefix, operator)| {
                Some(CfRule::CellIs {
                    operator,
                    formulas: vec![
                        formula::parse(&format!("of:={}", text.strip_prefix(prefix)?.trim()))
                            .ok()?,
                    ],
                })
            })
        };
        if ranges.is_empty() || cond.is_none() || self.styles.get("table-cell", style).is_none() {
            return rec.dropped(
                Category::ConditionalFormatting,
                loc,
                Reason::NotYetSupported,
            );
        }
        if rule.has_tag_name((STYLENS, "map")) || rule.has_tag_name((CALCEXTNS, "condition")) {
            rule.consumed();
        }
        let xf = self.xf(style, 0, book, loc, rec)?;
        let xf = &book.styles.cell_xfs[xf as usize];
        // A cell XF has many more fields than a differential format. A
        // property used when writing a named style still needs a separate
        // disposition when the same style is applied conditionally.
        let f = &book.styles.fonts[xf.font as usize];
        let text = |ns, key| {
            self.styles
                .property("table-cell", style, "text-properties", ns, key)
        };
        let number_format = (xf.number_format != 0)
            .then(|| {
                book.styles
                    .number_format_code(xf.number_format)
                    .map(|code| (xf.number_format, code))
            })
            .flatten();
        let dxf = Dxf {
            font_color: text(FONS, "color").and_then(color),
            bold: text(FONS, "font-weight").map(|_| f.bold),
            italic: text(FONS, "font-style").map(|_| f.italic),
            strike: text(STYLENS, "text-line-through-style").map(|_| f.strike),
            underline: text(STYLENS, "text-underline-style").map(|_| f.underline),
            fill: (xf.fill != 0).then(|| book.styles.fills[xf.fill as usize].clone()),
            border: (xf.border != 0).then(|| book.styles.borders[xf.border as usize]),
            number_format,
        };
        // Calc resolves apply-style-name against common cell styles.
        // An automatic style can exist in the XML but have no native effect.
        if !self.named_xfs.contains_key(style)
            || self
                .styles
                .get("table-cell", style)
                .is_some_and(|node| !conditional_properties_supported(node, &dxf))
        {
            rec.degraded(
                Category::ConditionalFormatting,
                loc,
                Reason::NotRepresentable,
            )?;
        }
        if let Some(rule) = cond {
            sheet.conditional_formats.push(ConditionalFormat {
                ranges,
                rule,
                style: dxf,
                stop_if_true: false,
            });
        }
        Ok(())
    }
}

fn conditional_properties_supported(style: Node<'_, '_>, dxf: &Dxf) -> bool {
    if style.attribute((STYLENS, "parent-style-name")).is_some()
        || (style.attribute((STYLENS, "data-style-name")).is_some() && dxf.number_format.is_none())
    {
        return false;
    }
    style.children().filter(Node::is_element).all(|node| {
        if node.has_tag_name((STYLENS, "text-properties")) {
            node.attributes().all(|a| match (a.namespace(), a.name()) {
                (Some(FONS), "font-style" | "font-weight") => true,
                (Some(FONS), "color") => dxf.font_color.is_some(),
                (Some(STYLENS), "text-line-through-style") => dxf.strike.is_some(),
                (Some(STYLENS), "text-underline-style" | "text-underline-type") => {
                    dxf.underline.is_some()
                },
                _ => false,
            })
        } else if node.has_tag_name((STYLENS, "table-cell-properties")) {
            node.attributes().all(|a| match (a.namespace(), a.name()) {
                (Some(FONS), "background-color") => dxf.fill.is_some(),
                (
                    Some(FONS),
                    "border" | "border-top" | "border-right" | "border-left" | "border-bottom",
                ) => dxf.border.is_some() && a.value() != "none",
                _ => false,
            })
        } else {
            false
        }
    })
}

fn color(s: &str) -> Option<Color> {
    if !s.is_ascii() {
        return None;
    }
    litchi_core::RGBColor::from_hex(s).ok().map(Color::Rgb)
}

fn intern<T: PartialEq>(values: &mut Vec<T>, value: T) -> u32 {
    if let Some(i) = values.iter().position(|v| *v == value) {
        return i as u32;
    }
    let i = values.len();
    values.push(value);
    i as u32
}

pub(super) fn format_id(styles: &mut Styles, code: &str) -> u16 {
    if let Some(id) = (0..=49).find(|&id| styles.number_format_code(id).as_deref() == Some(code)) {
        return id;
    }
    if let Some((id, _)) = styles.number_formats.iter().find(|(_, s)| s == code) {
        return *id;
    }
    let Some(id) = u16::try_from(styles.number_formats.len())
        .ok()
        .and_then(|n| n.checked_add(164))
    else {
        return 0;
    };
    styles.number_formats.push((id, code.to_owned()));
    id
}

fn number_format(n: Node<'_, '_>) -> (String, bool) {
    let percentage = n.has_tag_name((NUMBERNS, "percentage-style"));
    let mut scaled = false;
    let mut out = String::new();
    let mut loss = false;
    for p in n.children().filter(Node::is_element) {
        let a = |k| p.copied((NUMBERNS, k));
        if p.tag_name().namespace() == Some(NUMBERNS) {
            p.consumed();
        }
        let long = || a("style") == Some("long");
        let tag = p.tag_name().name();
        match (p.tag_name().namespace(), tag) {
            (Some(NUMBERNS), "number" | "scientific-number") => {
                if a("grouping") == Some("true") {
                    out.push_str("#,##");
                }
                let fraction_only = tag == "number"
                    && a("decimal-places")
                        .and_then(|v| v.parse::<u32>().ok())
                        .is_some_and(|v| v > 0);
                let integer = a("min-integer-digits")
                    .and_then(|v| v.parse().ok())
                    .unwrap_or(usize::from(!fraction_only))
                    .min(30);
                out.push_str(&"0".repeat(integer));
                if integer == 0 {
                    out.push('#');
                }
                if a("decimal-places").is_none()
                    && tag == "number"
                    && n.has_tag_name((NUMBERNS, "number-style"))
                    && !a("grouping").is_some_and(|s| matches!(s, "true" | "1"))
                    && integer == 1
                    && out == "0"
                    && n.children().filter(Node::is_element).count() == 1
                    && a("display-factor").is_none()
                {
                    return ("General".into(), false);
                }
                loss |= a("decimal-places").is_none()
                    || a("decimal-places")
                        .and_then(|v| v.parse::<usize>().ok())
                        .is_some_and(|v| v > 30);
                let places = a("decimal-places")
                    .and_then(|v| v.parse().ok())
                    .unwrap_or(0usize)
                    .min(30);
                let min = a("min-decimal-places")
                    .and_then(|v| v.parse().ok())
                    .unwrap_or(places)
                    .min(places);
                // Suppressing optional fractional digits can select a
                // different built-in display in Calc.
                loss |= min < places;
                if places > 0 {
                    out.push('.');
                    out.push_str(&"0".repeat(min));
                    out.push_str(&"#".repeat(places - min));
                }
                if tag == "scientific-number" {
                    let width = a("min-exponent-digits")
                        .and_then(|v| v.parse::<usize>().ok())
                        .unwrap_or(1);
                    loss |= !(1..=30).contains(&width);
                    out.push_str(
                        if !matches!(a("forced-exponent-sign"), Some("false" | "0")) {
                            "E+"
                        } else {
                            "E-"
                        },
                    );
                    out.push_str(&"0".repeat(width.clamp(1, 30)));
                }
                loss |= a("display-factor").is_some() || p.children().any(|n| n.is_element());
            },
            (Some(NUMBERNS), "text" | "currency-symbol") => {
                let s = p.text().unwrap_or("");
                loss |= tag == "currency-symbol" && s.is_empty();
                // A percent sign scales only a percentage style. A comma
                // outside quotes can divide the displayed number by 1000.
                if percentage
                    && tag == "text"
                    && !scaled
                    && let Some((left, right)) = s.split_once('%')
                {
                    literal(&mut out, left);
                    out.push('%');
                    scaled = true;
                    literal(&mut out, right);
                } else if matches!(s, "/" | "-" | ":")
                    && matches!(n.tag_name().name(), "date-style" | "time-style")
                {
                    out.push_str(s);
                } else {
                    literal(&mut out, s);
                }
            },
            (Some(NUMBERNS), "day") => out.push_str(if long() { "dd" } else { "d" }),
            (Some(NUMBERNS), "month") => {
                out.push_str(match (a("textual") == Some("true"), long()) {
                    (true, true) => "mmmm",
                    (true, false) => "mmm",
                    (false, true) => "mm",
                    _ => "m",
                })
            },
            (Some(NUMBERNS), "year") => out.push_str(if long() { "yyyy" } else { "yy" }),
            (Some(NUMBERNS), "day-of-week") => out.push_str(if long() { "dddd" } else { "ddd" }),
            (Some(NUMBERNS), "hours") => out.push_str(
                if n.copied((NUMBERNS, "truncate-on-overflow")) == Some("false") {
                    "[h]"
                } else if long() {
                    "hh"
                } else {
                    "h"
                },
            ),
            (Some(NUMBERNS), "minutes") => out.push_str(if long() { "mm" } else { "m" }),
            (Some(NUMBERNS), "seconds") => {
                out.push_str(if long() { "ss" } else { "s" });
                let places = a("decimal-places")
                    .and_then(|v| v.parse().ok())
                    .unwrap_or(0usize)
                    .min(9);
                if places > 0 {
                    out.push('.');
                    out.push_str(&"0".repeat(places));
                }
            },
            (Some(NUMBERNS), "am-pm") => out.push_str("AM/PM"),
            (Some(NUMBERNS), "text-content") => out.push('@'),
            (Some(NUMBERNS), "boolean") => loss = true,
            _ => loss = true,
        }
    }
    // An empty text-style token does not suppress the source string.
    // Three empty numeric sections leave Excel's text section implicit.
    if out.is_empty() && !loss && n.children().any(|c| c.has_tag_name((NUMBERNS, "text"))) {
        return (";;".into(), false);
    }
    if out.is_empty() && !n.has_tag_name((NUMBERNS, "boolean-style")) {
        loss = true;
    }
    (out, loss || (percentage && !scaled))
}

fn literal(out: &mut String, text: &str) {
    if text.is_empty() {
        return;
    }
    out.push('"');
    for c in text.chars() {
        if c == '"' {
            out.push('"');
            out.push('\\');
            out.push('"');
            out.push('"');
        } else {
            out.push(c);
        }
    }
    out.push('"');
}
