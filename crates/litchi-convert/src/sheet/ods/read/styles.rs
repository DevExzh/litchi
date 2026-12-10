//! ODF table-cell styles and number styles as Excel format records.

use super::super::formula;
use crate::shared::odf::{read::Styles as OdfStyles, units::parse_length};
use crate::sheet::model::*;
use crate::{Category, Location, Reason, Result, report::Recorder};
use litchi_odf_common::namespace::*;
use roxmltree::Node;
use std::collections::HashMap;

pub(super) struct Formats<'a> {
    pub(super) styles: OdfStyles<'a>,
    resolved: HashMap<(String, u16), u32>,
}

impl<'a> Formats<'a> {
    pub(super) fn new(styles: OdfStyles<'a>) -> Self {
        Self {
            styles,
            resolved: HashMap::new(),
        }
    }
    pub(super) fn set_default(&mut self,book:&mut Workbook,rec:&mut Recorder<'_>)->Result<()> {
        let name=if self.styles.get("table-cell","Default").is_some(){"Default"}else{""};
        let id=self.xf(name,0,book,Location::Document,rec)? as usize;
        book.styles.cell_xfs[0]=book.styles.cell_xfs[id].clone();
        self.resolved.insert((name.to_owned(),0),0);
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
        let key = (name.to_owned(), fallback);
        if let Some(&xf) = self.resolved.get(&key) {
            return Ok(xf);
        }
        if !name.is_empty() && self.styles.get("table-cell", name).is_none() {
            rec.dropped(Category::CellStyles, loc, Reason::UnreadableSource)?;
        }
        let prop = |el, ns, key| self.styles.property("table-cell", name, el, ns, key);
        let text = |ns, k| prop("text-properties", ns, k);
        let cell = |ns, k| prop("table-cell-properties", ns, k);
        let mut font = book.styles.fonts[0].clone();
        if let Some(v) = text(FONS, "font-family").or_else(|| text(STYLENS, "font-name")) {
            font.name = v.trim_matches(['\'', '"']).to_owned();
        }
        if let Some(twips) = text(FONS, "font-size")
            .and_then(parse_length)
            .and_then(|l| l.twips())
        {
            font.height = u16::try_from(twips.value).unwrap_or(font.height);
        }
        font.bold = text(FONS, "font-weight") == Some("bold");
        font.italic = text(FONS, "font-style") == Some("italic");
        font.strike = text(STYLENS, "text-line-through-style").is_some_and(|s| s != "none");
        if text(STYLENS, "text-underline-style").is_some_and(|s| s != "none") {
            font.underline = Underline::Single;
        }
        if let Some(c) = text(FONS, "color").and_then(color) {
            font.color = c;
        }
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
                        Some("double") => LineStyle::Double,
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
        xf.alignment.wrap = cell(FONS, "wrap-option") == Some("wrap");
        xf.alignment.shrink = cell(STYLENS, "shrink-to-fit") == Some("true");
        if let Some(v) = cell(STYLENS, "cell-protect") {
            xf.locked = v.contains("protected") || v == "hidden-and-protected";
            xf.hidden = v.contains("hidden");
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
                }
            } else {
                rec.dropped(Category::NumberFormats, loc, Reason::UnreadableSource)?;
            }
        }
        let xf = intern(&mut book.styles.cell_xfs, xf);
        self.resolved.insert(key, xf);
        Ok(xf)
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
            .attribute((CALCEXTNS, "value"))
            .or_else(|| rule.attribute((STYLENS, "condition")))
            .unwrap_or("");
        let style = rule
            .attribute((CALCEXTNS, "apply-style-name"))
            .or_else(|| rule.attribute((STYLENS, "apply-style-name")))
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
        let xf = self.xf(style, 0, book, loc, rec)?;
        let xf = &book.styles.cell_xfs[xf as usize];
        let f = &book.styles.fonts[xf.font as usize];
        let dxf = Dxf {
            font_color: (f.color != Color::Auto).then_some(f.color),
            bold: f.bold.then_some(true),
            italic: f.italic.then_some(true),
            fill: (xf.fill != 0).then(|| book.styles.fills[xf.fill as usize].clone()),
            border: (xf.border != 0).then(|| book.styles.borders[xf.border as usize].clone()),
            ..Default::default()
        };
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
    let mut out = String::new();
    let mut loss = false;
    for p in n.children().filter(Node::is_element) {
        let a = |k| p.attribute((NUMBERNS, k));
        let long = a("style") == Some("long");
        let tag = p.tag_name().name();
        match (p.tag_name().namespace(), tag) {
            (Some(NUMBERNS), "number" | "scientific-number") => {
                if a("grouping") == Some("true") {
                    out.push_str("#,##");
                }
                let integer = a("min-integer-digits")
                    .and_then(|v| v.parse().ok())
                    .unwrap_or(1usize)
                    .min(30);
                out.push_str(&"0".repeat(integer));
                if integer == 0 {
                    out.push('#');
                }
                let places = a("decimal-places")
                    .and_then(|v| v.parse().ok())
                    .unwrap_or(0usize)
                    .min(30);
                let min = a("min-decimal-places")
                    .and_then(|v| v.parse().ok())
                    .unwrap_or(places)
                    .min(places);
                if places > 0 {
                    out.push('.');
                    out.push_str(&"0".repeat(min));
                    out.push_str(&"#".repeat(places - min));
                }
                if tag == "scientific-number" {
                    out.push_str("E+00");
                }
                loss |= a("display-factor").is_some() || p.children().any(|n| n.is_element());
            },
            (Some(NUMBERNS), "text" | "currency-symbol") => {
                let s = p.text().unwrap_or("");
                if matches!(s, "%" | "/" | "-" | ":" | " " | "," | ".") {
                    out.push_str(s)
                } else if !s.is_empty() {
                    out.push('"');
                    out.push_str(&s.replace('"', r#"\""#));
                    out.push('"');
                }
            },
            (Some(NUMBERNS), "day") => out.push_str(if long { "dd" } else { "d" }),
            (Some(NUMBERNS), "month") => out.push_str(match (a("textual") == Some("true"), long) {
                (true, true) => "mmmm",
                (true, false) => "mmm",
                (false, true) => "mm",
                _ => "m",
            }),
            (Some(NUMBERNS), "year") => out.push_str(if long { "yyyy" } else { "yy" }),
            (Some(NUMBERNS), "day-of-week") => out.push_str(if long { "dddd" } else { "ddd" }),
            (Some(NUMBERNS), "hours") => out.push_str(
                if n.attribute((NUMBERNS, "truncate-on-overflow")) == Some("false") {
                    "[h]"
                } else if long {
                    "hh"
                } else {
                    "h"
                },
            ),
            (Some(NUMBERNS), "minutes") => out.push_str(if long { "mm" } else { "m" }),
            (Some(NUMBERNS), "seconds") => {
                out.push_str(if long { "ss" } else { "s" });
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
            (Some(NUMBERNS), "boolean") => {},
            _ => loss = true,
        }
    }
    (out, loss)
}
