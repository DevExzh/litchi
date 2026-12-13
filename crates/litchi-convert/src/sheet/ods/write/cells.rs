//! Typed values, formula caches and rich text.

use std::fmt::Write as _;
use std::time::{Duration, UNIX_EPOCH};

use litchi_core::metadata::Timestamp;
use litchi_sheet::formula::text::number;

use super::{numfmt::Kind, styles::Styles};
use crate::shared::odf::xml::{push_attribute, push_text};
use crate::sheet::{
    model::*,
    ods::formula::{error_literal, formula},
};
use crate::{Category, Location, Reason, Result, report::Recorder};

pub(super) struct Cells<'a> {
    pub book: &'a Workbook,
    pub default_hidden: bool,
    pub iso_dates: &'a std::collections::HashSet<u32>,
    pub styles: &'a Styles,
    pub sheet: usize,
}

pub(super) struct CellRun {
    pub covered: bool,
    pub span: Option<Range>,
    pub repeat: u32,
    pub column_default: Option<u32>,
}

impl Cells<'_> {
    pub(super) fn equal_values(&self, a: &Value, b: &Value) -> bool {
        match (a, b) {
            (Value::Number(x), Value::Number(y)) => x.to_bits() == y.to_bits(),
            (Value::Text(x), Value::Text(y)) if x != y => {
                self.iso_dates.contains(x) == self.iso_dates.contains(y)
                    && self.book.strings.get(*x as usize) == self.book.strings.get(*y as usize)
            },
            _ => a == b,
        }
    }

    pub(super) fn write(
        &self,
        out: &mut String,
        cell: &Cell,
        layout: CellRun,
        rec: &mut Recorder<'_>,
    ) -> Result<()> {
        let CellRun {
            covered,
            span,
            repeat,
            column_default,
        } = layout;
        let loc = Location::Cell {
            sheet: self.sheet,
            row: cell.row,
            column: cell.column,
        };
        let tag = if covered {
            "covered-table-cell"
        } else {
            "table-cell"
        };
        let _ = write!(out, "<{tag}");
        let (style, kind) = self.styles.for_cell(cell);
        if !style.is_empty() && column_default.is_none_or(|xf| self.styles.cell(xf).0 != style) {
            let _ = write!(out, r#" t:style-name="{style}""#);
        }
        if repeat > 1 {
            let _ = write!(out, r#" t:number-columns-repeated="{repeat}""#);
        }
        if let Some(r) = span {
            span_attrs(out, r, false);
        }
        let mut stored_formula = false;
        if let Some(f) = &cell.formula {
            // Older Excel files can substitute a constant error token for a
            // newer formula while retaining its successful cached result.
            let printed = match &f.expr {
                litchi_sheet::formula::Expr::Error(error)
                    if cell.value != Value::Blank && cell.value != Value::Error(*error) =>
                {
                    Err(Reason::CachedValueOnly)
                },
                expr => formula(expr),
            };
            match printed {
                Ok(text) => {
                    formula_attr(out, &text);
                    if let FormulaKind::Array(range) = f.kind {
                        span_attrs(out, range, true);
                    }
                    stored_formula = true;
                    rec.converted(Category::Formulas, 1);
                },
                Err(reason) => rec.degraded(Category::Formulas, loc, reason)?,
            }
        }
        match &cell.value {
            Value::Blank => {
                out.push_str("/>");
                return Ok(());
            },
            Value::Number(n) => {
                match kind {
                    Kind::Date | Kind::Time => {
                        let iso = iso_value(*n, kind, self.book.date1904);
                        if kind == Kind::Date && !self.book.date1904 && *n < 60. && n.is_finite() {
                            // Keep the 1900-system calculation finding for
                            // both numeric fallbacks and pre-March dates.
                            rec.degraded(Category::Calculation, loc, Reason::Approximated)?;
                        } else if iso.is_none() {
                            rec.degraded(Category::NumberFormats, loc, Reason::NotRepresentable)?;
                        }
                        if let Some(iso) = iso {
                            let ty = if kind == Kind::Date { "date" } else { "time" };
                            let _ =
                                write!(out, r#" o:value-type="{ty}" office:{ty}-value="{iso}""#);
                        } else {
                            numeric(out, "float", *n);
                        }
                    },
                    Kind::Currency(iso) => {
                        numeric(out, "currency", *n);
                        let _ = write!(out, r#" office:currency="{iso}""#);
                    },
                    Kind::Percentage => numeric(out, "percentage", *n),
                    _ => numeric(out, "float", *n),
                }
                out.push_str("/>");
            },
            Value::Bool(b) => {
                let _ = write!(
                    out,
                    r#" o:value-type="boolean" office:boolean-value="{b}"/>"#
                );
            },
            Value::Error(e) => {
                // ODF has no separate error cache type. The formula supplies
                // the error semantics and the string supplies the displayed result.
                let text = e.text();
                if super::super::extended_export(rec)
                    && stored_formula
                    && !cell.formula.as_ref().is_some_and(
                        |f| matches!(&f.expr, litchi_sheet::formula::Expr::Error(v) if v == e),
                    )
                {
                    rec.degraded(Category::Cells, loc, Reason::NotRepresentable)?;
                }
                match error_literal(*e) {
                    Ok(literal) if !stored_formula => formula_attr(out, &format!("of:={literal}")),
                    Err(_) => rec.degraded(Category::Cells, loc, Reason::NotRepresentable)?,
                    Ok(_) => {},
                }
                if super::super::extended_export(rec) {
                    let _ = write!(
                        out,
                        r#" o:value-type="string" o:string-value="{text}"><text:p>{text}</text:p></{tag}>"#
                    );
                } else {
                    // Established strict exports use the Calc extension for cached errors.
                    let _ = write!(
                        out,
                        r#" o:value-type="string" calcext:value-type="error"><text:p>{text}</text:p></{tag}>"#
                    );
                }
            },
            Value::Text(id) if self.iso_dates.contains(id) => {
                let value = &self.book.strings[*id as usize].text;
                let _ = write!(
                    out,
                    r#" o:value-type="date" o:date-value="{}"/>"#,
                    crate::shared::odf::xml::escaped(value)
                );
            },
            Value::Text(id) => {
                if let Some(rich) = self.book.strings.get(*id as usize) {
                    out.push_str(r#" o:value-type="string""#);
                    if !rich.text.chars().all(crate::shared::odf::xml::is_xml_char) {
                        rec.degraded(Category::Text, loc, Reason::NotRepresentable)?;
                    }
                    // Paragraph text is already the string value. Supply an
                    // explicit attribute when ODF whitespace folding or a
                    // rich-text run boundary could change that value.
                    if rich.text.starts_with(' ')
                        || rich.text.ends_with(' ')
                        || rich.text.contains("  ")
                        || rich.text.contains(['\t', '\r', '\n'])
                        || (!rich.runs.is_empty() && rich.text.contains(' '))
                    {
                        out.push_str(r#" o:string-value=""#);
                        push_attribute(out, &rich.text);
                        out.push_str(r#""><text:p>"#);
                    } else {
                        out.push_str("><text:p>");
                    }
                    self.rich_text(out, rich, loc, rec)?;
                    let _ = write!(out, "</text:p></{tag}>");
                } else {
                    rec.dropped(Category::Cells, loc, Reason::UnreadableSource)?;
                    out.push_str("/>");
                }
            },
        }
        rec.converted(Category::Cells, u64::from(repeat));
        Ok(())
    }

    fn rich_text(
        &self,
        out: &mut String,
        rich: &RichText,
        loc: Location,
        rec: &mut Recorder<'_>,
    ) -> Result<()> {
        if rich.phonetic.is_some() {
            rec.dropped(Category::CharacterFormatting, loc, Reason::NotYetSupported)?;
        }
        if rich.runs.is_empty() {
            push_text(out, &rich.text);
            return Ok(());
        }
        let mut runs = rich.runs.iter().peekable();
        let mut utf16 = 0;
        let mut begin = 0;
        let mut font = None;
        for (byte, c) in rich.text.char_indices() {
            while let Some(run) = runs.next_if(|r| r.start <= utf16) {
                self.span(out, &rich.text[begin..byte], font);
                font = self.styles.font(run.font);
                if run.start != utf16 || font.is_none() {
                    rec.degraded(Category::CharacterFormatting, loc, Reason::UnreadableSource)?;
                }
                begin = byte;
            }
            utf16 += c.len_utf16() as u32;
        }
        self.span(out, &rich.text[begin..], font);
        Ok(())
    }

    fn span(&self, out: &mut String, text: &str, font: Option<&str>) {
        if text.is_empty() {
            return;
        }
        if let Some(style) = font {
            let _ = write!(out, r#"<text:span text:style-name="{style}">"#);
            push_text(out, text);
            out.push_str("</text:span>");
        } else {
            push_text(out, text);
        }
    }
}

fn numeric(out: &mut String, ty: &str, n: f64) {
    let _ = write!(out, r#" o:value-type="{ty}" o:value="{}""#, number(n));
}

fn formula_attr(out: &mut String, f: &str) {
    out.push_str(r#" table:formula=""#);
    push_attribute(out, f);
    out.push('"');
}

pub(super) fn span_attrs(out: &mut String, r: Range, matrix: bool) {
    let prefix = if matrix {
        "table:number-matrix-"
    } else {
        "table:number-"
    };
    let _ = write!(
        out,
        r#" {prefix}columns-spanned="{}" {prefix}rows-spanned="{}""#,
        r.last_column.saturating_sub(r.first_column) + 1,
        r.last_row.saturating_sub(r.first_row) + 1
    );
}

pub(super) fn iso_value(n: f64, kind: Kind, date1904: bool) -> Option<String> {
    if !n.is_finite() || n.abs() > 3_000_000. {
        return None;
    }
    // Excel's first date is serial 1 in the 1900 system and 0 in the
    // 1904 system. Earlier serials retain their numeric meaning.
    if kind == Kind::Date && n < if date1904 { 0. } else { 1. } {
        return None;
    }
    let value = if kind == Kind::Time { n.abs() } else { n };
    let mut days = value.floor() as i64;
    let day_fraction = value - value.floor();
    const DAY_NANOS: i64 = 86_400_000_000_000;
    let nanos = (day_fraction * DAY_NANOS as f64).round() as i64;
    // Use a short clock spelling when it reproduces the source double.
    // Durations very close to zero can require sub-nanosecond precision.
    let (seconds, fraction) = if value.floor() + nanos as f64 / DAY_NANOS as f64 == value {
        days += nanos / DAY_NANOS;
        let nanos = nanos % DAY_NANOS;
        let subsecond = nanos % 1_000_000_000;
        let fraction = if subsecond == 0 {
            String::new()
        } else {
            format!(".{subsecond:09}").trim_end_matches('0').to_owned()
        };
        (nanos / 1_000_000_000, fraction)
    } else {
        let mut seconds = (day_fraction * 86_400.).floor() as i64;
        let mut residual = day_fraction.mul_add(86_400., -(seconds as f64));
        if residual < 0. {
            seconds -= 1;
            residual += 1.;
        }
        if value.floor() + (seconds as f64 + residual) / 86_400. != value {
            return None;
        }
        if residual == 1. {
            seconds += 1;
            residual = 0.;
        }
        days += seconds / 86_400;
        (
            seconds % 86_400,
            residual.to_string().trim_start_matches('0').to_owned(),
        )
    };
    let (h, m, s) = (seconds / 3600, seconds / 60 % 60, seconds % 60);
    if kind == Kind::Time {
        let sign = if n < 0. { "-" } else { "" };
        return Some(format!("{sign}PT{}H{m}M{s}{fraction}S", days * 24 + h));
    }
    if !date1904 && days == 60 {
        return None;
    }
    let unix_days = if date1904 {
        days - 24_107
    } else {
        days - 25_569 + i64::from(days < 60)
    };
    // XML Schema civil dates use the Gregorian calendar.
    if !(-719_162..=2_932_896).contains(&unix_days) {
        return None;
    }
    let distance = Duration::from_secs(unix_days.unsigned_abs() * 86_400);
    let stamp = if unix_days < 0 {
        UNIX_EPOCH.checked_sub(distance)?
    } else {
        UNIX_EPOCH.checked_add(distance)?
    };
    let date = Timestamp::Utc(stamp.into()).naive().date();
    Some(if seconds == 0 && fraction.is_empty() {
        date.to_string()
    } else {
        format!("{date}T{h:02}:{m:02}:{s:02}{fraction}")
    })
}
