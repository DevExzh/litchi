//! Typed values, formula caches and rich text.

use std::fmt::Write as _;

use jiff::{SignedDuration, civil};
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
    pub iso_dates: &'a std::collections::HashSet<u32>,
    pub styles: &'a Styles,
    pub sheet: usize,
    pub runs: &'a [(usize, u32)],
    pub storage: Option<&'a SheetStorage>,
}

pub(super) struct CellRun {
    pub covered: bool,
    pub span: Option<Range>,
    pub repeat: u32,
    pub column_default: Option<u32>,
}

impl Cells<'_> {
    pub(super) fn prepared_formula(&self, cell: &Cell) -> Option<&str> {
        self.storage?
            .open_formulas
            .get(&(cell.row, cell.column))
            .map(String::as_str)
    }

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
        let (style, kind) = self.styles.cell(cell.xf);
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
        if let Some(text) = self.prepared_formula(cell) {
            formula_attr(out, text);
            stored_formula = true;
            rec.converted(Category::Formulas, 1);
        } else if let Some(f) = &cell.formula {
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
                // ODF stores a cached error as a string. The Calc extension
                // distinguishes it from a string that happens to look like an error.
                let text = e.text();
                match error_literal(*e) {
                    Ok(literal) if !stored_formula => formula_attr(out, &format!("of:={literal}")),
                    Err(_) => rec.degraded(Category::Cells, loc, Reason::NotRepresentable)?,
                    Ok(_) => {},
                }
                let _ = write!(
                    out,
                    r#" o:value-type="string" calcext:value-type="error"><text:p>{text}</text:p></{tag}>"#
                );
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
                    // Calc uses an explicit string value instead of the spans.
                    // Keep it for plain whitespace-sensitive strings and for
                    // carriage returns, which paragraph boundaries cannot retain.
                    if rich.text.contains('\r')
                        || (rich.runs.is_empty()
                            && (rich.text.starts_with(' ')
                                || rich.text.ends_with(' ')
                                || rich.text.contains("  ")
                                || rich.text.contains(['\t', '\n'])))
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
        // Calc drops inline tab and line-break elements inside cell spans.
        // Character references keep tabs and significant spaces, and opening a
        // new paragraph carries the run's formatting onto the following line.
        for (i, line) in text.split('\n').enumerate() {
            if i != 0 {
                out.push_str("</text:p><text:p>");
            }
            if line.is_empty() {
                continue;
            }
            if let Some(style) = font {
                let _ = write!(out, r#"<text:span text:style-name="{style}">"#);
            }
            push_run_text(out, line);
            if font.is_some() {
                out.push_str("</text:span>");
            }
        }
    }
}

fn push_run_text(out: &mut String, text: &str) {
    if text.starts_with(' ') || text.ends_with(' ') || text.contains("  ") {
        for (i, part) in text.split(' ').enumerate() {
            if i != 0 {
                out.push_str("&#32;");
            }
            push_text(out, part);
        }
    } else {
        push_text(out, text);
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
    // Civil dates include the last day of 9999 even when the instant
    // range reserves room for a fixed offset at that boundary.
    let date = civil::date(1970, 1, 1)
        .checked_add(SignedDuration::from_secs(unix_days * 86400))
        .ok()?;
    Some(if seconds == 0 && fraction.is_empty() {
        date.to_string()
    } else {
        format!("{date}T{h:02}:{m:02}:{s:02}{fraction}")
    })
}

#[test]
fn final_calendar_day_in_both_workbook_epochs() {
    for (serial, mac) in [(2_958_465., false), (2_957_003., true)] {
        assert_eq!(
            iso_value(serial, Kind::Date, mac).as_deref(),
            Some("9999-12-31")
        );
        assert!(iso_value(serial + 1., Kind::Date, mac).is_none());
    }
}

#[cfg(test)]
#[test]
fn rich_whitespace_does_not_override_calc_spans() {
    use super::super::write;
    let mut book = Workbook::default();
    let mut sheet = Sheet::new("Words");
    for (id, suffix) in ["two words", " leading", "trailing ", "a  b", "a\tb", "a\nb"]
        .into_iter()
        .enumerate()
    {
        let id = u32::try_from(id).unwrap();
        book.strings.push(RichText {
            text: format!("one{suffix}"),
            runs: vec![Run { start: 3, font: 0 }],
            phonetic: None,
        });
        sheet.cells.push(Cell {
            row: id,
            column: 0,
            xf: 0,
            value: Value::Text(id),
            formula: None,
        });
    }
    book.sheets.push(sheet);
    let options = crate::Options::new();
    let bytes = write::write(&book, &Default::default(), &mut Recorder::new(&options)).unwrap();
    let package = litchi_ods::Package::from_bytes(&bytes).unwrap();
    let archive = litchi_odf_common::core::package::Package::new(&bytes).unwrap();
    let source = String::from_utf8(archive.get_file("content.xml").unwrap()).unwrap();
    assert!(!source.contains(":string-value="));
    assert!(source.contains("two words</text:span>"));
    assert!(source.contains("a&#32;&#32;b"));
    assert!(source.contains("a&#9;b"));
    assert!(source.contains("a</text:span></text:p><text:p><text:span"));
    for (cell, original) in package.workbook().unwrap().sheets()[0]
        .rows
        .iter()
        .zip(&book.strings)
    {
        assert_eq!(cell.cells[0].text, original.text);
    }
}
