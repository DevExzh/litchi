//! Number format codes and their native data style declarations.
use super::STYLE;
// Translate only formats representable by a single ODF data style.
pub(super) static CODES: &[&str] = &[
    "0",
    "0.0",
    "0.00",
    "0.000",
    "#,##0",
    "#,##0.00",
    "0%",
    "0.0%",
    "0.00%",
    "yyyy-mm-dd",
    "hh:mm:ss",
    "@",
    "yyyy-mm-dd hh:mm:ss",
    "#,##0.0",
    "#,##0.000",
    "#,##0.0000",
    "0.0000",
    "0.00000",
    "0.000000",
    "0.000%",
    "0.0000%",
    "mm/dd/yyyy",
    "m/d/yyyy",
    "mm/dd/yy",
    "m/d/yy",
    "dd/mm/yyyy",
    "d/m/yyyy",
    "dd/mm/yy",
    "dd.mm.yyyy",
    "yyyy/mm/dd",
    "dd-mm-yyyy",
    "dd-mmm-yy",
    "d-mmm-yyyy",
    "mmm-yy",
    "mmm yyyy",
    "hh:mm",
    "h:mm",
    "h:mm:ss",
    "yyyy-mm-dd hh:mm",
    "mm/dd/yyyy hh:mm",
    "mm/dd/yyyy hh:mm:ss",
];

impl super::CellFormats {
    /// Whether the code can be represented by one supported ODF data style.
    #[must_use]
    pub fn supports_number_format(code: &str) -> bool {
        CODES.iter().any(|c| c.eq_ignore_ascii_case(code))
    }
}

pub(super) fn data_markup(name: &str, code: &str) -> litchi_core::Result<String> {
    use super::super::{DataStyleNode, NUMBER};
    let name = name.to_owned();
    let decimal_places =
        u8::try_from(code.matches('0').count().saturating_sub(1)).unwrap_or_default();
    match code {
        "@" => Ok(format!(
            r#"<number:text-style xmlns:number="{NUMBER}" xmlns:style="{STYLE}" style:name="{name}"><number:text-content/></number:text-style>"#
        )),
        "yyyy-mm-dd" => super::super::data_style_markup(&DataStyleNode::Date { name }),
        "yyyy-mm-dd hh:mm:ss" => {
            let mut date = super::super::data_style_markup(&DataStyleNode::Date { name })?;
            date.insert_str(date.len() - "</number:date-style>".len(),
                r#"<number:text xml:space="preserve"> </number:text><number:hours number:style="long"/><number:text>:</number:text><number:minutes number:style="long"/><number:text>:</number:text><number:seconds number:style="long"/>"#);
            Ok(date)
        },
        "hh:mm:ss" => super::super::data_style_markup(&DataStyleNode::Time {
            name,
            decimal_places: 0,
        }),
        _ if code.starts_with(['d', 'm', 'h', 'y']) => Ok(calendar(&name, code)),
        _ if code.ends_with('%') => super::super::data_style_markup(&DataStyleNode::Percentage {
            name,
            decimal_places,
            min_integer_digits: 1,
        }),
        _ => super::super::decimal_markup(
            &super::super::NumberStyleNode {
                name,
                decimal_places,
                min_integer_digits: 1,
                prefix: None,
                suffix: None,
            },
            code.starts_with('#'),
        ),
    }
}

fn calendar(name: &str, code: &str) -> String {
    use super::super::NUMBER;
    let family = if code.starts_with('h') {
        "time"
    } else {
        "date"
    };
    let mut out = format!(
        r#"<number:{family}-style xmlns:number="{NUMBER}" xmlns:style="{STYLE}" style:name="{name}">"#
    );
    let mut time = false;
    for run in code.as_bytes().chunk_by(|a, b| a == b) {
        time |= run[0] == b'h';
        let field = match run[0] {
            b'y' => "year",
            b'd' => "day",
            b'm' if time => "minutes",
            b'm' => "month",
            b'h' => "hours",
            b's' => "seconds",
            sep => {
                if sep == b' ' {
                    out.push_str(r#"<number:text xml:space="preserve"> </number:text>"#)
                } else {
                    out.push_str("<number:text>");
                    out.push(char::from(sep));
                    out.push_str("</number:text>");
                }
                continue;
            },
        };
        out.push_str("<number:");
        out.push_str(field);
        if run == b"mmm" {
            out.push_str(r#" number:textual="true""#);
        } else if run.len() == if field == "year" { 4 } else { 2 } {
            out.push_str(r#" number:style="long""#);
        }
        out.push_str("/>");
    }
    out.push_str("</number:");
    out.push_str(family);
    out.push_str("-style>");
    out
}
