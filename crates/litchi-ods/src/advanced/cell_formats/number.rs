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
];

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
