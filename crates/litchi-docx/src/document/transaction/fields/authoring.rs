//! Construct field runs for insertion into a paragraph.

use super::{Refusal, Result, check_text, escape, refused, text_run};

pub(super) fn field_markup(
    prefix: &str,
    properties: &[u8],
    instruction: &str,
    result: Option<&str>,
) -> Result<Vec<u8>> {
    check_text(instruction).map_err(|reason| refused(0, reason))?;
    if instruction.trim().is_empty() {
        return Err(refused(0, Refusal::InvalidPropertyValue));
    }
    let properties = String::from_utf8_lossy(properties);
    let marker = |kind: &str| {
        format!(
            "<{prefix}r>{properties}<{prefix}fldChar {prefix}fldCharType=\"{kind}\"/></{prefix}r>"
        )
    };
    let mut out = marker("begin");
    out.push_str(&format!(
        "<{prefix}r>{properties}<{prefix}instrText xml:space=\"preserve\">"
    ));
    escape(&mut out, instruction);
    out.push_str(&format!("</{prefix}instrText></{prefix}r>"));
    out.push_str(&marker("separate"));
    if let Some(result) = result.filter(|result| !result.is_empty()) {
        check_text(result).map_err(|reason| refused(0, reason))?;
        out.push_str(&text_run(prefix, properties.as_bytes(), result));
    }
    out.push_str(&marker("end"));
    Ok(out.into_bytes())
}
