//! Construct field runs for insertion into a paragraph.

use super::{
    Edit, ElementPath, Position, Refusal, Result, check_text, escape, qualifier, refused, text_run,
};
use crate::document::RunAnchor;
use crate::properties::VerticalAlign;

/// Run formatting and recalculation policy for an inserted field.
#[derive(Clone, Copy, Debug, Default)]
pub struct FieldOptions {
    /// Prevent automatic recalculation (`w:fldLock` on the begin marker).
    pub locked: bool,
    /// Vertical placement of all runs, including the cached result.
    pub vertical_align: Option<VerticalAlign>,
}

impl Edit {
    /// Insert a formatted complex field. See [`Self::insert_field_at`].
    ///
    /// # Errors
    /// Returns an error for invalid field text or an invalid insertion point.
    pub fn insert_formatted_field_at(
        &mut self,
        paragraph: &ElementPath,
        at: Option<Position>,
        instruction: &str,
        result: Option<&str>,
        options: FieldOptions,
    ) -> Result<Position> {
        self.insert_anchored_field(paragraph, at.into(), instruction, result, options)
    }

    /// As [`Self::insert_formatted_field_at`], with either side of a run as the anchor.
    ///
    /// # Errors
    /// Returns the same errors as [`Self::insert_formatted_field_at`].
    #[doc(hidden)]
    pub fn insert_anchored_field(
        &mut self,
        paragraph: &ElementPath,
        at: RunAnchor,
        instruction: &str,
        result: Option<&str>,
        options: FieldOptions,
    ) -> Result<Position> {
        self.insert_run_markup_at(paragraph, at, |prefix| {
            field_markup(&qualifier(prefix), options, instruction, result)
        })
    }
}

fn field_markup(
    prefix: &str,
    options: FieldOptions,
    instruction: &str,
    result: Option<&str>,
) -> Result<Vec<u8>> {
    check_text(instruction).map_err(|reason| refused(0, reason))?;
    if instruction.trim().is_empty() {
        return Err(refused(0, Refusal::InvalidPropertyValue));
    }
    let properties = options.vertical_align.map_or_else(String::new, |align| {
        format!(
            r#"<{prefix}rPr><{prefix}vertAlign {prefix}val="{}"/></{prefix}rPr>"#,
            align.as_str()
        )
    });
    let marker = |kind: &str| {
        let lock = if kind == "begin" && options.locked {
            format!(" {prefix}fldLock=\"true\"")
        } else {
            String::new()
        };
        format!(
            "<{prefix}r>{properties}<{prefix}fldChar {prefix}fldCharType=\"{kind}\"{lock}/></{prefix}r>"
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
