//! Excel table headings stored both as cell text and as column names.

/// A formula cannot name a column.
pub const FORMULA: &str = "a table heading is text and cannot hold a formula";
/// Column names are unique within their table.
pub const DUPLICATE: &str = "another column of the table already has this name";

/// Check a caption before replacing a table heading.
///
/// # Errors
/// Returns the Excel constraint the proposed text would violate.
pub fn check(text: &str) -> Result<(), &'static str> {
    if text.is_empty() {
        return Err("a table heading cannot be empty");
    }
    if text.encode_utf16().count() > 255 {
        return Err("a table heading has at most 255 characters");
    }
    Ok(())
}
