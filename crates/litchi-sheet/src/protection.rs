//! The 16-bit verifier of worksheet and workbook protection passwords.

/// The legacy verifier that Excel stores for a protection password
/// ([ECMA-376] Part 4, 14.7.1); 0 for an empty password.
///
/// The verifier depends on the code page for other than ASCII text, so
/// callers admit ASCII only.
///
/// ```
/// assert_eq!(litchi_sheet::protection::verifier("password"), 0x83AF);
/// assert_eq!(litchi_sheet::protection::verifier(""), 0);
/// ```
#[must_use]
pub fn verifier(password: &str) -> u16 {
    let bytes = password.as_bytes();
    if bytes.is_empty() {
        return 0;
    }
    let rotate = |hash: u16| ((hash << 1) & 0x7FFF) | ((hash >> 14) & 1);
    let hash = bytes
        .iter()
        .rev()
        .fold(0, |hash, &byte| rotate(hash) ^ u16::from(byte));
    rotate(hash) ^ (bytes.len() as u16) ^ 0xCE4B
}
