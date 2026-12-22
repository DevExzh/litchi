//! Effective Excel number-format codes for the formatted cell projection.
use litchi_sheet::number_format::builtin;

#[cfg(feature = "xls")]
pub(crate) fn xls(styles: &litchi_xls::Formatting, xf: u16) -> &str {
    xls_code(styles, styles.resolved_cell_format(xf))
}

#[cfg(feature = "xls")]
pub(crate) fn xls_code<'a>(
    styles: &'a litchi_xls::Formatting,
    format: Option<&litchi_xls::ExtendedFormat>,
) -> &'a str {
    // A BIFF cell uses its XF's number format when it differs from its
    // parent style, including files that omit the format application flag.
    let id = format.map_or(0, litchi_xls::ExtendedFormat::number_format_id);
    styles
        .number_format(id)
        .map(litchi_xls::NumberFormat::code)
        .or_else(|| builtin(u32::from(id)))
        .unwrap_or("General")
}

#[cfg(feature = "xlsx")]
pub(crate) fn xlsx(format: Option<&litchi_xlsx::style::Format>) -> &str {
    let Some(format) = format else {
        return "General";
    };
    let number = format.number_format();
    if number.is_declared() {
        return number.code().unwrap_or("General");
    }
    builtin(litchi_xlsx::style::cell_format::raw::number_format_id(
        &number,
    ))
    .or_else(|| number.code())
    .unwrap_or("General")
}

#[cfg(feature = "xlsb")]
pub(crate) fn xlsb(id: u32, code: Option<&str>) -> &str {
    code.or_else(|| builtin(id)).unwrap_or("General")
}
