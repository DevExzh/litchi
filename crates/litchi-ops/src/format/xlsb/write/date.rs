//! BIFF12 stores dates as numbers interpreted in the workbook calendar.
use super::{NativeScalar, Reference, Result, Xlsb, cell::invalid_cell_value};
use crate::format::workbook::{
    cell_type,
    date::{self, DateFormat},
};
use litchi_core::sheet::WorkbookTrait as _;

pub(super) fn convert(
    file: &Xlsb,
    value: NativeScalar,
    format: &mut Option<DateFormat>,
) -> Result<NativeScalar> {
    use NativeScalar::{Number, Text};
    let invalid = || invalid_cell_value("type", cell_type::DATE);
    let serial = match value {
        Number(n) => n,
        Text(text) => {
            let text = text.trim();
            if let Some((kind, serial)) = date::serial(text, file.is_1904_date_system()) {
                let serial = serial.ok_or_else(|| {
                    crate::Error::new(
                        crate::Code::UnsupportedProperty,
                        "the date precedes the workbook date system",
                    )
                    .with_property_wire("type")
                    .with_format(litchi_core::FileFormat::Xlsb)
                })?;
                *format = Some(kind);
                return Ok(Number(serial));
            }
            super::content::number(text).ok_or_else(invalid)?
        },
        _ => return Err(invalid()),
    };
    *format = Some(DateFormat::number(serial));
    Ok(Number(serial))
}

pub(super) fn default_code(
    package: &litchi_xlsb::Package,
    sheet: usize,
    at: Reference,
    kind: DateFormat,
) -> Result<Option<&'static str>> {
    let book = super::super::projection(package)?;
    let grid = book.grid(sheet)?;
    let xf = grid
        .as_ref()
        .and_then(|g| g.worksheet().get_cell(at.row(), at.column()))
        .map_or(0, |cell| cell.style_id() as usize);
    let styles = book.styles();
    let code = match styles.get_cell_format(xf) {
        Some(xf) if xf.num_fmt_id != 0 => styles.get_num_fmt(xf.num_fmt_id).unwrap_or(""),
        _ => "General",
    };
    Ok(kind.default_for(code))
}
