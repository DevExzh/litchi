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
            let text = date::input(&text, "type")?;
            if let Some((kind, serial)) = date::serial(&text, file.is_1904_date_system()) {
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
            super::content::number(&text).ok_or_else(invalid)?
        },
        _ => return Err(invalid()),
    };
    *format = (serial >= 0.0).then(|| DateFormat::number(serial));
    Ok(Number(serial))
}

/// Look up the original XF before writing. A worksheet too large for the
/// semantic cache would otherwise be parsed again at every coordinate.
pub(super) fn resolve<'a>(
    package: &'a litchi_xlsb::Package,
    edit: &mut super::NativeCellEdit,
    at: Reference,
    kind: DateFormat,
) -> Result<Format<'a>> {
    let (xf, inherited) = edit.current_style(at).map_err(super::native_error)?;
    let styles = super::super::projection(package)?.styles();
    let code = match styles.get_cell_format(xf.get() as usize) {
        Some(xf) if xf.num_fmt_id != 0 => styles
            .get_num_fmt(xf.num_fmt_id)
            .or_else(|| litchi_sheet::number_format::builtin(xf.num_fmt_id))
            .unwrap_or(""),
        _ => "General",
    };
    let apply = kind
        .default_for(code)
        .or_else(|| (inherited && !code.is_empty()).then_some(code));
    Ok(Format {
        display: apply.unwrap_or(code),
        apply,
    })
}

pub(super) struct Format<'a> {
    pub display: &'a str,
    pub apply: Option<&'a str>,
}

#[cfg(test)]
mod tests {
    use crate::{BatchItem, BatchMode, File, Props, create, import::Options};
    use litchi_core::FileFormat;

    #[test]
    fn date_writes_do_not_rebuild_a_large_sheet() {
        let data = "1,2,3,4,5,6,7,8,9,10\n".repeat(5_000);
        let file = create(FileFormat::Xlsb)
            .unwrap()
            .import("/Sheet1", data.as_bytes(), &Options::csv())
            .unwrap()
            .into_file();
        let File::Xlsb(handle) = &file else {
            unreachable!()
        };
        let owner = handle.editor().unwrap();
        let book = owner.workbook().unwrap();
        let builds = || book.semantic_cache_diagnostics().builds;
        let dates = || Props::from_wire([("value", "2024-03-05"), ("type", "date")]);
        let check = |label: &str, write: &dyn Fn()| {
            let before = builds();
            write();
            assert!(
                builds() - before <= 1,
                "{label} rebuilt the source sheet {} times",
                builds() - before
            );
        };
        check("short range", &|| {
            file.set("/Sheet1/L1:L4", dates()).unwrap();
        });
        check("import", &|| {
            let csv = "2024-03-05\n".repeat(1_000);
            let import = file
                .import("/Sheet1/L1", csv.as_bytes(), &Options::csv())
                .unwrap();
            assert_eq!(import.value().dates(), 1_000);
        });
        check("batch", &|| {
            let items: Vec<_> = (1..=100)
                .map(|row| {
                    let mut item = BatchItem::new("set");
                    item.path = Some(format!("/Sheet1/L{row}").into());
                    item.props = Some(dates());
                    item
                })
                .collect();
            file.batch(&items, BatchMode::Atomic).unwrap();
        });
        check("range", &|| {
            file.set("/Sheet1/L1:L5000", dates()).unwrap();
        });
        check("retype", &|| {
            file.set("/Sheet1/A1:A5000", Props::from_wire([("type", "date")]))
                .unwrap();
        });
    }
}
