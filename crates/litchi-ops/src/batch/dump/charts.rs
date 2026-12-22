//! Warnings for chart frames left out of workbook dumps.
use super::{Code, Error, File, FileFormat, Out};

pub(super) fn warn_skipped(out: &mut Out, file: &File, format: FileFormat) {
    // Chart frames are omitted from the grid walk. Check the first frame
    // per sheet separately, without requiring chart data to be readable.
    if matches!(format, FileFormat::Xlsx | FileFormat::Xlsb)
        && let Ok(charts) = file.query("chart")
    {
        for chart in charts.flatten() {
            if let Some(sheet) = chart
                .positional_path()
                .to_string()
                .strip_suffix("/chart[1]")
            {
                out.warnings.push(Error::new(
                    Code::UnsupportedElement,
                    format!("dump skipped charts on {sheet}"),
                ));
            }
        }
    }
}
