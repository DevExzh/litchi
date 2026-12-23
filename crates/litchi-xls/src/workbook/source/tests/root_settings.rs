//! Read bounds for workbook metadata through a positional owner.

use super::{Arc, RecordingSource, SourceBackedWorkbook, erased};
use crate::{CalculationMode, Package};

#[test]
fn reading_workbook_settings_only_fetches_the_first_sheet_prefix() {
    let mut builder = crate::Builder::new();
    for index in 0..16 {
        let sheet = builder.add_worksheet(&format!("Sheet{index}")).unwrap();
        for row in 0..128 {
            builder.write_number(sheet, row, 0, 2.0).unwrap();
        }
    }
    let source = Arc::new(RecordingSource::new(
        builder.build().unwrap().to_bytes().unwrap(),
    ));
    let reader = SourceBackedWorkbook::from_read_at(erased(&source)).unwrap();
    let book = Package::from_source(reader).unwrap();
    source.take();
    let settings = book.workbook_settings().unwrap();
    assert_eq!(settings.mode, Some(CalculationMode::Automatic));
    assert_eq!(settings.active_tab, Some(0));
    let (reads, _) = source.take();
    let bytes: usize = reads.iter().map(|(_, n)| n).sum();
    assert!(bytes <= 1024, "unexpected reads: {reads:?}");
}
