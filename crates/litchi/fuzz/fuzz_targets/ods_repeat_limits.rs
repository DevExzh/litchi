#![no_main]

//! OpenDocument spreadsheets whose row and column repeat counts sit around
//! the spreadsheet maxima and the reader's logical maxima.

#[path = "../../../soapberry-zip/fuzz/fuzz_targets/structure/budget.rs"]
mod budget;

use libfuzzer_sys::{
    arbitrary::{Result, Unstructured},
    fuzz_target,
};
use litchi::{OpenOptions, open_bytes_with};
use soapberry_zip::office::StreamingArchiveWriter;

#[global_allocator]
static ALLOCATOR: budget::Counting = budget::Counting;

fn ods_repeats(u: &mut Unstructured<'_>) -> Result<()> {
    // Values around the spreadsheet maxima and the reader's logical maxima.
    let near = |u: &mut Unstructured<'_>, maxima: [u64; 2]| -> Result<u64> {
        let max = *u.choose(&maxima)?;
        Ok(match u.int_in_range(0..=4)? {
            0 => u.int_in_range(1..=4)?,
            1 => max - 1,
            2 => max,
            3 => max + 1,
            _ => *u.choose(&[u64::from(u32::MAX), u64::MAX, 1 << 40])?,
        })
    };
    let rows = near(u, [1 << 20, 1 << 24])?;
    let columns = near(u, [1 << 14, 1 << 20])?;
    let filled = u.arbitrary::<bool>()?;
    let cell = if filled {
        r#"<table:table-cell office:value-type="float" office:value="1"><text:p>1</text:p></table:table-cell>"#
    } else {
        "<table:table-cell/>"
    };
    let repeated_cell = cell.replacen(
        "<table:table-cell",
        &format!(r#"<table:table-cell table:number-columns-repeated="{columns}""#),
        1,
    );
    let xml = format!(
        r#"<office:document-content xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" office:version="1.2"><office:body><office:spreadsheet><table:table table:name="Grid"><table:table-row table:number-rows-repeated="{rows}">{repeated_cell}</table:table-row><table:table-row>{cell}</table:table-row></table:table></office:spreadsheet></office:body></office:document-content>"#
    );
    let mut zip = StreamingArchiveWriter::new(Default::default());
    zip.write_stored(
        "mimetype",
        b"application/vnd.oasis.opendocument.spreadsheet",
    )
    .unwrap();
    zip.write_deflated("content.xml", xml.as_bytes()).unwrap();
    zip.write_deflated("META-INF/manifest.xml", br#"<manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0" manifest:version="1.2"><manifest:file-entry manifest:full-path="/" manifest:media-type="application/vnd.oasis.opendocument.spreadsheet"/><manifest:file-entry manifest:full-path="content.xml" manifest:media-type="text/xml"/></manifest:manifest>"#).unwrap();
    let bytes = zip.finish_to_bytes().unwrap();
    if let Ok(package) = litchi::ods::Package::from_bytes(&bytes) {
        if let Ok(workbook) = package.workbook() {
            if let Some(sheet) = workbook.sheet("Grid") {
                assert!(
                    sheet.logical_row_count() <= 1 << 24,
                    "rows {}",
                    sheet.logical_row_count()
                );
                assert!(
                    sheet.logical_column_count() <= 1 << 20,
                    "columns {}",
                    sheet.logical_column_count()
                );
            }
        }
    }
    // Reading stops at the text: converting millions of repeated rows would
    // only measure the writer's output ceiling.
    if let Ok(file) = open_bytes_with(bytes.as_slice(), &OpenOptions::new()) {
        let _ = file.text();
    }
    Ok(())
}

fuzz_target!(|data: &[u8]| {
    let mut u = Unstructured::new(data);
    budget::within(512 << 20, "repeat counts", || {
        let _ = ods_repeats(&mut u);
    });
});
