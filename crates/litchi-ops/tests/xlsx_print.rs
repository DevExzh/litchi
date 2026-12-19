//! Print settings through both Excel package adapters.
#![cfg(all(feature = "xlsx", feature = "xlsb"))]

use litchi_core::FileFormat;
use litchi_ops::transaction::SemanticLimits;
use litchi_ops::{
    BatchItem, BatchMode, Code, EditOptions, File, Key, OpenOptions, PropValue, Props, SourceMode,
    props,
};

const SHEET: &str = "/sheet[1]";
const FORMATS: [FileFormat; 2] = [FileFormat::Xlsx, FileFormat::Xlsb];

fn property(file: &File, key: &str) -> Option<String> {
    file.get(SHEET)
        .unwrap()
        .view()
        .format()
        .unwrap()
        .find(|p| p.key() == key)
        .map(|p| p.value().to_string())
}

fn reopen(file: &File, mode: SourceMode) -> File {
    litchi_ops::open_bytes_with(
        file.to_bytes().unwrap(),
        &OpenOptions::new().source_mode(mode),
    )
    .unwrap()
}

fn change() -> Props<'static> {
    Props::new()
        .with(
            Key::wire("header"),
            "&LQuarterly <sales>&CProfit && loss&R&D",
        )
        .with(Key::wire("footer"), "&CPage &P of &N")
        .with(Key::wire("orientation"), "landscape")
}

#[test]
fn printed_sections_round_trip_on_both_owners_and_preserve_unassigned_text() {
    for format in FORMATS {
        let original = litchi_ops::create(format).unwrap();
        let before = original.to_bytes().unwrap();
        let changed = original.set(SHEET, change()).unwrap();
        assert_eq!(original.to_bytes().unwrap(), before);
        assert_eq!(property(&original, "header"), None);
        for mode in [SourceMode::Auto, SourceMode::Eager] {
            let file = reopen(&changed, mode);
            assert_eq!(
                property(&file, "header").as_deref(),
                Some("&LQuarterly <sales>&CProfit && loss&R&D")
            );
            assert_eq!(
                property(&file, "footer").as_deref(),
                Some("&CPage &P of &N")
            );
            assert_eq!(property(&file, "orientation").as_deref(), Some("landscape"));
            let before = file.to_bytes().unwrap();
            let same = file.set(SHEET, change()).unwrap();
            assert_eq!(same.to_bytes().unwrap(), before);
            let cleared = file.set(SHEET, props!{
                Key::wire("header") => PropValue::Null, Key::wire("orientation") => "portrait"
            }).unwrap();
            let cleared = reopen(&cleared, mode);
            assert_eq!(property(&cleared, "header"), None);
            assert_eq!(
                property(&cleared, "orientation").as_deref(),
                Some("portrait")
            );
            assert_eq!(property(&cleared, "footer"), property(&file, "footer"));
        }
    }
}

#[test]
fn print_changes_are_atomic_and_bounded() {
    for format in FORMATS {
        let source = litchi_ops::create(format).unwrap();
        let before = source.to_bytes().unwrap();
        let tx = source.edit(|e| e.set(SHEET, change())).unwrap();
        let retained = tx.diagnostics().snapshot_bytes();
        assert!(retained > 1);
        for cap in [retained, retained - 1] {
            let limits = SemanticLimits::builder()
                .max_snapshot_bytes(cap)
                .unwrap()
                .build()
                .unwrap();
            let result = source
                .edit_with_options(EditOptions::new().semantic_limits(limits), |edit| {
                    edit.set(SHEET, change())
                });
            if cap == retained {
                result.unwrap();
            } else {
                assert_eq!(result.unwrap_err().code(), Code::LimitExceeded);
            }
        }
        let mut item = BatchItem::new("set");
        item.path = Some(SHEET.into());
        item.props = Some(change());
        let batch = source.batch(&[item], BatchMode::Atomic).unwrap();
        for key in ["orientation", "header", "footer"] {
            assert_eq!(property(batch.file(), key), property(tx.file(), key));
        }
        for invalid in ["LANDSCAPE", " portrait", "portrait ", "1", ""] {
            let result = source.set(
                SHEET,
                props! {Key::wire("header") => "valid", Key::wire("orientation") => invalid},
            );
            assert_eq!(result.unwrap_err().code(), Code::InvalidValue);
        }
        for invalid in ["&G", "\0", "_x0001_", &"📝".repeat(128)] {
            let result = source.set(
                SHEET,
                props! {Key::wire("orientation") => "portrait", Key::wire("footer") => invalid},
            );
            assert_eq!(result.unwrap_err().code(), Code::InvalidValue);
        }
        let duplicate = Props::new()
            .with(Key::wire("header"), "a")
            .with(Key::wire("HEADER"), "b");
        assert!(source.set(SHEET, duplicate).is_err());
        assert!(
            source
                .set(
                    SHEET,
                    props! {Key::wire("header") => "a", Key::wire("unknown") => "b"}
                )
                .is_err()
        );
        assert_eq!(source.to_bytes().unwrap(), before);
    }
}

#[test]
fn multiline_headers_allow_literal_ampersands_but_never_replace_pictures() {
    for (format, bytes) in [
        (
            FileFormat::Xlsb,
            include_bytes!("../../../test-data/microsoft-office/excel/excel-metadata.xlsb")
                .as_slice(),
        ),
        (
            FileFormat::Xlsx,
            include_bytes!("../../../test-data/microsoft-office/excel/excel-metadata.xlsx")
                .as_slice(),
        ),
    ] {
        let source = litchi_ops::create(format).unwrap();
        let literal = "&LResearch &&Growth\nSecond line&CPage &P";
        let edited = source
            .set(SHEET, props! { Key::wire("header") => literal })
            .unwrap();
        let saved = reopen(&edited, SourceMode::Eager);
        assert_eq!(property(&saved, "header").as_deref(), Some(literal));
        let replaced = saved
            .set(SHEET, props! { Key::wire("header") => "Revised" })
            .unwrap();
        assert_eq!(property(&replaced, "header").as_deref(), Some("Revised"));
        let pictures = litchi_ops::open_bytes(bytes.to_vec()).unwrap();
        for field in ["header", "footer"] {
            let result = pictures.set("/sheet[5]", props! { Key::wire(field) => literal });
            assert!(result.is_err(), "{format:?} {field}");
        }
        assert_eq!(pictures.to_bytes().unwrap(), bytes);
    }
}

#[test]
fn changing_the_orientation_keeps_the_starting_page_of_an_excel_footer() {
    for (format, input) in [
        (
            FileFormat::Xlsb,
            include_bytes!(
                "../../../test-data/microsoft-office/excel/excel-interaction-print.xlsb"
            )
            .as_slice(),
        ),
        (
            FileFormat::Xlsx,
            include_bytes!(
                "../../../test-data/microsoft-office/excel/excel-interaction-print.xlsx"
            )
            .as_slice(),
        ),
    ] {
        let file = litchi_ops::open_bytes(input.to_vec()).unwrap();
        let edited = file
            .set(
                SHEET,
                Props::new().with(Key::wire("orientation"), "portrait"),
            )
            .unwrap();
        assert_eq!(
            property(&edited, "orientation").as_deref(),
            Some("portrait")
        );
        assert_eq!(property(&edited, "footer"), property(&file, "footer"));
        let bytes = edited.to_bytes().unwrap();
        if format == FileFormat::Xlsb {
            let package = litchi_xlsb::Package::from_bytes(&bytes).unwrap();
            let fields = package
                .workbook()
                .unwrap()
                .sheet_features(0, litchi_xlsb::sheet::FeatureSet::PAGE_SETUP)
                .unwrap();
            assert_eq!(fields.starting_page_number, Some(3));
        } else {
            let package = litchi_xlsx::Package::from_bytes(&bytes).unwrap();
            let sheet = package.workbook_ref().sheet(0usize).unwrap().unwrap();
            let setup = sheet.page_setup().unwrap().unwrap();
            assert_eq!(setup.use_first_page, Some(true));
            assert_eq!(setup.first_page.unwrap().get(), 3);
        }
    }
}

#[test]
fn excel_print_records_survive_unrelated_alternate_content_and_custom_views() {
    for input in [
        include_bytes!("../../../test-data/microsoft-office/excel/excel-interaction-print.xlsb")
            .as_slice(),
        include_bytes!("../../../test-data/microsoft-office/excel/excel-date1904-breaks.xlsb")
            .as_slice(),
        include_bytes!("../../../test-data/microsoft-office/excel/excel-interaction-print.xlsx")
            .as_slice(),
        include_bytes!("../../../test-data/microsoft-office/excel/excel-date1904-breaks.xlsx")
            .as_slice(),
    ] {
        let file = litchi_ops::open_bytes(input.to_vec()).unwrap();
        let edited = file.set(SHEET, change()).unwrap();
        for mode in [SourceMode::Auto, SourceMode::Eager] {
            let read = reopen(&edited, mode);
            assert_eq!(property(&read, "orientation").as_deref(), Some("landscape"));
            assert_eq!(
                property(&read, "footer").as_deref(),
                Some("&CPage &P of &N")
            );
            assert_eq!(read.text().unwrap(), file.text().unwrap());
            assert_eq!(property(&read, "printArea"), property(&file, "printArea"));
        }
    }
}
