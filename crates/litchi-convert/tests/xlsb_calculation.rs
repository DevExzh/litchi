//! Full calculation requests survive XLSB to XLSX conversion.
#![cfg(feature = "sheet")]

use litchi_convert::{FileFormat, Options, convert};
use litchi_xlsb::{
    builder::{Builder, Worksheet},
    calc::{Mode, Opts},
};

#[test]
fn full_calculation_on_load_is_independent_of_manual_mode() {
    for enabled in [false, true] {
        let mut source = Builder::new();
        source.add_worksheet(Worksheet::new("Sheet"));
        source
            .calc_mut()
            .set_mode(Mode::Manual)
            .set_opt(Opts::FULL_ON_LOAD, enabled)
            .unwrap();
        let mut buffer = std::io::Cursor::new(Vec::new());
        source.build().unwrap().write_to(&mut buffer).unwrap();
        let output = convert(buffer.get_ref(), FileFormat::Xlsx, &Options::new()).unwrap();
        let result = litchi_xlsx::Package::from_bytes(&output.output).unwrap();
        let metadata = result.workbook_ref().calculation_metadata().unwrap();
        let properties = metadata.properties().unwrap();
        assert_eq!(properties.full_calculation_on_load(), enabled);
        assert_eq!(
            properties.calculation_mode(),
            litchi_xlsx::calculation_properties::Mode::Manual
        );
    }
}

#[test]
fn xlsx_requests_full_calculation_in_both_binary_formats() {
    for target in [FileFormat::Xlsb, FileFormat::Xls] {
        for enabled in [false, true] {
            let mut source = Builder::new();
            source.add_worksheet(Worksheet::new("Data"));
            source.add_worksheet(Worksheet::new("Total"));
            source
                .calc_mut()
                .set_opt(Opts::FULL_ON_LOAD, enabled)
                .unwrap();
            let mut buffer = std::io::Cursor::new(Vec::new());
            source.build().unwrap().write_to(&mut buffer).unwrap();
            let xml = convert(buffer.get_ref(), FileFormat::Xlsx, &Options::new()).unwrap();
            let output = convert(&xml.output, target, &Options::new()).unwrap();
            if target == FileFormat::Xlsb {
                let book = litchi_xlsb::Package::from_bytes(&output.output).unwrap();
                assert_eq!(
                    book.workbook()
                        .unwrap()
                        .calc()
                        .opts()
                        .contains(Opts::FULL_ON_LOAD),
                    enabled
                );
            } else {
                let book = litchi_xls::Package::from_bytes(&output.output).unwrap();
                let reader = book.reader_ref().unwrap();
                for i in 0..2 {
                    assert_eq!(
                        reader
                            .xls_worksheet(i)
                            .unwrap()
                            .calculation()
                            .formulas_pending_recalculation(),
                        enabled
                    );
                }
            }
        }
    }
}
