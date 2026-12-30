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
