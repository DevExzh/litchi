use litchi_xls::{formula_metadata::Range, writer::Builder};

#[test]
fn first_occupied_array_cell_is_in_row_order() {
    for _ in 0..32 {
        let mut book = Builder::new();
        let sheet = book.add_worksheet("S").unwrap();
        book.write_number(sheet, 1, 1, 8.).unwrap();
        book.write_number(sheet, 0, 0, 7.).unwrap();
        let error = book
            .write_array_formula(sheet, Range::try_new(0, 0, 1, 1).unwrap(), "A1+1")
            .unwrap_err();
        assert!(error.to_string().contains("(0, 0)"), "{error}");
    }
}
