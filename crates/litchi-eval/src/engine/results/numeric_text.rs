use super::{Float, Int, TestEngine, check, error, text};

#[test]
fn space_separated_numbers_are_text_not_month_and_day() {
    let book = TestEngine::new();
    for (row, s) in ["3 4", "12 5", "1 2", "10 12", "31 12", "3 4 ", "1/2/2024"]
        .iter()
        .enumerate()
    {
        book.set_cell("Data", row as u32 + 1, 1, text(s));
    }
    book.add_range("Data", 1, 2, 7, 1, (1..=7).map(Int).collect());
    check(
        &book,
        &[
            (r#"COUNT("3 4","12 5","1 2","10 12","31 12")"#, Int(0)),
            (r#"VALUE("3 4")"#, error("#VALUE!")),
            ("A1+0", error("#VALUE!")),
            (r#"TEXT(A1,"@")"#, text("3 4")),
            (r#"COUNTIF(A1:A7,"3 4")"#, Int(1)),
            (r#"COUNTIF(A1:A7,"=3 4")"#, Int(1)),
            (r#"COUNTIF(A1:A7,"1 2")"#, Int(1)),
            ("SUMIF(A1:A7,A3,B1:B7)", Float(3.0)),
            (r#"SUMIF(A1:A7,"3 4",B1:B7)"#, Float(1.0)),
            (r#"COUNT("5 jan","Jan 5","1/2","1-2","1 1/2")"#, Int(5)),
        ],
    );
}
