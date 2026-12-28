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

#[test]
fn only_ascii_space_is_ignored_around_numbers() {
    // Unicode White_Space, including the line and paragraph separators.
    let whitespace = [
        '\t', '\n', '\u{000b}', '\u{000c}', '\r', ' ', '\u{0085}', '\u{00a0}', '\u{1680}',
        '\u{2000}', '\u{2001}', '\u{2002}', '\u{2003}', '\u{2004}', '\u{2005}', '\u{2006}',
        '\u{2007}', '\u{2008}', '\u{2009}', '\u{200a}', '\u{2028}', '\u{2029}', '\u{202f}',
        '\u{205f}', '\u{3000}',
    ];
    let book = TestEngine::new();
    book.set_cell("Data", 1, 2, Int(7));
    for space in whitespace {
        for (input, target) in [
            (format!("{space}5"), 5),
            (format!("5{space}"), 5),
            (format!("5{space}5"), 55),
        ] {
            let numeric = space == ' ' && target == 5;
            book.set_cell("Data", 1, 1, text(&input));
            book.set_cell("Data", 1, 3, Int(target));
            let value = if numeric { Float(5.) } else { error("#VALUE!") };
            check(
                &book,
                &[
                    ("VALUE(A1)", value.clone()),
                    ("A1+0", value),
                    ("COUNTIF(A1,C1)", Int(i64::from(numeric))),
                    ("SUMIF(A1,C1,B1)", Float(if numeric { 7. } else { 0. })),
                    (
                        r#"TEXT(A1,"0.00")"#,
                        text(if numeric { "5.00" } else { &input }),
                    ),
                ],
            );
        }
    }
}

#[test]
fn nonbreaking_space_remains_in_formatted_numbers_and_dates() {
    let book = TestEngine::new();
    book.add_range("Data", 1, 2, 3, 1, vec![Int(1234), Int(-5), Int(45293)]);
    for input in [
        "\u{a0}1,234",
        "(5)\u{a0}",
        "1/2/2024\u{a0}",
        "\u{a0}Jan 5",
        "5 Jan\t",
        "1/\t2/2024",
        "12:30\n",
        "(\u{a0}5)",
        "$\t5",
        "5\u{2003}%",
        "%\u{3000}5",
        "(5\u{a0}%)",
    ] {
        book.set_cell("Data", 1, 1, text(input));
        check(
            &book,
            &[
                ("VALUE(A1)", error("#VALUE!")),
                ("COUNTIF(B1:B3,A1)", Int(0)),
                ("SUMIF(B1:B3,A1)", Float(0.)),
                (r#"TEXT(A1,"0.00")"#, text(input)),
            ],
        );
    }
}
