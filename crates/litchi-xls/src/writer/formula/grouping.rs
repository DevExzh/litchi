//! Grouping and precedence in the binary formula writers.

use super::{FormulaTokenizer, Ptg, compile_array_formula};
use crate::formula_metadata::{Cell, Range};

#[test]
fn grouped_arithmetic_is_identical_across_formula_owners() {
    let text = "(2+3)*4";
    let expected = [0x1e, 2, 0, 0x1e, 3, 0, 0x03, 0x15, 0x1e, 4, 0, 0x05];
    let mut builder = crate::Builder::new();
    let sheet = builder.add_worksheet("Data").unwrap();
    builder.write_formula(sheet, 0, 0, text).unwrap();
    builder
        .write_shared_formula(
            sheet,
            Range::try_new(1, 0, 2, 0).unwrap(),
            Cell::new(1, 0),
            text,
            &[Cell::new(1, 0), Cell::new(2, 0)],
        )
        .unwrap();
    builder
        .write_array_formula(sheet, Range::try_new(3, 0, 4, 0).unwrap(), text)
        .unwrap();
    let package = builder.build().unwrap();
    let worksheet = package.reader_ref().unwrap().xls_worksheet(0).unwrap();
    assert_eq!(
        worksheet.get_cell(0, 0).unwrap().formula_bytes().unwrap(),
        expected
    );
    assert_eq!(worksheet.shared_formulas()[0].tokens(), expected);
    assert_eq!(
        worksheet.array_formulas().next().unwrap().tokens(),
        expected
    );

    let conditional = crate::writer::ConditionalFormatType::Formula {
        formula: text.into(),
    };
    assert_eq!(conditional.to_biff_payload(None).unwrap().2, expected);
    assert_eq!(
        crate::sheet_features::edit::compile_formula(text).unwrap(),
        expected
    );
}

#[test]
fn grouping_does_not_change_the_operand_class_of_array_references() {
    let encode = |text| compile_array_formula(text, Default::default()).unwrap();
    let area = encode("SUM(A1:B1)");
    let grouped = encode("SUM((A1:B1))");
    assert_eq!(&grouped[..9], &area[..9]);
    assert_eq!(grouped[9], 0x15);
    assert_eq!(&grouped[10..], &area[9..]);
}

#[test]
fn order_and_written_groups_survive_the_cell_text_round_trip() {
    let tokenizer = FormulaTokenizer::new();
    for (input, grouped) in [
        ("2^3^2", "(2^3)^2"),
        ("-A1:B1", "-(A1:B1)"),
        ("-2^2", "(-2)^2"),
        ("2^-3^2", "(2^(-3))^2"),
        ("-2%^2", "((-2)%)^2"),
        ("2^3%*4", "(2^(3%))*4"),
        ("8/4*2", "(8/4)*2"),
        ("3-2+1", "(3-2)+1"),
        ("A1&B1+2&C1", "(A1&(B1+2))&C1"),
        ("A1<=B1<>C1&D1", "(A1<=B1)<>(C1&D1)"),
        ("1=2<3>4>=5", "(((1=2)<3)>4)>=5"),
        ("SUM(A1:B2 B1:C3)", "SUM((A1:B2) (B1:C3))"),
        ("SUM((A1,B1 C1:D2),E1)", "SUM((A1,(B1 (C1:D2))),E1)"),
    ] {
        let bare = tokenizer.compile_cell(input).unwrap();
        let explicit = tokenizer.compile_cell(grouped).unwrap();
        // None of these small literals, references or function IDs contain 0x15.
        let operators = |tokens: &[u8]| {
            tokens
                .iter()
                .copied()
                .filter(|b| *b != 0x15)
                .collect::<Vec<_>>()
        };
        assert_eq!(operators(&bare), operators(&explicit), "{input}");
        for (text, bytes) in [(input, bare), (grouped, explicit)] {
            let rendered = crate::formula::render_cell(&bytes, None).unwrap();
            assert_eq!(rendered.display(), text);
            assert_eq!(tokenizer.compile_cell(rendered.display()).unwrap(), bytes);
        }
    }
    assert_eq!(
        tokenizer.tokenize("-(1+2)%").unwrap(),
        [
            Ptg::Int(1),
            Ptg::Int(2),
            Ptg::Add,
            Ptg::Paren,
            Ptg::UnaryMinus,
            Ptg::Percent
        ]
    );
}

#[test]
fn grouped_array_range_endpoints_remain_references() {
    for expression in ["SUM((A1):B2)", "A1:(B2)", "(A1):(B2)+2"] {
        let tokens = compile_array_formula(expression, Default::default()).unwrap();
        assert!(tokens.contains(&0x15));
        let mut book = crate::Builder::new();
        let sheet = book.add_worksheet("Data").unwrap();
        book.write_array_formula(sheet, Range::try_new(3, 0, 4, 0).unwrap(), expression)
            .unwrap();
    }
}
