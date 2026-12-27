//! Exercise each registered function independently of the formula parser.

use crate::engine::{registry::FUNCTION_MAP, test_helpers::TestEngine};
use crate::parser::parse_expression;
use litchi_core::sheet::CellValue;
use rand::{RngExt, SeedableRng, rngs::SmallRng};

#[test]
fn small_irregular_arguments_do_not_panic() {
    let book = TestEngine::new();
    book.set_cell("Data", 1, 1, CellValue::Int(1));
    book.set_cell("Data", 2, 1, CellValue::Int(2));
    let mut rng = SmallRng::seed_from_u64(574);
    let choices = [
        "-1", "0", "0.5", "1", "2", "3", "TRUE", "FALSE", "NA()", r#""""#, r#""π""#, "A1", "A1:A1",
        "A1:A2", "B1", "B1:B2", "A1:B2",
    ]
    .map(|s| parse_expression("Data", s).unwrap());
    let mut failures = Vec::new();
    for (name, function) in FUNCTION_MAP.entries() {
        for count in 0..=7 {
            for _ in 0..64 {
                let args = (0..count)
                    .map(|_| choices[rng.random_range(0..choices.len())].clone())
                    .collect::<Vec<_>>();
                if std::panic::catch_unwind(std::panic::AssertUnwindSafe(|| {
                    let _ = function(book.ctx(), "Data", &args);
                }))
                .is_err()
                {
                    failures.push(format!("{name} {args:?}"));
                    break;
                }
            }
        }
    }
    assert!(failures.is_empty(), "{failures:#?}");
}

#[test]
fn negative_binomial_needs_at_least_one_success() {
    let book = TestEngine::new();
    for formula in ["NEGBINOM.DIST(2,0,0.5,TRUE)", "NEGBINOMDIST(1,0.5,1,1)"] {
        let expr = parse_expression("Data", formula).unwrap();
        let result = crate::engine::evaluate_expression(book.ctx(), "Data", &expr).unwrap();
        assert_eq!(result, CellValue::Error("#NUM!".into()), "{formula}");
    }
}

#[test]
fn overflowing_distributions_do_not_pass_nan_to_statrs() {
    use crate::engine::evaluate_expression;
    let book = TestEngine::new();
    book.set_cell("Data", 1, 1, CellValue::Float(1e308));
    book.set_cell("Data", 2, 1, CellValue::Float(-1e308));
    let eval = |f| evaluate_expression(book.ctx(), "Data", &parse_expression("Data", f).unwrap());
    for formula in ["FTEST(A1:A2,A1:A2)", "TTEST(A1:A2,A1:A2,2,2)"] {
        assert_eq!(
            eval(formula),
            Ok(CellValue::Error("#NUM!".into())),
            "{formula}"
        );
    }
    for formula in [
        "F.DIST(A1,3,3,TRUE)",
        "F.DIST.RT(A1,3,3)",
        "BETA.DIST(A1,2,2,TRUE,A2,A1)",
    ] {
        assert_eq!(eval(formula), Err(crate::UNSUPPORTED_FORMULA), "{formula}");
    }
}

#[test]
fn ftest_keeps_errors_from_either_sample() {
    let book = TestEngine::new();
    book.add_range(
        "Data",
        1,
        1,
        3,
        1,
        vec![
            CellValue::Int(1),
            CellValue::Error("#N/A".into()),
            CellValue::Int(2),
        ],
    );
    for formula in ["FTEST(A1:A3,B1:B3)", "F.TEST(B1:B3,A1:A3)"] {
        let expr = parse_expression("Data", formula).unwrap();
        let value = crate::engine::evaluate_expression(book.ctx(), "Data", &expr).unwrap();
        assert_eq!(value, CellValue::Error("#N/A".into()), "{formula}");
    }
}
