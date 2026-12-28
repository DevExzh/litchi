pub(crate) mod choose;
pub(crate) mod helpers;
pub(crate) mod index;
pub(crate) mod matchers;
pub(crate) mod position;
pub(crate) mod reference;
pub(crate) mod table;
pub(crate) mod vector;
pub(crate) mod xlookup;

pub(crate) use choose::{choose_branch, eval_choose};
pub(crate) use index::eval_index;
pub(crate) use matchers::{eval_match, eval_xmatch};
pub(crate) use position::{eval_column, eval_columns, eval_row, eval_rows};
pub(crate) use reference::{eval_address, eval_areas};
pub(crate) use table::{eval_hlookup, eval_vlookup};
pub(crate) use vector::eval_lookup;
pub(crate) use xlookup::{eval_xlookup, xlookup_branch};

#[cfg(test)]
mod tests {
    use litchi_core::sheet::CellValue;

    use crate::engine::evaluate_expression;
    use crate::engine::test_helpers::TestEngine;
    use crate::parser::parse_expression;

    fn text(s: &str) -> CellValue {
        CellValue::String(s.to_string())
    }

    fn error(code: &str) -> CellValue {
        CellValue::Error(code.to_string())
    }

    /// A1:B3 is a vertical table, A10:C11 a horizontal one; D1 holds
    /// #DIV/0!, which the H1:I2 and J12:K13 tables also hold as a key;
    /// E1:F3 has a duplicate key; G1 holds the text "-1"; Z99 is blank.
    fn engine() -> TestEngine {
        let engine = TestEngine::new();
        for (row, (key, value)) in [(10, "a"), (20, "b"), (30, "c")].into_iter().enumerate() {
            let row = row as u32 + 1;
            engine.set_cell("Sheet1", row, 1, CellValue::Int(key));
            engine.set_cell("Sheet1", row, 2, text(value));
        }
        for (col, (key, value)) in [(10, "p"), (20, "q"), (30, "r")].into_iter().enumerate() {
            let col = col as u32 + 1;
            engine.set_cell("Sheet1", 10, col, CellValue::Int(key));
            engine.set_cell("Sheet1", 11, col, text(value));
        }
        engine.set_cell("Sheet1", 1, 4, error("#DIV/0!"));
        for (row, (key, value)) in [(10, "x"), (20, "y"), (10, "z")].into_iter().enumerate() {
            let row = row as u32 + 1;
            engine.set_cell("Sheet1", row, 5, CellValue::Int(key));
            engine.set_cell("Sheet1", row, 6, text(value));
        }
        engine.set_cell("Sheet1", 1, 7, text("-1"));
        engine.set_cell("Sheet1", 1, 8, error("#DIV/0!"));
        engine.set_cell("Sheet1", 2, 8, CellValue::Int(5));
        engine.set_cell("Sheet1", 1, 9, text("error key"));
        engine.set_cell("Sheet1", 2, 9, text("five"));
        engine.set_cell("Sheet1", 12, 10, error("#DIV/0!"));
        engine.set_cell("Sheet1", 12, 11, CellValue::Int(5));
        engine.set_cell("Sheet1", 13, 10, text("error key"));
        engine.set_cell("Sheet1", 13, 11, text("five"));
        engine
    }

    fn eval(engine: &TestEngine, formula: &str) -> CellValue {
        let expr = parse_expression("Sheet1", formula).unwrap();
        evaluate_expression(engine.ctx(), "Sheet1", &expr).unwrap()
    }

    fn check_error(engine: &TestEngine, formula: &str, code: &str, kind: i64) {
        let na = code == "#N/A";
        for (expr, expected) in [
            (formula.to_owned(), error(code)),
            (format!("ISNA({formula})"), CellValue::Bool(na)),
            (
                format!(r#"IFNA({formula},"none")"#),
                if na { text("none") } else { error(code) },
            ),
            (format!("ERROR.TYPE({formula})"), CellValue::Int(kind)),
        ] {
            assert_eq!(eval(engine, &expr), expected, "{expr}");
        }
    }

    #[test]
    fn exact_text_matches_ignore_case_and_keep_the_search_direction() {
        let engine = engine();
        engine.set_cell("Sheet1", 1, 2, text("Éclair"));
        engine.set_cell("Sheet1", 3, 2, text("éclair"));
        for (formula, expected) in [
            (r#"MATCH("éCLAIR",B1:B3,0)"#, CellValue::Int(1)),
            (r#"XMATCH("ÉCLAIR",B1:B3,0,-1)"#, CellValue::Int(3)),
            (r#"VLOOKUP("X",F1:F3,1,FALSE)"#, text("x")),
            (r#"HLOOKUP("Q",A11:C11,1,FALSE)"#, text("q")),
            (
                r#"XLOOKUP("ÉCLAIR",B1:B3,A1:A3,0,0,-1)"#,
                CellValue::Int(30),
            ),
            (r#"LOOKUP("Q",A11:C11,A10:C10)"#, CellValue::Int(20)),
        ] {
            assert_eq!(eval(&engine, formula), expected, "{formula}");
            assert_eq!(
                eval(&engine, &format!("ISNA({formula})")),
                CellValue::Bool(false),
                "{formula}"
            );
            assert_eq!(
                eval(&engine, &format!("IFNA({formula},0)")),
                expected,
                "{formula}"
            );
            assert_eq!(
                eval(&engine, &format!("ERROR.TYPE({formula})")),
                error("#N/A"),
                "{formula}"
            );
        }
    }

    #[test]
    fn wildcard_lookups_match_whole_text_keys_and_respect_direction() {
        let engine = engine();
        for (i, key) in ["Alpha", "a*b", "A😀B", "a?b", "ab", "ALPS"]
            .iter()
            .enumerate()
        {
            let n = i as u32 + 1;
            engine.set_cell("Sheet1", n, 1, text(key));
            engine.set_cell("Sheet1", n, 2, CellValue::Int(i as i64 + 1));
            engine.set_cell("Sheet1", 10, n, text(key));
            engine.set_cell("Sheet1", 11, n, CellValue::Int(i as i64 + 1));
        }
        for (formula, expected) in [
            (r#"MATCH("aL*",A1:A6,0)"#, 1),
            (r#"MATCH("a?b",A3:A6,0)"#, 1),
            (r#"MATCH("a*b",A5:A6,0)"#, 1),
            (r#"VLOOKUP("A~*B",A1:B6,2,FALSE)"#, 2),
            (r#"HLOOKUP("a~?b",A10:F11,2,0)"#, 4),
            (r#"XMATCH("a**b",A1:A6,2)"#, 2),
            (r#"XMATCH("a**b",A1:A6,2,-1)"#, 5),
            (r#"XLOOKUP("al*",A1:A6,B1:B6,1/0,2,-1)"#, 6),
            (r#"XLOOKUP("*xyz",A1:A6,B1:B6,99,2)"#, 99),
            (r#"XMATCH("a?b",A1:A6)"#, 4),
            (r#"XMATCH("a*b",A1:A6,0,-1)"#, 2),
            (r#"XLOOKUP("a?b",A1:A6,B1:B6,99,0)"#, 4),
            (r#"XLOOKUP("a~?b",A1:A6,B1:B6,99,0)"#, 99),
        ] {
            assert_eq!(
                eval(&engine, formula),
                CellValue::Int(expected),
                "{formula}"
            );
        }
        for formula in [
            r#"MATCH("lp*",A1:A6,0)"#,
            r#"XMATCH("*lp",A1:A6,2)"#,
            r#"XLOOKUP("al*",A1:A6,B1:B6)"#,
        ] {
            check_error(&engine, formula, "#N/A", 7);
        }
    }

    #[test]
    fn wildcard_patterns_compare_only_text_and_fold_one_character_at_a_time() {
        let engine = engine();
        engine.set_cell("Sheet1", 2, 1, CellValue::Bool(true));
        engine.set_cell("Sheet1", 3, 1, error("#DIV/0!"));
        engine.set_cell("Sheet1", 5, 1, text("10"));
        engine.set_cell("Sheet1", 6, 1, text("οδός"));
        engine.set_cell("Sheet1", 7, 1, text("straße"));
        for (formula, expected) in [
            (r#"MATCH("*",A1:A7,0)"#, 5),
            (r#"XMATCH("1?",A1:A7,2)"#, 5),
            (r#"XMATCH(10,A1:A7,2,-1)"#, 1),
            (r#"MATCH("*Σ",A1:A7,0)"#, 6),
            (r#"COUNTIF(A1:A7,"*Σ")"#, 1),
            (r#"COUNTIF(A1:A7,"οδόσ")"#, 1),
            (r#"COUNTIF(A1:A7,"οδό?")"#, 1),
            (r#"COUNTIF(A1:A7,"<>οδόσ")"#, 6),
            (r#"COUNTIF(A1:A7,"*")"#, 3),
        ] {
            assert_eq!(
                eval(&engine, formula),
                CellValue::Int(expected),
                "{formula}"
            );
        }
        check_error(&engine, r#"MATCH("str*ss*",A1:A7,0)"#, "#N/A", 7);
        check_error(&engine, r#"XMATCH("*",A1:A7,2,0)"#, "#VALUE!", 3);
    }

    #[test]
    fn tilde_escaping_depends_on_the_presence_of_wildcards_in_criteria() {
        let engine = engine();
        engine.set_cell("Sheet1", 1, 2, text("a~b"));
        engine.set_cell("Sheet1", 2, 2, text("end~"));
        engine.set_cell("Sheet1", 3, 2, text("a~~b"));
        for (pattern, row) in [("a~~b", 1), ("end~~", 2), ("a~~~~b", 3), ("*~~b", 1)] {
            let formula = format!(r#"MATCH("{pattern}",B1:B3,0)"#);
            assert_eq!(eval(&engine, &formula), CellValue::Int(row), "{formula}");
        }
        assert_eq!(
            eval(&engine, r#"SUMIF(B1:B3,"a~~b",A1:A3)"#),
            CellValue::Float(30.0)
        );
        assert_eq!(
            eval(&engine, r#"COUNTIF(B1:B3,"<>a~~b")"#),
            CellValue::Int(2)
        );
    }

    #[test]
    fn exact_text_matches_fold_one_character_at_a_time() {
        let engine = engine();
        for (key, query) in [
            ("straße", "STRAßE"),
            ("İstanbul", "İSTANBUL"),
            ("ı", "I"),
            ("σοφος", "ΣΟΦΟΣ"),
            ("σοφος", "σοφοσ"),
            ("ＡＢＣ", "ａｂｃ"),
            ("Ǆ", "ǆ"),
            ("Ǆ", "ǅ"),
        ] {
            engine.set_cell("Sheet1", 1, 1, text(key));
            let formula = format!(r#"MATCH("{query}",A1:A1,0)"#);
            assert_eq!(
                eval(&engine, &formula),
                CellValue::Int(1),
                "{key}: {formula}"
            );
        }
        for (key, query) in [
            ("straße", "STRASSE"),
            ("straße", "strasse"),
            ("ﬁ", "FI"),
            ("ŉ", "ʼN"),
            ("İstanbul", "ISTANBUL"),
            ("İstanbul", "istanbul"),
            ("ＡＢＣ", "abc"),
        ] {
            engine.set_cell("Sheet1", 1, 1, text(key));
            check_error(&engine, &format!(r#"MATCH("{query}",A1:A1,0)"#), "#N/A", 7);
        }
        engine.set_cell("Sheet1", 1, 1, text("straße"));
        assert_eq!(
            eval(&engine, r#"XLOOKUP("STRASSE",A1:A3,B1:B3,"n",0,-1)"#),
            text("n")
        );
    }

    #[test]
    fn table_indices_coerce_and_truncate_arithmetic_operands() {
        let engine = engine();
        for (formula, expected) in [
            (r#"VLOOKUP(10,A1:B3,"2",FALSE)"#, text("a")),
            ("VLOOKUP(10,A1:B3,TRUE,FALSE)", CellValue::Int(10)),
            ("VLOOKUP(10,A1:B3,2.7,FALSE)", text("a")),
            (r#"HLOOKUP(10,A10:C11,"2",FALSE)"#, text("p")),
            ("HLOOKUP(10,A10:C11,TRUE,FALSE)", CellValue::Int(10)),
            (r#"HLOOKUP(10,A10:C11,"2.7",FALSE)"#, text("p")),
        ] {
            assert_eq!(eval(&engine, formula), expected, "{formula}");
        }
        for formula in [
            "VLOOKUP(10,A1:B3,Z99,FALSE)",
            "HLOOKUP(10,A10:C11,Z99,FALSE)",
        ] {
            check_error(&engine, formula, "#VALUE!", 3);
        }
    }

    #[test]
    fn approximate_lookups_propagate_lookup_errors() {
        let engine = engine();
        for formula in [
            "MATCH(D1,A1:A3,1)",
            "MATCH(D1,A1:A3,-1)",
            "VLOOKUP(D1,A1:B3,2,TRUE)",
            "HLOOKUP(D1,A10:C11,2,TRUE)",
        ] {
            check_error(&engine, formula, "#DIV/0!", 2);
        }
    }

    #[test]
    fn approximate_lookups_use_the_last_eligible_key() {
        let engine = engine();
        engine.set_cell("Sheet1", 3, 1, CellValue::Int(20));
        engine.set_cell("Sheet1", 10, 3, CellValue::Int(20));
        for (formula, expected) in [
            ("MATCH(15,A1:A3)", CellValue::Int(1)),
            ("MATCH(20,A1:A3,1)", CellValue::Int(3)),
            ("MATCH(21,A1:A3,TRUE)", CellValue::Int(3)),
            ("MATCH(20,A1:A3,FALSE)", CellValue::Int(2)),
            (r#"MATCH(20,A1:A3,"0")"#, CellValue::Int(2)),
            (r#"MATCH(20,A1:A3,"1")"#, CellValue::Int(3)),
            ("VLOOKUP(15,A1:B3,2)", text("a")),
            ("VLOOKUP(20,A1:B3,2,TRUE)", text("c")),
            ("VLOOKUP(20,A1:B3,2,FALSE)", text("b")),
            ("HLOOKUP(15,A10:C11,2)", text("p")),
            ("HLOOKUP(20,A10:C11,2,1)", text("r")),
            ("HLOOKUP(20,A10:C11,2,0)", text("q")),
            ("LOOKUP(20,A1:A3,B1:B3)", text("c")),
            (r#"MATCH("B*",B1:B3)"#, CellValue::Int(2)),
            (r#"MATCH("?",B1:B3,FALSE)"#, CellValue::Int(1)),
            (r#"VLOOKUP("b!",B1:B3,1,TRUE)"#, text("b")),
            (r#"HLOOKUP("Q!",A11:C11,1)"#, text("q")),
        ] {
            assert_eq!(eval(&engine, formula), expected, "{formula}");
        }
        for formula in [
            "MATCH(9,A1:A3)",
            "VLOOKUP(9,A1:B3,2,TRUE)",
            "HLOOKUP(9,A10:C11,2)",
            "MATCH(15,A1:A3,FALSE)",
            r#"MATCH("20",A1:A3)"#,
        ] {
            check_error(&engine, formula, "#N/A", 7);
        }
    }

    #[test]
    fn approximate_matches_keep_positions_across_gaps_and_distinguish_key_types() {
        let engine = engine();
        engine.set_cell("Sheet1", 2, 1, CellValue::Empty);
        engine.set_cell("Sheet1", 4, 1, error("#DIV/0!"));
        engine.set_cell("Sheet1", 5, 1, CellValue::Float(40.5));
        engine.set_cell("Sheet1", 6, 1, text("apple"));
        engine.set_cell("Sheet1", 7, 1, CellValue::Bool(false));
        engine.set_cell("Sheet1", 8, 1, CellValue::Bool(true));
        for (formula, expected) in [
            ("MATCH(25,A1:A8)", 1),
            ("MATCH(35,A1:A8)", 3),
            ("MATCH(45,A1:A8)", 5),
            (r#"MATCH("Z",A1:A8)"#, 6),
            ("MATCH(FALSE,A1:A8)", 7),
            ("MATCH(TRUE,A1:A8)", 8),
        ] {
            assert_eq!(
                eval(&engine, formula),
                CellValue::Int(expected),
                "{formula}"
            );
        }
        check_error(&engine, r#"MATCH("0",A1:A8)"#, "#N/A", 7);
    }

    #[test]
    fn approximate_search_skips_other_types_without_renumbering_cells() {
        use CellValue::{Bool, Int};

        let engine = engine();
        for (i, keys) in [
            [text("t"), Int(1), Int(1), text("Header")],
            [text("u"), text("t"), Int(3), Int(10)],
            [text("v"), text("u"), text("b"), text("x")],
            [text("w"), text("v"), Int(5), Int(20)],
            [Int(5), text("w"), Int(7), text("note")],
            [text("x"), Int(2), text("d"), Int(30)],
            [text("y"), Int(3), Int(9), text("y")],
        ]
        .into_iter()
        .enumerate()
        {
            engine.add_range("Sheet1", i as u32 + 1, 1, 1, 4, keys.into());
        }
        engine.set_cell("Sheet1", 8, 4, text("z"));
        engine.add_range(
            "Sheet1",
            20,
            1,
            1,
            8,
            vec![
                text("b"),
                Int(3),
                Bool(true),
                Int(1),
                text("a"),
                Bool(false),
                Int(2),
                text("c"),
            ],
        );
        for (formula, expected) in [
            ("LOOKUP(100,A1:A7)", 5),
            ("MATCH(100,A1:A7)", 5),
            ("VLOOKUP(100,A1:C7,3)", 7),
            ("LOOKUP(1000000,B1:B7)", 3),
            ("MATCH(2.5,B1:B7)", 6),
            ("LOOKUP(1000000,C1:C7)", 9),
            ("MATCH(10,C1:C7)", 7),
            ("MATCH(1000000,D1:D8)", 6),
            ("LOOKUP(100,A20:H20)", 2),
            ("HLOOKUP(100,A20:H20,1)", 2),
            (r#"MATCH("z",C1:C7)"#, 6),
        ] {
            assert_eq!(eval(&engine, formula), Int(expected), "{formula}");
        }
    }

    #[test]
    fn lookup_errors_follow_name_errors_and_precede_shape_errors() {
        let engine = engine();
        for formula in [
            "LOOKUP(D1,A1:B3,B1:B3)",
            "LOOKUP(D1,A1:A3,B1:B2)",
            "LOOKUP(D1,A1:A3,A1:B3)",
            "LOOKUP(D1,A1:B3)",
        ] {
            check_error(&engine, formula, "#DIV/0!", 2);
        }
        check_error(&engine, "LOOKUP(D1,MissingKeys)", "#NAME?", 5);
        check_error(&engine, "LOOKUP(D1,A1:A3,MissingValues)", "#NAME?", 5);
    }

    #[test]
    fn descending_match_finds_the_smallest_key_at_or_above_the_target() {
        let engine = engine();
        for (i, n) in [40, 30, 20, 20, 10].into_iter().enumerate() {
            engine.set_cell("Sheet1", 10, i as u32 + 1, CellValue::Int(n));
        }
        for (formula, expected) in [
            ("MATCH(39,A10:E10,-1)", 1),
            (r#"MATCH(25,A10:E10,"-1")"#, 2),
            ("MATCH(20,A10:E10,G1)", 3),
            ("MATCH(15,A10:E10,-1)", 4),
            ("MATCH(0,A10:E10,-1)", 5),
        ] {
            assert_eq!(
                eval(&engine, formula),
                CellValue::Int(expected),
                "{formula}"
            );
        }
        check_error(&engine, "MATCH(41,A10:E10,-1)", "#N/A", 7);
    }

    #[test]
    fn exact_matches_distinguish_numbers_and_numeric_text() {
        let engine = engine();
        engine.set_cell("Sheet1", 2, 1, text("10"));
        for formula in [
            r#"MATCH("10",A10:C10,0)"#,
            "XMATCH(10,A2:A3)",
            r#"VLOOKUP("30",A1:B3,2,FALSE)"#,
            r#"HLOOKUP("20",A10:C11,2,FALSE)"#,
            "XLOOKUP(10,A2:A3,B2:B3)",
            "LOOKUP(10,A2:A2)",
        ] {
            check_error(&engine, formula, "#N/A", 7);
        }
        assert_eq!(eval(&engine, r#"MATCH("10",A1:A2,0)"#), CellValue::Int(2));
        assert_eq!(eval(&engine, "XMATCH(5+5,A1:A2,0,-1)"), CellValue::Int(1));
        assert_eq!(eval(&engine, "LOOKUP(10,A1:A2,B1:B2)"), text("a"));
        assert_eq!(eval(&engine, r#"LOOKUP("10",A1:A2,B1:B2)"#), text("b"));
    }

    #[test]
    fn unresolved_lookup_arrays_are_name_errors() {
        let engine = engine();
        for formula in [
            "MATCH(1,MissingKeys,0)",
            "XMATCH(1,MissingKeys)",
            "VLOOKUP(1,MissingKeys,2,FALSE)",
            "HLOOKUP(1,MissingKeys,2,FALSE)",
            "LOOKUP(1,MissingKeys)",
            "LOOKUP(1,A1:A3,MissingValues)",
            "XLOOKUP(1,MissingKeys,B1:B3,0)",
            "XLOOKUP(1,A1:A3,MissingValues,0)",
        ] {
            check_error(&engine, formula, "#NAME?", 5);
        }
    }

    #[test]
    fn lookup_errors_and_invalid_arguments_follow_function_precedence() {
        let engine = engine();
        for (formula, code, kind) in [
            ("MATCH(10,A1:B3,0)", "#N/A", 7),
            ("MATCH(D1,A1:B3,0)", "#DIV/0!", 2),
            ("MATCH(D1,A1:B3,1)", "#DIV/0!", 2),
            ("MATCH(D1,A1:A3,#N/A)", "#DIV/0!", 2),
            (r#"MATCH(D1,A1:A3,"bad")"#, "#DIV/0!", 2),
            ("MATCH(D1,A1:A3,2)", "#DIV/0!", 2),
            ("MATCH(D1,MissingKeys,0)", "#NAME?", 5),
            ("XMATCH(D1,A1:B3)", "#VALUE!", 3),
            ("XMATCH(D1,A1:A3,7)", "#VALUE!", 3),
            ("XMATCH(D1,A1:A3,0,#N/A)", "#N/A", 7),
            ("VLOOKUP(D1,A1:B3,0,FALSE)", "#DIV/0!", 2),
            ("VLOOKUP(D1,A1:B3,3,FALSE)", "#DIV/0!", 2),
            ("VLOOKUP(D1,A1:B3,#N/A,FALSE)", "#DIV/0!", 2),
            ("VLOOKUP(D1,A1:B3,2,#N/A)", "#DIV/0!", 2),
            ("VLOOKUP(D1,A1:B3,3,TRUE)", "#DIV/0!", 2),
            ("HLOOKUP(D1,NoSuch,2,0)", "#NAME?", 5),
            ("HLOOKUP(D1,A10:C11,0,FALSE)", "#DIV/0!", 2),
            ("HLOOKUP(D1,A10:C11,3,TRUE)", "#DIV/0!", 2),
            ("HLOOKUP(D1,A10:C11,#N/A,FALSE)", "#DIV/0!", 2),
            ("HLOOKUP(D1,A10:C11,2,#N/A)", "#DIV/0!", 2),
        ] {
            check_error(&engine, formula, code, kind);
        }
    }

    #[test]
    fn misses_are_na() {
        let engine = engine();
        for lookup in [
            "MATCH(99,A1:A3,0)",
            "XMATCH(99,A1:A3)",
            "VLOOKUP(99,A1:B3,2,FALSE)",
            "HLOOKUP(99,A10:C11,2,FALSE)",
            "LOOKUP(5,A1:A3)",
            "XLOOKUP(99,A1:A3,B1:B3)",
        ] {
            assert_eq!(eval(&engine, lookup), error("#N/A"), "{lookup}");
            assert_eq!(
                eval(&engine, &format!("ISNA({lookup})")),
                CellValue::Bool(true),
                "{lookup}"
            );
            assert_eq!(
                eval(&engine, &format!(r#"IFNA({lookup},"none")"#)),
                text("none"),
                "{lookup}"
            );
            assert_eq!(
                eval(&engine, &format!("ERROR.TYPE({lookup})")),
                CellValue::Int(7),
                "{lookup}"
            );
        }
    }

    #[test]
    fn matches_are_unchanged() {
        let engine = engine();
        for (formula, expected) in [
            ("MATCH(20,A1:A3,0)", CellValue::Int(2)),
            ("XMATCH(30,A1:A3)", CellValue::Int(3)),
            ("VLOOKUP(20,A1:B3,2,FALSE)", text("b")),
            ("HLOOKUP(20,A10:C11,2,FALSE)", text("q")),
            ("XLOOKUP(30,A1:A3,B1:B3)", text("c")),
            (r#"XLOOKUP(99,A1:A3,B1:B3,"none")"#, text("none")),
            ("XLOOKUP(20,A10:C10,A11:C11)", text("q")),
            (r#"IFNA(MATCH(20,A1:A3,0),"none")"#, CellValue::Int(2)),
            ("ISNA(VLOOKUP(20,A1:B3,2,FALSE))", CellValue::Bool(false)),
        ] {
            assert_eq!(eval(&engine, formula), expected, "{formula}");
        }
    }

    #[test]
    fn error_lookup_value_propagates() {
        let engine = engine();
        for lookup in [
            "MATCH(D1,H1:H2,0)",
            "XMATCH(D1,H1:H2)",
            "VLOOKUP(D1,H1:I2,2,FALSE)",
            "HLOOKUP(D1,J12:K13,2,FALSE)",
            "LOOKUP(D1,H1:H2,I1:I2)",
            "XLOOKUP(D1,H1:H2,I1:I2)",
        ] {
            assert_eq!(eval(&engine, lookup), error("#DIV/0!"), "{lookup}");
            assert_eq!(
                eval(&engine, &format!("ISNA({lookup})")),
                CellValue::Bool(false),
                "{lookup}"
            );
            assert_eq!(
                eval(&engine, &format!("ERROR.TYPE({lookup})")),
                CellValue::Int(2),
                "{lookup}"
            );
        }
        // A literal #N/A is not matched against anything either.
        assert_eq!(eval(&engine, "MATCH(#N/A,H1:H2,0)"), error("#N/A"));
        assert_eq!(
            eval(&engine, r#"IFNA(XLOOKUP(#N/A,H1:H2,I1:I2),"na")"#),
            text("na")
        );
    }

    #[test]
    fn xlookup_error_lookup_value_gives_if_not_found() {
        let engine = engine();
        // An error lookup_value matches nothing, not even an equal error key.
        for formula in [
            r#"XLOOKUP(D1,H1:H2,I1:I2,"none")"#,
            r#"XLOOKUP(D1,A1:A3,B1:B3,"none")"#,
            r#"XLOOKUP(#N/A,H1:H2,I1:I2,"none")"#,
        ] {
            assert_eq!(eval(&engine, formula), text("none"), "{formula}");
        }
        // Invalid shapes and modes are reported before the error is
        // considered.
        for (formula, expected) in [
            (r#"XLOOKUP(D1,A1:B3,B1:B3,"none")"#, error("#VALUE!")),
            (r#"XLOOKUP(D1,A1:A3,B1:B2,"none")"#, error("#VALUE!")),
            (r#"XLOOKUP(D1,A1:A3,B1:B3,"none",7)"#, error("#VALUE!")),
            (r#"XLOOKUP(D1,A1:A3,B1:B3,"none",0,Z99)"#, error("#VALUE!")),
            (r#"XLOOKUP(D1,A1:A3,B1:B3,"none",0,#N/A)"#, error("#N/A")),
            ("XLOOKUP(D1,A1:B3,B1:B3)", error("#VALUE!")),
        ] {
            assert_eq!(eval(&engine, formula), expected, "{formula}");
        }
        // A defined match_mode this evaluator does not implement is still
        // reported, not replaced by if_not_found.
        match eval(&engine, r#"XLOOKUP(D1,A1:A3,B1:B3,"none",1)"#) {
            CellValue::Error(message) => assert!(message.starts_with("XLOOKUP"), "{message}"),
            other => panic!("{other:?}"),
        }
    }

    #[test]
    fn invalid_xlookup_and_xmatch_arguments_are_value_errors() {
        let engine = engine();
        for formula in [
            // lookup_array is not one row or column.
            "XLOOKUP(10,A1:B3,B1:B3)",
            "XMATCH(10,A1:B3)",
            // return_array does not line up with lookup_array.
            "XLOOKUP(10,A1:A3,B1:B2)",
            "XLOOKUP(10,A1:A3,A10:C10)",
            "XLOOKUP(20,A10:C10,B1:B3)",
            // Modes the functions do not define.
            r#"XLOOKUP(10,A1:A3,B1:B3,"none",5)"#,
            r#"XLOOKUP(10,A1:A3,B1:B3,"none",0,3)"#,
            r#"XLOOKUP(10,A1:A3,B1:B3,"none","exact")"#,
            "XMATCH(10,A1:A3,7)",
            "XMATCH(10,A1:A3,0,0)",
            // A blank cell is 0, which is not a search_mode.
            "XMATCH(20,A1:A3,0,Z99)",
            r#"XLOOKUP(20,A1:A3,B1:B3,"none",0,Z99)"#,
        ] {
            assert_eq!(eval(&engine, formula), error("#VALUE!"), "{formula}");
            assert_eq!(
                eval(&engine, &format!("ERROR.TYPE({formula})")),
                CellValue::Int(3),
                "{formula}"
            );
        }
        // An error passed as a mode is returned as is.
        assert_eq!(eval(&engine, "XMATCH(10,A1:A3,D1)"), error("#DIV/0!"));
        assert_eq!(
            eval(&engine, "XLOOKUP(10,A1:A3,B1:B3,0,0,D1)"),
            error("#DIV/0!")
        );
    }

    #[test]
    fn xlookup_and_xmatch_modes() {
        let engine = engine();
        for (formula, expected) in [
            ("XMATCH(10,E1:E3,0,1)", CellValue::Int(1)),
            ("XMATCH(10,E1:E3,0,-1)", CellValue::Int(3)),
            ("XMATCH(10,E1:E3,0.5,-1.5)", CellValue::Int(3)),
            // Modes are coerced like arithmetic operands: a blank cell is 0,
            // a boolean 1 or 0, numeric text a number.
            ("XMATCH(20,A1:A3,Z99)", CellValue::Int(2)),
            (r#"XMATCH(10,A1:A3,"0")"#, CellValue::Int(1)),
            ("XMATCH(10,A1:A3,FALSE)", CellValue::Int(1)),
            ("XMATCH(10,E1:E3,0,TRUE)", CellValue::Int(1)),
            (r#"XMATCH(10,E1:E3,0,"-1")"#, CellValue::Int(3)),
            ("XMATCH(10,E1:E3,0,G1)", CellValue::Int(3)),
            (r#"XLOOKUP(10,E1:E3,F1:F3,"none",FALSE,"-1")"#, text("z")),
            (r#"XLOOKUP(10,E1:E3,F1:F3,"none",0,1)"#, text("x")),
            (r#"XLOOKUP(10,E1:E3,F1:F3,"none",0,-1)"#, text("z")),
            (r#"XLOOKUP(99,E1:E3,F1:F3,"none",0,-1)"#, text("none")),
            ("XLOOKUP(99,E1:E3,F1:F3,Z99,Z99,-1)", CellValue::Empty),
        ] {
            assert_eq!(eval(&engine, formula), expected, "{formula}");
        }
        // Defined modes this evaluator does not implement, and a
        // two-dimensional return_array, are reported but are not #VALUE!.
        for formula in [
            "XMATCH(10,A1:A3,1)",
            "XMATCH(10,A1:A3,TRUE)",
            "XMATCH(10,A1:A3,0,2)",
            "XLOOKUP(10,A1:A3,B1:B3,0,-1)",
            "XLOOKUP(10,A1:A3,B1:B3,0,0,-2)",
            "XLOOKUP(10,A1:A3,A1:B3)",
        ] {
            match eval(&engine, formula) {
                CellValue::Error(message) => {
                    assert!(message.starts_with('X'), "{formula}: {message}")
                },
                other => panic!("{formula}: {other:?}"),
            }
        }
    }
}
