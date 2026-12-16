use crate::engine::{EvalCtx, criteria::wildcard_position, to_text};
use crate::parser::Expr;
use litchi_core::sheet::{CellValue, Result};

use super::helpers::{
    char_index_from_dbcs_byte, dbcs_byte_prefixes, replace_bytes_segment, replace_chars_segment,
    take_left, take_left_bytes, take_mid, take_mid_bytes, take_right, take_right_bytes,
    text_inputs, to_non_negative_int, to_positive_int,
};

pub(crate) fn eval_char(ctx: EvalCtx<'_>, current_sheet: &str, args: &[Expr]) -> Result<CellValue> {
    if args.len() != 1 {
        return Ok(CellValue::Error("CHAR expects 1 argument".to_string()));
    }
    text_inputs(ctx, current_sheet, args, |[value]| {
        match to_positive_int(&value) {
            Some(n) if n <= 255 => CellValue::String((n as u8 as char).to_string()),
            _ => CellValue::Error("#VALUE!".into()),
        }
    })
}

pub(crate) fn eval_code(ctx: EvalCtx<'_>, current_sheet: &str, args: &[Expr]) -> Result<CellValue> {
    if args.len() != 1 {
        return Ok(CellValue::Error("CODE expects 1 argument".to_string()));
    }
    text_inputs(ctx, current_sheet, args, |[value]| {
        match to_text(&value).chars().next() {
            Some(ch) => CellValue::Int(ch as i64),
            None => CellValue::Error("#VALUE!".into()),
        }
    })
}

pub(crate) fn eval_clean(
    ctx: EvalCtx<'_>,
    current_sheet: &str,
    args: &[Expr],
) -> Result<CellValue> {
    if args.len() != 1 {
        return Ok(CellValue::Error("CLEAN expects 1 argument".to_string()));
    }
    text_inputs(ctx, current_sheet, args, |[value]| {
        let mut text = to_text(&value);
        text.retain(|ch| ch >= ' ');
        CellValue::String(text)
    })
}

fn edge(
    ctx: EvalCtx<'_>,
    sheet: &str,
    args: &[Expr],
    name: &str,
    take: fn(&str, usize) -> String,
) -> Result<CellValue> {
    if args.is_empty() || args.len() > 2 {
        return Ok(CellValue::Error(format!("{name} expects 1 or 2 arguments")));
    }
    text_inputs(ctx, sheet, args, |[text, count]| {
        let count = if args.len() == 1 {
            1
        } else if let Some(n) = to_non_negative_int(&count) {
            n
        } else {
            return CellValue::Error("#VALUE!".into());
        };
        CellValue::String(take(&to_text(&text), count))
    })
}

pub(crate) fn eval_left(ctx: EvalCtx<'_>, current_sheet: &str, args: &[Expr]) -> Result<CellValue> {
    edge(ctx, current_sheet, args, "LEFT", take_left)
}

pub(crate) fn eval_leftb(
    ctx: EvalCtx<'_>,
    current_sheet: &str,
    args: &[Expr],
) -> Result<CellValue> {
    edge(ctx, current_sheet, args, "LEFTB", take_left_bytes)
}

pub(crate) fn eval_right(
    ctx: EvalCtx<'_>,
    current_sheet: &str,
    args: &[Expr],
) -> Result<CellValue> {
    edge(ctx, current_sheet, args, "RIGHT", take_right)
}

pub(crate) fn eval_rightb(
    ctx: EvalCtx<'_>,
    current_sheet: &str,
    args: &[Expr],
) -> Result<CellValue> {
    edge(ctx, current_sheet, args, "RIGHTB", take_right_bytes)
}

fn middle(
    ctx: EvalCtx<'_>,
    sheet: &str,
    args: &[Expr],
    name: &str,
    take: fn(&str, usize, usize) -> String,
) -> Result<CellValue> {
    if args.len() != 3 {
        return Ok(CellValue::Error(format!("{name} expects 3 arguments")));
    }
    text_inputs(ctx, sheet, args, |[text, start, count]| {
        let (Some(start), Some(count)) = (to_positive_int(&start), to_non_negative_int(&count))
        else {
            return CellValue::Error("#VALUE!".into());
        };
        CellValue::String(take(&to_text(&text), start, count))
    })
}

pub(crate) fn eval_mid(ctx: EvalCtx<'_>, current_sheet: &str, args: &[Expr]) -> Result<CellValue> {
    middle(ctx, current_sheet, args, "MID", take_mid)
}

pub(crate) fn eval_midb(ctx: EvalCtx<'_>, current_sheet: &str, args: &[Expr]) -> Result<CellValue> {
    middle(ctx, current_sheet, args, "MIDB", take_mid_bytes)
}

fn replace(
    ctx: EvalCtx<'_>,
    sheet: &str,
    args: &[Expr],
    name: &str,
    segment: fn(&str, usize, usize, &str) -> Option<String>,
) -> Result<CellValue> {
    if args.len() != 4 {
        return Ok(CellValue::Error(format!("{name} expects 4 arguments")));
    }
    text_inputs(ctx, sheet, args, |[text, start, count, replacement]| {
        let (Some(start), Some(count)) = (to_positive_int(&start), to_non_negative_int(&count))
        else {
            return CellValue::Error("#VALUE!".into());
        };
        let original = to_text(&text);
        let replacement = to_text(&replacement);
        // A positive start after the last character appends to the source.
        let result = segment(&original, start, count, &replacement)
            .unwrap_or_else(|| original + &replacement);
        CellValue::String(result)
    })
}

pub(crate) fn eval_replace(
    ctx: EvalCtx<'_>,
    current_sheet: &str,
    args: &[Expr],
) -> Result<CellValue> {
    replace(ctx, current_sheet, args, "REPLACE", replace_chars_segment)
}

pub(crate) fn eval_replaceb(
    ctx: EvalCtx<'_>,
    current_sheet: &str,
    args: &[Expr],
) -> Result<CellValue> {
    replace(ctx, current_sheet, args, "REPLACEB", replace_bytes_segment)
}

pub(crate) fn eval_find(ctx: EvalCtx<'_>, sheet: &str, args: &[Expr]) -> Result<CellValue> {
    find(ctx, sheet, args, "FIND", true, false)
}

pub(crate) fn eval_findb(ctx: EvalCtx<'_>, sheet: &str, args: &[Expr]) -> Result<CellValue> {
    find(ctx, sheet, args, "FINDB", true, true)
}

pub(crate) fn eval_search(ctx: EvalCtx<'_>, sheet: &str, args: &[Expr]) -> Result<CellValue> {
    find(ctx, sheet, args, "SEARCH", false, false)
}

pub(crate) fn eval_searchb(ctx: EvalCtx<'_>, sheet: &str, args: &[Expr]) -> Result<CellValue> {
    find(ctx, sheet, args, "SEARCHB", false, true)
}

fn find(
    ctx: EvalCtx<'_>,
    sheet: &str,
    args: &[Expr],
    name: &str,
    case_sensitive: bool,
    dbcs: bool,
) -> Result<CellValue> {
    if !(2..=3).contains(&args.len()) {
        return Ok(CellValue::Error(format!("{name} expects 2 or 3 arguments")));
    }
    text_inputs(ctx, sheet, args, |[needle, haystack, start]| {
        let start = if args.len() == 2 {
            1
        } else if let Some(start) = to_positive_int(&start) {
            start
        } else {
            return CellValue::Error("#VALUE!".into());
        };
        let text = to_text(&haystack);
        let needle = to_text(&needle);
        let prefixes = dbcs.then(|| dbcs_byte_prefixes(&text));
        let index = match &prefixes {
            Some(offsets) if start == offsets.last().copied().unwrap_or(0) + 1 => offsets.len() - 1,
            Some(offsets) => {
                let Some(index) = char_index_from_dbcs_byte(offsets, start) else {
                    return CellValue::Error("#VALUE!".into());
                };
                index
            },
            None => start - 1,
        };
        let mut chars = text.chars();
        if index > 0 && chars.nth(index - 1).is_none() {
            return CellValue::Error("#VALUE!".into());
        }
        if needle.is_empty() {
            return CellValue::Int(start as i64);
        }
        let remaining = chars.as_str();
        let offset = if case_sensitive {
            remaining
                .find(&needle)
                .map(|byte| remaining[..byte].chars().count())
        } else {
            wildcard_position(&needle, remaining, true)
        };
        let Some(offset) = offset else {
            return CellValue::Error("#VALUE!".into());
        };
        let position = index + offset;
        let units = prefixes.map_or(position, |units| units[position]);
        CellValue::Int((units + 1) as i64)
    })
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::parser::Expr;

    fn str_expr(s: &str) -> Expr {
        Expr::Literal(CellValue::String(s.to_string()))
    }

    fn num_expr(n: f64) -> Expr {
        if n == n.floor() {
            Expr::Literal(CellValue::Int(n as i64))
        } else {
            Expr::Literal(CellValue::Float(n))
        }
    }

    #[test]
    fn test_eval_char() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        let args = vec![num_expr(65.0)];
        let result = eval_char(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::String(s) => assert_eq!(s, "A"),
            _ => panic!("Expected String"),
        }
    }

    #[test]
    fn test_eval_char_invalid() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        let args = vec![num_expr(300.0)];
        let result = eval_char(ctx, "Sheet1", &args).unwrap();
        assert_eq!(result, CellValue::Error("#VALUE!".into()));
    }

    #[test]
    fn test_eval_code() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        let args = vec![str_expr("A")];
        let result = eval_code(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::Int(v) => assert_eq!(v, 65),
            _ => panic!("Expected Int(65)"),
        }
    }

    #[test]
    fn test_eval_code_empty() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        let args = vec![str_expr("")];
        let result = eval_code(ctx, "Sheet1", &args).unwrap();
        assert_eq!(result, CellValue::Error("#VALUE!".into()));
    }

    #[test]
    fn test_eval_clean() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        let args = vec![str_expr("hello\x00world")];
        let result = eval_clean(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::String(s) => assert_eq!(s, "helloworld"),
            _ => panic!("Expected String"),
        }
    }

    #[test]
    fn test_eval_left() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        let args = vec![str_expr("hello"), num_expr(3.0)];
        let result = eval_left(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::String(s) => assert_eq!(s, "hel"),
            _ => panic!("Expected String"),
        }
    }

    #[test]
    fn test_eval_left_default() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        let args = vec![str_expr("hello")];
        let result = eval_left(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::String(s) => assert_eq!(s, "h"),
            _ => panic!("Expected String"),
        }
    }

    #[test]
    fn test_eval_right() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        let args = vec![str_expr("hello"), num_expr(3.0)];
        let result = eval_right(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::String(s) => assert_eq!(s, "llo"),
            _ => panic!("Expected String"),
        }
    }

    #[test]
    fn test_eval_mid() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        let args = vec![str_expr("hello world"), num_expr(7.0), num_expr(5.0)];
        let result = eval_mid(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::String(s) => assert_eq!(s, "world"),
            _ => panic!("Expected String"),
        }
    }

    #[test]
    fn test_eval_mid_start_at_1() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        let args = vec![str_expr("hello"), num_expr(1.0), num_expr(3.0)];
        let result = eval_mid(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::String(s) => assert_eq!(s, "hel"),
            _ => panic!("Expected String"),
        }
    }

    #[test]
    fn test_eval_replace() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        let args = vec![
            str_expr("hello world"),
            num_expr(7.0),
            num_expr(5.0),
            str_expr("universe"),
        ];
        let result = eval_replace(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::String(s) => assert_eq!(s, "hello universe"),
            _ => panic!("Expected String"),
        }
    }

    #[test]
    fn search_patterns_return_the_earliest_position_and_propagate_errors() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        for (formula, expected) in [
            (r#"FIND("B","abcB")"#, CellValue::Int(4)),
            (r#"SEARCH("B","abcB")"#, CellValue::Int(2)),
            (r#"FIND("","abcB")"#, CellValue::Int(1)),
            (r#"SEARCH("","abcB")"#, CellValue::Int(1)),
            (r#"SEARCH("abc","xxabcabc",4)"#, CellValue::Int(6)),
            (r#"SEARCH("a?c","abc")"#, CellValue::Int(1)),
            (r#"SEARCH("a*c","abbbc")"#, CellValue::Int(1)),
            (r#"SEARCH("a*c","xaabaac")"#, CellValue::Int(2)),
            (r#"SEARCH("~*","a*")"#, CellValue::Int(2)),
            (r#"SEARCH("~?","a?")"#, CellValue::Int(2)),
            (r#"SEARCH("*abc","xxabc")"#, CellValue::Int(1)),
            (r#"SEARCH("*abc","xxabc",2)"#, CellValue::Int(2)),
            (r#"FIND("?","x?c")"#, CellValue::Int(2)),
            (r#"FIND("北京","Café北京")"#, CellValue::Int(5)),
            (r#"SEARCH("北?","Café北京")"#, CellValue::Int(5)),
            (r#"SEARCHB("a","北a")"#, CellValue::Int(3)),
            (r#"FIND("a",1/0)"#, CellValue::Error("#DIV/0!".into())),
            (r#"SEARCH("a",#N/A)"#, CellValue::Error("#N/A".into())),
            (r#"SEARCH("a","abc",0)"#, CellValue::Error("#VALUE!".into())),
            (r#"SEARCH("ab?","ab")"#, CellValue::Error("#VALUE!".into())),
        ] {
            let expr = crate::parser::parse_expression("Sheet1", formula).unwrap();
            assert_eq!(
                crate::engine::evaluate_expression(engine.ctx(), "Sheet1", &expr).unwrap(),
                expected,
                "{formula}"
            );
        }
    }

    #[test]
    fn test_eval_find() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        let args = vec![str_expr("world"), str_expr("hello world")];
        let result = eval_find(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::Int(v) => assert_eq!(v, 7),
            _ => panic!("Expected Int(7)"),
        }
    }

    #[test]
    fn test_eval_find_case_sensitive() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        let args = vec![str_expr("WORLD"), str_expr("hello world")];
        let result = eval_find(ctx, "Sheet1", &args).unwrap();
        assert_eq!(result, CellValue::Error("#VALUE!".into()));
    }

    #[test]
    fn test_eval_search() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        let args = vec![str_expr("world"), str_expr("hello world")];
        let result = eval_search(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::Int(v) => assert_eq!(v, 7),
            _ => panic!("Expected Int(7)"),
        }
    }

    #[test]
    fn test_eval_search_case_insensitive() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        let args = vec![str_expr("WORLD"), str_expr("hello world")];
        let result = eval_search(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::Int(v) => assert_eq!(v, 7),
            _ => panic!("Expected Int(7) - SEARCH is case insensitive"),
        }
    }
}
