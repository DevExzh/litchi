use crate::engine::{
    EvalCtx, evaluate_expression, for_each_value_in_expr, is_blank, to_bool, to_text,
};
use crate::parser::{Expr, RangeRef};
use litchi_core::sheet::{CellValue, Result};

use super::helpers::{to_non_negative_int, to_positive_int};

pub(crate) fn eval_len(ctx: EvalCtx<'_>, current_sheet: &str, args: &[Expr]) -> Result<CellValue> {
    if args.len() != 1 {
        return Ok(CellValue::Error("LEN expects 1 argument".to_string()));
    }
    let v = evaluate_expression(ctx, current_sheet, &args[0])?;
    if matches!(v, CellValue::Error(_)) {
        return Ok(v);
    }
    let s = to_text(&v);
    Ok(CellValue::Int(s.chars().count() as i64))
}

fn fullwidth_to_halfwidth(s: &str) -> String {
    s.chars()
        .map(|ch| match ch {
            '\u{FF01}'..='\u{FF5E}' => char::from_u32((ch as u32) - 0xFEE0).unwrap_or(ch),
            '\u{3000}' => ' ',
            _ => ch,
        })
        .collect()
}

fn halfwidth_to_fullwidth(s: &str) -> String {
    s.chars()
        .map(|ch| match ch {
            '\u{0021}'..='\u{007E}' => char::from_u32((ch as u32) + 0xFEE0).unwrap_or(ch),
            ' ' => '\u{3000}',
            _ => ch,
        })
        .collect()
}

pub(crate) fn eval_asc(ctx: EvalCtx<'_>, current_sheet: &str, args: &[Expr]) -> Result<CellValue> {
    if args.len() != 1 {
        return Ok(CellValue::Error("ASC expects 1 argument".to_string()));
    }
    let value = evaluate_expression(ctx, current_sheet, &args[0])?;
    let text = to_text(&value);
    Ok(CellValue::String(fullwidth_to_halfwidth(&text)))
}

pub(crate) fn eval_jis(ctx: EvalCtx<'_>, current_sheet: &str, args: &[Expr]) -> Result<CellValue> {
    if args.len() != 1 {
        return Ok(CellValue::Error("JIS expects 1 argument".to_string()));
    }
    let value = evaluate_expression(ctx, current_sheet, &args[0])?;
    let text = to_text(&value);
    Ok(CellValue::String(halfwidth_to_fullwidth(&text)))
}

pub(crate) fn eval_proper(
    ctx: EvalCtx<'_>,
    current_sheet: &str,
    args: &[Expr],
) -> Result<CellValue> {
    if args.len() != 1 {
        return Ok(CellValue::Error("PROPER expects 1 argument".to_string()));
    }
    let v = evaluate_expression(ctx, current_sheet, &args[0])?;
    let s = to_text(&v);
    let mut result = String::with_capacity(s.len());
    let mut new_word = true;
    for ch in s.chars() {
        if ch.is_alphabetic() {
            if new_word {
                for upper in ch.to_uppercase() {
                    result.push(upper);
                }
            } else {
                for lower in ch.to_lowercase() {
                    result.push(lower);
                }
            }
            new_word = false;
        } else {
            new_word = true;
            result.push(ch);
        }
    }
    Ok(CellValue::String(result))
}

pub(crate) fn eval_lenb(ctx: EvalCtx<'_>, current_sheet: &str, args: &[Expr]) -> Result<CellValue> {
    if args.len() != 1 {
        return Ok(CellValue::Error("LENB expects 1 argument".to_string()));
    }
    let v = evaluate_expression(ctx, current_sheet, &args[0])?;
    if matches!(v, CellValue::Error(_)) {
        return Ok(v);
    }
    let s = to_text(&v);
    Ok(CellValue::Int(s.len() as i64))
}

pub(crate) fn eval_lower(
    ctx: EvalCtx<'_>,
    current_sheet: &str,
    args: &[Expr],
) -> Result<CellValue> {
    if args.len() != 1 {
        return Ok(CellValue::Error("LOWER expects 1 argument".to_string()));
    }
    let v = evaluate_expression(ctx, current_sheet, &args[0])?;
    if matches!(v, CellValue::Error(_)) {
        return Ok(v);
    }
    let s = to_text(&v).to_lowercase();
    Ok(CellValue::String(s))
}

pub(crate) fn eval_upper(
    ctx: EvalCtx<'_>,
    current_sheet: &str,
    args: &[Expr],
) -> Result<CellValue> {
    if args.len() != 1 {
        return Ok(CellValue::Error("UPPER expects 1 argument".to_string()));
    }
    let v = evaluate_expression(ctx, current_sheet, &args[0])?;
    if matches!(v, CellValue::Error(_)) {
        return Ok(v);
    }
    let s = to_text(&v).to_uppercase();
    Ok(CellValue::String(s))
}

pub(crate) fn eval_trim(ctx: EvalCtx<'_>, current_sheet: &str, args: &[Expr]) -> Result<CellValue> {
    if args.len() != 1 {
        return Ok(CellValue::Error("TRIM expects 1 argument".to_string()));
    }
    let v = evaluate_expression(ctx, current_sheet, &args[0])?;
    if matches!(v, CellValue::Error(_)) {
        return Ok(v);
    }
    // Excel TRIM only treats ASCII space as a separator. Preserve tabs,
    // line breaks and non-breaking spaces, including at the edges.
    let mut text = to_text(&v);
    let mut space = true;
    text.retain(|ch| {
        let keep = ch != ' ' || !space;
        space = ch == ' ';
        keep
    });
    if space {
        text.pop();
    }
    Ok(CellValue::String(text))
}

pub(crate) fn eval_concat(
    ctx: EvalCtx<'_>,
    current_sheet: &str,
    args: &[Expr],
) -> Result<CellValue> {
    let mut out = String::new();
    for arg in args {
        let mut error = None;
        for_each_value_in_expr(ctx, current_sheet, arg, |v| {
            if error.is_none() {
                if matches!(v, CellValue::Error(_)) {
                    error = Some(v.clone());
                } else {
                    out.push_str(&to_text(v));
                }
            }
            Ok(())
        })?;
        if let Some(error) = error {
            return Ok(error);
        }
    }
    Ok(CellValue::String(out))
}

/// The legacy scalar function takes the cell at the intersection with the
/// formula row or column. CONCAT reads the entire range.
pub(crate) fn eval_concatenate(
    ctx: EvalCtx<'_>,
    current_sheet: &str,
    args: &[Expr],
) -> Result<CellValue> {
    let mut out = String::new();
    for arg in args {
        let value = match arg {
            Expr::Range(range) => intersect(ctx, range)?,
            Expr::Name(name) => match ctx.resolve_name(current_sheet, name)? {
                Some(crate::engine::ResolvedName::Range(range)) => intersect(ctx, &range)?,
                Some(crate::engine::ResolvedName::Cell { sheet, row, col }) => {
                    ctx.get_cell_value(&sheet, row, col)?
                },
                None => return Ok(CellValue::Error("#NAME?".into())),
            },
            _ => evaluate_expression(ctx, current_sheet, arg)?,
        };
        if matches!(value, CellValue::Error(_)) {
            return Ok(value);
        }
        out.push_str(&to_text(&value));
    }
    Ok(CellValue::String(out))
}

fn intersect(ctx: EvalCtx<'_>, range: &RangeRef) -> Result<CellValue> {
    let row = range.start_row;
    let col = range.start_col;
    if row == range.end_row && col == range.end_col {
        return ctx.get_cell_value(&range.sheet, row, col);
    }
    if let Some((_, r, c)) = ctx.current_position() {
        if row == range.end_row && (col.min(range.end_col)..=col.max(range.end_col)).contains(&c) {
            return ctx.get_cell_value(&range.sheet, row, c);
        }
        if col == range.end_col && (row.min(range.end_row)..=row.max(range.end_row)).contains(&r) {
            return ctx.get_cell_value(&range.sheet, r, col);
        }
    }
    Ok(CellValue::Error("#VALUE!".into()))
}

pub(crate) fn eval_textjoin(
    ctx: EvalCtx<'_>,
    current_sheet: &str,
    args: &[Expr],
) -> Result<CellValue> {
    if args.len() < 3 {
        return Ok(CellValue::Error(
            "TEXTJOIN expects at least 3 arguments (delimiter, ignore_empty, text1, ...)"
                .to_string(),
        ));
    }

    let delimiter_val = evaluate_expression(ctx, current_sheet, &args[0])?;
    let delimiter = to_text(&delimiter_val);

    let ignore_empty_val = evaluate_expression(ctx, current_sheet, &args[1])?;
    let ignore_empty = to_bool(&ignore_empty_val);

    let mut parts: Vec<String> = Vec::new();
    for arg in &args[2..] {
        for_each_value_in_expr(ctx, current_sheet, arg, |v| {
            if ignore_empty && is_blank(v) {
                return Ok(());
            }
            parts.push(to_text(v));
            Ok(())
        })?;
    }

    Ok(CellValue::String(parts.join(&delimiter)))
}

pub(crate) fn eval_rept(ctx: EvalCtx<'_>, current_sheet: &str, args: &[Expr]) -> Result<CellValue> {
    if args.len() != 2 {
        return Ok(CellValue::Error(
            "REPT expects 2 arguments (text, number_times)".to_string(),
        ));
    }
    let text = evaluate_expression(ctx, current_sheet, &args[0])?;
    let s = to_text(&text);
    let times_val = evaluate_expression(ctx, current_sheet, &args[1])?;
    let times = match to_non_negative_int(&times_val) {
        Some(n) => n,
        None => {
            return Ok(CellValue::Error(
                "REPT number_times must be a non-negative integer".to_string(),
            ));
        },
    };
    const MAX_REPT_RESULT: usize = 32_767;
    if s.is_empty() || times == 0 {
        return Ok(CellValue::String(String::new()));
    }
    if s.chars().count().saturating_mul(times) > MAX_REPT_RESULT {
        return Ok(CellValue::Error(
            "REPT result exceeds maximum length of 32767 characters".to_string(),
        ));
    }
    let mut out = String::with_capacity(s.len().saturating_mul(times));
    for _ in 0..times {
        out.push_str(&s);
    }
    Ok(CellValue::String(out))
}

pub(crate) fn eval_exact(
    ctx: EvalCtx<'_>,
    current_sheet: &str,
    args: &[Expr],
) -> Result<CellValue> {
    if args.len() != 2 {
        return Ok(CellValue::Error(
            "EXACT expects 2 arguments (text1, text2)".to_string(),
        ));
    }
    let left = evaluate_expression(ctx, current_sheet, &args[0])?;
    let right = evaluate_expression(ctx, current_sheet, &args[1])?;
    Ok(CellValue::Bool(to_text(&left) == to_text(&right)))
}

pub(crate) fn eval_phonetic(
    ctx: EvalCtx<'_>,
    current_sheet: &str,
    args: &[Expr],
) -> Result<CellValue> {
    if args.len() != 1 {
        return Ok(CellValue::Error("PHONETIC expects 1 argument".to_string()));
    }
    let value = evaluate_expression(ctx, current_sheet, &args[0])?;
    match value {
        CellValue::String(_) => Ok(value),
        CellValue::Error(_) => Ok(value),
        _ => Ok(CellValue::String(String::new())),
    }
}

fn numbervalue_to_cell(value: f64) -> CellValue {
    if value.fract().abs() < f64::EPSILON && value.abs() <= i64::MAX as f64 {
        CellValue::Int(value as i64)
    } else {
        CellValue::Float(value)
    }
}

fn parse_numbervalue(
    text: &str,
    decimal: char,
    group: Option<char>,
) -> std::result::Result<f64, String> {
    if let Some(g) = group
        && g == decimal
    {
        return Err("#VALUE!".to_string());
    }
    let trimmed = text.trim();
    if trimmed.is_empty() {
        return Err("#VALUE!".to_string());
    }
    let mut cleaned = String::with_capacity(trimmed.len());
    let mut chars = trimmed.chars().peekable();
    if let Some(sign) = chars.peek().copied()
        && (sign == '+' || sign == '-')
    {
        cleaned.push(sign);
        chars.next();
    }
    let mut decimal_seen = false;
    for ch in chars {
        if ch == decimal {
            if decimal_seen {
                return Err("#VALUE!".to_string());
            }
            cleaned.push('.');
            decimal_seen = true;
            continue;
        }
        if let Some(g) = group
            && ch == g
        {
            continue;
        }
        if ch.is_ascii_digit() {
            cleaned.push(ch);
        } else {
            return Err("#VALUE!".to_string());
        }
    }
    if cleaned.is_empty()
        || cleaned == "+"
        || cleaned == "-"
        || cleaned == "+."
        || cleaned == "-."
        || cleaned == "."
    {
        return Err("#VALUE!".to_string());
    }
    cleaned.parse::<f64>().map_err(|_| "#VALUE!".to_string())
}

pub(crate) fn eval_numbervalue(
    ctx: EvalCtx<'_>,
    current_sheet: &str,
    args: &[Expr],
) -> Result<CellValue> {
    if args.is_empty() || args.len() > 3 {
        return Ok(CellValue::Error(
            "NUMBERVALUE expects 1 to 3 arguments (text, [decimal_separator], [group_separator])"
                .to_string(),
        ));
    }
    let text_val = evaluate_expression(ctx, current_sheet, &args[0])?;
    let text = to_text(&text_val);

    let decimal_char = if args.len() >= 2 {
        let dec_val = evaluate_expression(ctx, current_sheet, &args[1])?;
        let dec_text = to_text(&dec_val);
        let trimmed = dec_text.trim();
        if trimmed.len() != 1 {
            return Ok(CellValue::Error("#VALUE!".to_string()));
        }
        trimmed.chars().next().unwrap()
    } else {
        '.'
    };

    let group_char = if args.len() == 3 {
        let group_val = evaluate_expression(ctx, current_sheet, &args[2])?;
        let group_text = to_text(&group_val);
        let trimmed = group_text.trim();
        if trimmed.is_empty() {
            None
        } else if trimmed.len() == 1 {
            Some(trimmed.chars().next().unwrap())
        } else {
            return Ok(CellValue::Error("#VALUE!".to_string()));
        }
    } else {
        None
    };

    match parse_numbervalue(&text, decimal_char, group_char) {
        Ok(value) => Ok(numbervalue_to_cell(value)),
        Err(err) => Ok(CellValue::Error(err)),
    }
}

pub(crate) fn eval_substitute(
    ctx: EvalCtx<'_>,
    current_sheet: &str,
    args: &[Expr],
) -> Result<CellValue> {
    if args.len() < 3 || args.len() > 4 {
        return Ok(CellValue::Error(
            "SUBSTITUTE expects 3 or 4 arguments (text, old_text, new_text, [instance_num])"
                .to_string(),
        ));
    }
    let text_val = evaluate_expression(ctx, current_sheet, &args[0])?;
    let text = to_text(&text_val);
    let old_val = evaluate_expression(ctx, current_sheet, &args[1])?;
    let old_text = to_text(&old_val);
    if old_text.is_empty() {
        return Ok(CellValue::Error(
            "SUBSTITUTE old_text must not be empty".to_string(),
        ));
    }
    let new_val = evaluate_expression(ctx, current_sheet, &args[2])?;
    let new_text = to_text(&new_val);
    if args.len() == 4 {
        let instance_val = evaluate_expression(ctx, current_sheet, &args[3])?;
        let instance = match to_positive_int(&instance_val) {
            Some(n) => n,
            None => {
                return Ok(CellValue::Error(
                    "SUBSTITUTE instance_num must be a positive integer".to_string(),
                ));
            },
        };
        let mut occurrence = 0;
        let mut index = 0;
        while let Some(pos) = text[index..].find(&old_text) {
            let absolute = index + pos;
            occurrence += 1;
            if occurrence == instance {
                let mut result = String::with_capacity(
                    text.len() + new_text.len().saturating_sub(old_text.len()),
                );
                result.push_str(&text[..absolute]);
                result.push_str(&new_text);
                result.push_str(&text[absolute + old_text.len()..]);
                return Ok(CellValue::String(result));
            }
            index = absolute + old_text.len();
        }
        Ok(CellValue::String(text))
    } else {
        Ok(CellValue::String(text.replace(&old_text, &new_text)))
    }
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
    fn test_eval_len() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        let args = vec![str_expr("hello")];
        let result = eval_len(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::Int(v) => assert_eq!(v, 5),
            _ => panic!("Expected Int(5)"),
        }
    }

    #[test]
    fn test_eval_len_unicode() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        let args = vec![str_expr("hello 世界")];
        let result = eval_len(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::Int(v) => assert_eq!(v, 8), // 5 chars + 1 space + 2 CJK chars
            _ => panic!("Expected Int(8)"),
        }
    }

    #[test]
    fn test_eval_len_wrong_args() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        let args: Vec<Expr> = vec![];
        let result = eval_len(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::Error(e) => assert!(e.contains("expects 1 argument")),
            _ => panic!("Expected Error"),
        }
    }

    #[test]
    fn text_functions_preserve_spreadsheet_errors() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let error = CellValue::Error("#DIV/0!".into());
        let args = [Expr::Literal(error.clone())];
        assert_eq!(eval_len(engine.ctx(), "Sheet1", &args).unwrap(), error);
        assert_eq!(eval_lenb(engine.ctx(), "Sheet1", &args).unwrap(), error);
        assert_eq!(eval_lower(engine.ctx(), "Sheet1", &args).unwrap(), error);
        assert_eq!(eval_upper(engine.ctx(), "Sheet1", &args).unwrap(), error);
    }

    #[test]
    fn test_eval_lower() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        let args = vec![str_expr("HELLO WORLD")];
        let result = eval_lower(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::String(s) => assert_eq!(s, "hello world"),
            _ => panic!("Expected String"),
        }
    }

    #[test]
    fn test_eval_upper() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        let args = vec![str_expr("hello world")];
        let result = eval_upper(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::String(s) => assert_eq!(s, "HELLO WORLD"),
            _ => panic!("Expected String"),
        }
    }

    #[test]
    fn test_eval_proper() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        let args = vec![str_expr("hello world")];
        let result = eval_proper(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::String(s) => assert_eq!(s, "Hello World"),
            _ => panic!("Expected String"),
        }
    }

    #[test]
    fn test_eval_proper_multiple_spaces() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        let args = vec![str_expr("hello   world")];
        let result = eval_proper(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::String(s) => assert_eq!(s, "Hello   World"),
            _ => panic!("Expected String"),
        }
    }

    #[test]
    fn test_eval_trim() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        for (input, expected) in [
            ("  hello    world  ", "hello world"),
            ("    ", ""),
            ("\u{a0} 文   字 \t\n", "\u{a0} 文 字 \t\n"),
        ] {
            assert_eq!(
                eval_trim(ctx, "Sheet1", &[str_expr(input)]).unwrap(),
                CellValue::String(expected.to_owned())
            );
        }
        let error = CellValue::Error("#DIV/0!".to_owned());
        assert_eq!(
            eval_trim(ctx, "Sheet1", &[Expr::Literal(error.clone())]).unwrap(),
            error
        );
    }

    #[test]
    fn test_eval_rept() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        let args = vec![str_expr("ab"), num_expr(3.0)];
        let result = eval_rept(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::String(s) => assert_eq!(s, "ababab"),
            _ => panic!("Expected String"),
        }
    }

    #[test]
    fn test_eval_rept_zero() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        let args = vec![str_expr("ab"), num_expr(0.0)];
        let result = eval_rept(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::String(s) => assert_eq!(s, ""),
            _ => panic!("Expected empty String"),
        }
    }

    #[test]
    fn test_eval_rept_negative() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        let args = vec![str_expr("ab"), num_expr(-1.0)];
        let result = eval_rept(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::Error(e) => assert!(e.contains("non-negative")),
            _ => panic!("Expected Error"),
        }
    }

    #[test]
    fn test_eval_exact_same() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        let args = vec![str_expr("hello"), str_expr("hello")];
        let result = eval_exact(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::Bool(v) => assert!(v),
            _ => panic!("Expected Bool(true)"),
        }
    }

    #[test]
    fn test_eval_exact_different() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        let args = vec![str_expr("hello"), str_expr("world")];
        let result = eval_exact(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::Bool(v) => assert!(!v),
            _ => panic!("Expected Bool(false)"),
        }
    }

    #[test]
    fn test_eval_exact_case_sensitive() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        let args = vec![str_expr("Hello"), str_expr("hello")];
        let result = eval_exact(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::Bool(v) => assert!(!v),
            _ => panic!("Expected Bool(false) - EXACT is case sensitive"),
        }
    }

    #[test]
    fn test_eval_substitute_all() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        let args = vec![str_expr("hello world"), str_expr("o"), str_expr("0")];
        let result = eval_substitute(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::String(s) => assert_eq!(s, "hell0 w0rld"),
            _ => panic!("Expected String"),
        }
    }

    #[test]
    fn test_eval_substitute_instance() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        let args = vec![
            str_expr("hello world"),
            str_expr("o"),
            str_expr("0"),
            num_expr(1.0),
        ];
        let result = eval_substitute(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::String(s) => assert_eq!(s, "hell0 world"),
            _ => panic!("Expected String"),
        }
    }

    #[test]
    fn test_eval_substitute_empty_old() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        let args = vec![str_expr("hello"), str_expr(""), str_expr("x")];
        let result = eval_substitute(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::Error(e) => assert!(e.contains("must not be empty")),
            _ => panic!("Expected Error"),
        }
    }

    #[test]
    fn concatenate_intersects_row_and_column_ranges_but_concat_joins_them() {
        use crate::parser::parse_expression;
        let engine = crate::engine::test_helpers::TestEngine::new();
        engine.set_current_position("Sheet1", 2, 2);
        engine.set_cell("Sheet1", 1, 1, CellValue::Int(1));
        engine.set_cell("Sheet1", 1, 2, CellValue::Int(2));
        engine.set_cell("Sheet1", 2, 1, CellValue::Int(3));
        engine.set_cell("Sheet1", 3, 1, CellValue::Error("#N/A".into()));
        for (formula, expected) in [
            ("CONCATENATE(A1:B1,A1:A2)", CellValue::String("23".into())),
            ("CONCATENATE(A1:A1)", CellValue::String("1".into())),
            ("CONCATENATE(A1:B2)", CellValue::Error("#VALUE!".into())),
            ("CONCATENATE(C1:D1)", CellValue::Error("#VALUE!".into())),
            ("CONCATENATE(A1,A3)", CellValue::Error("#N/A".into())),
            ("CONCAT(A1:B1,A1:A2)", CellValue::String("1213".into())),
            ("CONCAT(A1:A3)", CellValue::Error("#N/A".into())),
        ] {
            let expr = parse_expression("Sheet1", formula).unwrap();
            assert_eq!(
                evaluate_expression(engine.ctx(), "Sheet1", &expr).unwrap(),
                expected,
                "{formula}"
            );
        }
    }

    #[test]
    fn test_eval_concat() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        let args = vec![str_expr("hello"), str_expr(" "), str_expr("world")];
        let result = eval_concat(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::String(s) => assert_eq!(s, "hello world"),
            _ => panic!("Expected String"),
        }
    }

    #[test]
    fn test_eval_textjoin() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        let args = vec![str_expr(","), bool_expr(true), str_expr("a"), str_expr("b")];
        let result = eval_textjoin(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::String(s) => assert_eq!(s, "a,b"),
            _ => panic!("Expected String"),
        }
    }

    fn bool_expr(b: bool) -> Expr {
        Expr::Literal(CellValue::Bool(b))
    }

    #[test]
    fn test_eval_textjoin_ignore_empty() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        // Test with ignore_empty = true and an empty string
        let args = vec![
            str_expr(","),
            bool_expr(true),
            str_expr("a"),
            str_expr(""),
            str_expr("b"),
        ];
        let result = eval_textjoin(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::String(s) => assert_eq!(s, "a,b"),
            _ => panic!("Expected String"),
        }
    }

    #[test]
    fn test_eval_numbervalue_default() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        let args = vec![str_expr("123.45")];
        let result = eval_numbervalue(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::Float(v) => assert!((v - 123.45).abs() < 1e-9),
            CellValue::Int(v) => assert_eq!(v, 123),
            _ => panic!("Expected numeric"),
        }
    }

    #[test]
    fn test_eval_numbervalue_with_group() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        let args = vec![str_expr("1,234.56"), str_expr("."), str_expr(",")];
        let result = eval_numbervalue(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::Float(v) => assert!((v - 1234.56).abs() < 1e-9),
            _ => panic!("Expected Float"),
        }
    }

    #[test]
    fn test_eval_numbervalue_invalid() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        let args = vec![str_expr("abc")];
        let result = eval_numbervalue(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::Error(e) => assert_eq!(e, "#VALUE!"),
            _ => panic!("Expected #VALUE! error"),
        }
    }

    #[test]
    fn test_eval_asc() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        let args = vec![str_expr("ＡＢＣ")]; // Fullwidth characters
        let result = eval_asc(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::String(s) => assert_eq!(s, "ABC"),
            _ => panic!("Expected String"),
        }
    }

    #[test]
    fn test_eval_jis() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        let args = vec![str_expr("ABC")];
        let result = eval_jis(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::String(s) => assert_eq!(s, "ＡＢＣ"),
            _ => panic!("Expected String"),
        }
    }

    #[test]
    fn test_eval_lenb() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        let args = vec![str_expr("hello")];
        let result = eval_lenb(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::Int(v) => assert_eq!(v, 5), // Byte length
            _ => panic!("Expected Int(5)"),
        }
    }

    #[test]
    fn test_eval_phonetic() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        let args = vec![str_expr("hello")];
        let result = eval_phonetic(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::String(s) => assert_eq!(s, "hello"),
            _ => panic!("Expected String"),
        }
    }

    #[test]
    fn test_eval_phonetic_non_string() {
        let engine = crate::engine::test_helpers::TestEngine::new();
        let ctx = engine.ctx();
        let args = vec![num_expr(123.0)];
        let result = eval_phonetic(ctx, "Sheet1", &args).unwrap();
        match result {
            CellValue::String(s) => assert_eq!(s, ""),
            _ => panic!("Expected empty String"),
        }
    }
}
