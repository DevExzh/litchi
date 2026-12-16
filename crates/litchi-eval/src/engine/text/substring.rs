use crate::engine::{EvalCtx, evaluate_expression, to_text};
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

pub(crate) fn eval_find(ctx: EvalCtx<'_>, current_sheet: &str, args: &[Expr]) -> Result<CellValue> {
    eval_find_like(ctx, current_sheet, args, true, "FIND")
}

pub(crate) fn eval_findb(
    ctx: EvalCtx<'_>,
    current_sheet: &str,
    args: &[Expr],
) -> Result<CellValue> {
    if args.len() < 2 || args.len() > 3 {
        return Ok(CellValue::Error(
            "FINDB expects 2 or 3 arguments (find_text, within_text, [start_num])".to_string(),
        ));
    }
    let find_text = evaluate_expression(ctx, current_sheet, &args[0])?;
    let needle = to_text(&find_text);
    let within_text = evaluate_expression(ctx, current_sheet, &args[1])?;
    let haystack = to_text(&within_text);
    let start_byte = if args.len() == 3 {
        let start_val = evaluate_expression(ctx, current_sheet, &args[2])?;
        match to_positive_int(&start_val) {
            Some(n) => n,
            None => {
                return Ok(CellValue::Error(
                    "FINDB start_num must be a positive integer".to_string(),
                ));
            },
        }
    } else {
        1
    };

    let prefixes = dbcs_byte_prefixes(&haystack);
    let total_bytes = *prefixes.last().unwrap_or(&0);
    if start_byte == 0 || start_byte > total_bytes.saturating_add(1) {
        return Ok(CellValue::Error(
            "FINDB start_num is out of range".to_string(),
        ));
    }
    if needle.is_empty() {
        return Ok(CellValue::Int(start_byte as i64));
    }

    let hay_chars: Vec<(usize, char)> = haystack.char_indices().collect();
    let hay_len = hay_chars.len();
    let start_idx = if start_byte > total_bytes {
        hay_len
    } else {
        char_index_from_dbcs_byte(&prefixes, start_byte).unwrap_or(hay_len)
    };

    let needle_char_len = needle.chars().count();
    if hay_len < needle_char_len || start_idx >= hay_len {
        return Ok(CellValue::Error(
            "FINDB could not find the text".to_string(),
        ));
    }

    for i in start_idx..=hay_len - needle_char_len {
        let start_byte_offset = hay_chars[i].0;
        let end_byte_offset = if i + needle_char_len < hay_len {
            hay_chars[i + needle_char_len].0
        } else {
            haystack.len()
        };
        let candidate = &haystack[start_byte_offset..end_byte_offset];
        if candidate == needle {
            let byte_position = prefixes[i] + 1;
            return Ok(CellValue::Int(byte_position as i64));
        }
    }

    Ok(CellValue::Error(
        "FINDB could not find the text".to_string(),
    ))
}

pub(crate) fn eval_search(
    ctx: EvalCtx<'_>,
    current_sheet: &str,
    args: &[Expr],
) -> Result<CellValue> {
    eval_find_like(ctx, current_sheet, args, false, "SEARCH")
}

pub(crate) fn eval_searchb(
    ctx: EvalCtx<'_>,
    current_sheet: &str,
    args: &[Expr],
) -> Result<CellValue> {
    if args.len() < 2 || args.len() > 3 {
        return Ok(CellValue::Error(
            "SEARCHB expects 2 or 3 arguments (find_text, within_text, [start_num])".to_string(),
        ));
    }
    let find_text = evaluate_expression(ctx, current_sheet, &args[0])?;
    let needle = to_text(&find_text);
    let within_text = evaluate_expression(ctx, current_sheet, &args[1])?;
    let haystack = to_text(&within_text);
    let start_byte = if args.len() == 3 {
        let start_val = evaluate_expression(ctx, current_sheet, &args[2])?;
        match to_positive_int(&start_val) {
            Some(n) => n,
            None => {
                return Ok(CellValue::Error(
                    "SEARCHB start_num must be a positive integer".to_string(),
                ));
            },
        }
    } else {
        1
    };

    let prefixes = dbcs_byte_prefixes(&haystack);
    let total_bytes = *prefixes.last().unwrap_or(&0);
    if start_byte == 0 || start_byte > total_bytes.saturating_add(1) {
        return Ok(CellValue::Error(
            "SEARCHB start_num is out of range".to_string(),
        ));
    }
    if needle.is_empty() {
        return Ok(CellValue::Int(start_byte as i64));
    }

    let hay_chars: Vec<(usize, char)> = haystack.char_indices().collect();
    let hay_len = hay_chars.len();
    let start_idx = if start_byte > total_bytes {
        hay_len
    } else {
        char_index_from_dbcs_byte(&prefixes, start_byte).unwrap_or(hay_len)
    };

    let needle_char_len = needle.chars().count();
    if hay_len < needle_char_len || start_idx >= hay_len {
        return Ok(CellValue::Error(
            "SEARCHB could not find the text".to_string(),
        ));
    }

    let needle_cmp = needle.to_lowercase();
    for i in start_idx..=hay_len - needle_char_len {
        let start_byte_offset = hay_chars[i].0;
        let end_byte_offset = if i + needle_char_len < hay_len {
            hay_chars[i + needle_char_len].0
        } else {
            haystack.len()
        };
        let candidate = &haystack[start_byte_offset..end_byte_offset];
        if candidate.to_lowercase() == needle_cmp {
            let byte_position = prefixes[i] + 1;
            return Ok(CellValue::Int(byte_position as i64));
        }
    }

    Ok(CellValue::Error(
        "SEARCHB could not find the text".to_string(),
    ))
}

fn eval_find_like(
    ctx: EvalCtx<'_>,
    current_sheet: &str,
    args: &[Expr],
    case_sensitive: bool,
    name: &str,
) -> Result<CellValue> {
    if args.len() < 2 || args.len() > 3 {
        return Ok(CellValue::Error(format!(
            "{name} expects 2 or 3 arguments (find_text, within_text, [start_num])"
        )));
    }
    let find_text = evaluate_expression(ctx, current_sheet, &args[0])?;
    let needle = to_text(&find_text);
    if needle.is_empty() {
        return Ok(CellValue::Error(format!(
            "{name} requires non-empty find_text"
        )));
    }
    let within_text = evaluate_expression(ctx, current_sheet, &args[1])?;
    let haystack = to_text(&within_text);
    let start_num = if args.len() == 3 {
        let start_val = evaluate_expression(ctx, current_sheet, &args[2])?;
        match to_positive_int(&start_val) {
            Some(n) => n,
            None => {
                return Ok(CellValue::Error(format!(
                    "{name} start_num must be a positive integer"
                )));
            },
        }
    } else {
        1
    };
    let hay_chars: Vec<(usize, char)> = haystack.char_indices().collect();
    let hay_len = hay_chars.len();
    if start_num == 0 || start_num > hay_len.saturating_add(1) {
        return Ok(CellValue::Error(format!(
            "{name} start_num is out of range"
        )));
    }
    let start_idx = start_num.saturating_sub(1);
    let needle_char_len = needle.chars().count();
    if needle_char_len == 0 {
        return Ok(CellValue::Int(start_num as i64));
    }
    if hay_len < needle_char_len || start_idx >= hay_len {
        return Ok(CellValue::Error(format!("{name} could not find the text")));
    }
    for i in start_idx..=hay_len - needle_char_len {
        let start_byte = hay_chars[i].0;
        let end_byte = if i + needle_char_len < hay_len {
            hay_chars[i + needle_char_len].0
        } else {
            haystack.len()
        };
        let candidate = &haystack[start_byte..end_byte];
        let matched = if case_sensitive {
            candidate == needle
        } else {
            candidate.to_lowercase() == needle.to_lowercase()
        };
        if matched {
            return Ok(CellValue::Int((i + 1) as i64));
        }
    }
    Ok(CellValue::Error(format!("{name} could not find the text")))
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
        match result {
            CellValue::Error(e) => assert!(e.contains("could not find")),
            _ => panic!("Expected Error - FIND is case sensitive"),
        }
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
