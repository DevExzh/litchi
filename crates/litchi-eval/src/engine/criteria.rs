use litchi_core::sheet::CellValue;

use super::{to_number, to_text};

mod condition;
pub(super) use condition::Condition;

pub(crate) enum CriteriaOperator {
    Eq,
    Ne,
    Gt,
    Ge,
    Lt,
    Le,
}

pub(crate) enum CriteriaValue {
    Number(f64),
    Text(String),
}

pub(crate) struct Criteria {
    pub(crate) op: CriteriaOperator,
    pub(crate) rhs: CriteriaValue,
}

fn split_operator(s: &str) -> (CriteriaOperator, &str) {
    // Operators are ASCII, so prefix stripping never splits a character.
    if let Some(rest) = s.strip_prefix(">=") {
        (CriteriaOperator::Ge, rest)
    } else if let Some(rest) = s.strip_prefix("<=") {
        (CriteriaOperator::Le, rest)
    } else if let Some(rest) = s.strip_prefix("<>") {
        (CriteriaOperator::Ne, rest)
    } else if let Some(rest) = s.strip_prefix('>') {
        (CriteriaOperator::Gt, rest)
    } else if let Some(rest) = s.strip_prefix('<') {
        (CriteriaOperator::Lt, rest)
    } else if let Some(rest) = s.strip_prefix('=') {
        (CriteriaOperator::Eq, rest)
    } else {
        (CriteriaOperator::Eq, s)
    }
}

pub(crate) fn parse_criteria(spec: &str) -> Option<Criteria> {
    let s = spec.trim();
    let (op, rest) = split_operator(s);
    let rhs_str = rest.trim();
    if rhs_str.is_empty() {
        return Some(Criteria {
            op,
            rhs: CriteriaValue::Text(String::new()),
        });
    }

    if let Ok(n) = rhs_str.parse::<f64>() {
        Some(Criteria {
            op,
            rhs: CriteriaValue::Number(n),
        })
    } else {
        Some(Criteria {
            op,
            rhs: CriteriaValue::Text(rhs_str.to_string()),
        })
    }
}

/// Fold case variants such as σ and ς without expanding ß into two letters.
pub(super) fn fold_char(c: char) -> char {
    fn single(mut mapping: impl Iterator<Item = char>) -> Option<char> {
        let first = mapping.next()?;
        mapping.next().is_none().then_some(first)
    }

    if c.is_ascii() {
        return c.to_ascii_lowercase();
    }
    single(c.to_uppercase())
        .and_then(|upper| single(upper.to_lowercase()))
        .unwrap_or(c)
}

/// Excel sorts punctuation before digits and letters, with arithmetic
/// comparison symbols at the end of the punctuation group.
pub(super) fn text_cmp(a: &str, b: &str) -> std::cmp::Ordering {
    fn key(c: char) -> (u8, char) {
        let group = match c {
            '+' | '<' | '=' | '>' => 1,
            c if c.is_ascii_punctuation() || c.is_ascii_whitespace() => 0,
            _ => 2,
        };
        (group, fold_char(c))
    }
    a.chars().map(key).cmp(b.chars().map(key))
}

/// In Excel patterns a tilde quotes the next character and a trailing
/// tilde is ignored. Keep the escapes understood by the shared matcher.
pub(super) fn excel_pattern(s: &str) -> std::borrow::Cow<'_, str> {
    if !s.contains('~') {
        return s.into();
    }
    let mut pattern = String::with_capacity(s.len());
    let mut chars = s.chars();
    while let Some(c) = chars.next() {
        if c == '~' {
            let Some(literal) = chars.next() else { break };
            if matches!(literal, '*' | '?' | '~') {
                pattern.push('~');
            }
            pattern.push(literal);
        } else {
            pattern.push(c);
        }
    }
    pattern.into()
}

pub(super) fn text_equal(a: &str, b: &str) -> bool {
    if a.is_ascii() && b.is_ascii() {
        a.eq_ignore_ascii_case(b)
    } else {
        a.chars().map(fold_char).eq(b.chars().map(fold_char))
    }
}

/// Match a complete criterion, or locate the first matching substring for
/// SEARCH. Return a character offset, independent of the UTF-8 byte width.
/// On a mismatch only the latest star can consume more characters. Once
/// its preceding segment matches, a later occurrence of that segment
/// cannot give the rest of the pattern any more room.
pub(super) fn wildcard_position(pattern: &str, text: &str, search: bool) -> Option<usize> {
    let mut pattern = pattern.chars().peekable();
    let mut text = text.chars();
    // Reserve one character per literal or question mark. Each retry
    // consumes one spare character, even across multiple stars.
    let mut width = 0;
    let mut tokens = pattern.clone();
    while let Some(ch) = tokens.next() {
        if ch == '*' {
            continue;
        }
        if ch == '~' && matches!(tokens.peek(), Some('*' | '?' | '~')) {
            tokens.next();
        }
        width += 1;
    }
    if width == 0 && pattern.peek().is_some() {
        return Some(0);
    }
    let mut spare = text.clone().count().checked_sub(width)?;
    // SEARCH can skip characters before its first segment. An explicit
    // leading star instead keeps the result at the requested start.
    let mut retry = search.then(|| (pattern.clone(), text.clone(), true));
    let mut start = 0;
    loop {
        match pattern.next() {
            None if search || text.as_str().is_empty() => return Some(start),
            Some('*') if pattern.peek().is_none() => return Some(start),
            Some('*') => {
                retry = Some((pattern.clone(), text.clone(), false));
                continue;
            },
            Some('?') => {
                text.next()?;
                continue;
            },
            Some(mut literal) => {
                if literal == '~' && matches!(pattern.peek(), Some('*' | '?' | '~')) {
                    literal = pattern.next()?;
                }
                let ch = text.next()?;
                if ch == literal {
                    continue;
                }
                let equal = if ch.is_ascii() && literal.is_ascii() {
                    ch.eq_ignore_ascii_case(&literal)
                } else if search {
                    ch.to_lowercase().eq(literal.to_lowercase())
                } else {
                    fold_char(ch) == fold_char(literal)
                };
                if equal {
                    continue;
                }
            },
            None => {},
        }
        let (tail, after_star, scanning) = retry.as_mut()?;
        spare = spare.checked_sub(1)?;
        after_star.next()?;
        if *scanning {
            start += 1;
        }
        text = after_star.clone();
        pattern = tail.clone();
    }
}

pub(super) fn wildcard_match(mut pattern: &str, text: &str) -> bool {
    // Match the fixed-width suffix from the end so a long near miss after
    // the last star isn't retried at every position. Leave escapes to the
    // forward matcher, which knows whether a tilde quotes the star.
    let mut rest = text.chars();
    if let Some((head, tail)) = pattern.rsplit_once('*')
        && !head.ends_with('~')
        && !tail.contains('~')
    {
        for literal in tail.chars().rev() {
            let Some(ch) = rest.next_back() else {
                return false;
            };
            if literal != '?' && fold_char(ch) != fold_char(literal) {
                return false;
            }
        }
        pattern = &pattern[..=head.len()];
    }
    wildcard_position(pattern, rest.as_str(), false).is_some()
}

pub(crate) fn matches_criteria(value: &CellValue, criteria: &Criteria) -> bool {
    match &criteria.rhs {
        CriteriaValue::Number(target) => {
            if let Some(v) = to_number(value) {
                match criteria.op {
                    CriteriaOperator::Eq => v == *target,
                    CriteriaOperator::Ne => v != *target,
                    CriteriaOperator::Gt => v > *target,
                    CriteriaOperator::Ge => v >= *target,
                    CriteriaOperator::Lt => v < *target,
                    CriteriaOperator::Le => v <= *target,
                }
            } else {
                false
            }
        },
        CriteriaValue::Text(pattern)
            if matches!(criteria.op, CriteriaOperator::Eq | CriteriaOperator::Ne)
                && pattern.contains(['*', '?', '~']) =>
        {
            let equal = matches!(value, CellValue::String(s) if wildcard_match(pattern, s));
            equal == matches!(criteria.op, CriteriaOperator::Eq)
        },
        CriteriaValue::Text(pattern) => {
            let text = to_text(value);
            match criteria.op {
                CriteriaOperator::Eq | CriteriaOperator::Ne => {
                    let equal = text_equal(&text, pattern);
                    equal == matches!(criteria.op, CriteriaOperator::Eq)
                },
                CriteriaOperator::Gt => text > *pattern,
                CriteriaOperator::Ge => text >= *pattern,
                CriteriaOperator::Lt => text < *pattern,
                CriteriaOperator::Le => text <= *pattern,
            }
        },
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn non_ascii_criteria_do_not_split_characters() {
        for (spec, expected) in [
            ("Köln", "Köln"),
            ("ö", "ö"),
            ("<>Köln", "Köln"),
            (">é", "é"),
        ] {
            match parse_criteria(spec).expect("criteria").rhs {
                CriteriaValue::Text(text) => assert_eq!(text, expected),
                CriteriaValue::Number(_) => panic!("expected text for {spec}"),
            }
        }
    }

    #[test]
    fn test_parse_criteria_empty() {
        let result = parse_criteria("");
        assert!(result.is_some());
        let crit = result.unwrap();
        match crit.rhs {
            CriteriaValue::Text(s) => assert_eq!(s, ""),
            _ => panic!("Expected empty text"),
        }
    }

    #[test]
    fn test_parse_criteria_number() {
        let crit = parse_criteria("42").unwrap();
        match crit.rhs {
            CriteriaValue::Number(n) => assert_eq!(n, 42.0),
            _ => panic!("Expected number"),
        }
    }

    #[test]
    fn test_parse_criteria_text() {
        let crit = parse_criteria("hello").unwrap();
        match crit.rhs {
            CriteriaValue::Text(s) => assert_eq!(s, "hello"),
            _ => panic!("Expected text"),
        }
    }

    #[test]
    fn test_parse_criteria_eq() {
        let crit = parse_criteria("=5").unwrap();
        match crit.op {
            CriteriaOperator::Eq => {},
            _ => panic!("Expected Eq operator"),
        }
        match crit.rhs {
            CriteriaValue::Number(n) => assert_eq!(n, 5.0),
            _ => panic!("Expected number"),
        }
    }

    #[test]
    fn test_parse_criteria_gt() {
        let crit = parse_criteria(">10").unwrap();
        match crit.op {
            CriteriaOperator::Gt => {},
            _ => panic!("Expected Gt operator"),
        }
        match crit.rhs {
            CriteriaValue::Number(n) => assert_eq!(n, 10.0),
            _ => panic!("Expected number"),
        }
    }

    #[test]
    fn test_parse_criteria_lt() {
        let crit = parse_criteria("<5").unwrap();
        match crit.op {
            CriteriaOperator::Lt => {},
            _ => panic!("Expected Lt operator"),
        }
    }

    #[test]
    fn test_parse_criteria_ge() {
        let crit = parse_criteria(">=100").unwrap();
        match crit.op {
            CriteriaOperator::Ge => {},
            _ => panic!("Expected Ge operator"),
        }
        match crit.rhs {
            CriteriaValue::Number(n) => assert_eq!(n, 100.0),
            _ => panic!("Expected number"),
        }
    }

    #[test]
    fn test_parse_criteria_le() {
        let crit = parse_criteria("<=50").unwrap();
        match crit.op {
            CriteriaOperator::Le => {},
            _ => panic!("Expected Le operator"),
        }
    }

    #[test]
    fn test_parse_criteria_ne() {
        let crit = parse_criteria("<>0").unwrap();
        match crit.op {
            CriteriaOperator::Ne => {},
            _ => panic!("Expected Ne operator"),
        }
    }

    #[test]
    fn text_criteria_match_case_and_escaped_wildcards_without_a_grid() {
        for (pattern, text, expected) in [
            ("BÉ*", "bébé", true),
            ("~?", "?", true),
            ("~?", "x", false),
            ("~*", "*", true),
            ("~*", "~", false),
            ("~x", "~x", true),
            ("*~?", "end?", true),
            ("~~*", "~end", true),
            ("*?~", "end~", true),
            ("*a?b", "A🪴B", true),
            ("*~*?*~~*", "🌱*ä~", true),
            ("*~*?*~~*", "*ä", false),
            ("*?*a*?*", "🌱a🌱", true),
            ("*?*a*?*", "🌱a", false),
            ("?*a", "a", false),
            ("a*a", "aaa", true),
            ("*ab*ac", "abababac", true),
            ("*ab*ac", "ababaca", false),
            ("**", "", true),
        ] {
            assert_eq!(wildcard_match(pattern, text), expected, "{pattern} {text}");
        }
        let text = "x".repeat(32_767);
        let pattern = "?".repeat(250) + "*";
        assert!(wildcard_match(&pattern, &text));
        assert!(wildcard_match(&"*".repeat(200), &text));
        assert!(!wildcard_match(&format!("*{}y", "x".repeat(200)), &text));
        let numeric = CellValue::Int(123);
        assert!(!matches_criteria(&numeric, &parse_criteria("*").unwrap()));
    }

    #[test]
    fn test_wildcard_match_exact() {
        assert!(wildcard_match("hello", "hello"));
        assert!(!wildcard_match("hello", "world"));
    }

    #[test]
    fn test_wildcard_match_star() {
        assert!(wildcard_match("*", "anything"));
        assert!(wildcard_match("h*o", "hello"));
        assert!(wildcard_match("h*", "hello"));
        assert!(wildcard_match("*o", "hello"));
        assert!(!wildcard_match("h*z", "hello"));
    }

    #[test]
    fn test_wildcard_match_question() {
        assert!(wildcard_match("h?llo", "hello"));
        assert!(wildcard_match("?????", "hello"));
        assert!(!wildcard_match("????", "hello"));
    }

    #[test]
    fn test_wildcard_match_mixed() {
        assert!(wildcard_match("h*l?o", "hello"));
        assert!(wildcard_match("*e?lo", "hello"));
    }

    #[test]
    fn test_matches_criteria_number_eq() {
        let crit = Criteria {
            op: CriteriaOperator::Eq,
            rhs: CriteriaValue::Number(10.0),
        };
        assert!(matches_criteria(&CellValue::Int(10), &crit));
        assert!(matches_criteria(&CellValue::Float(10.0), &crit));
        assert!(!matches_criteria(&CellValue::Int(5), &crit));
    }

    #[test]
    fn test_matches_criteria_number_gt() {
        let crit = Criteria {
            op: CriteriaOperator::Gt,
            rhs: CriteriaValue::Number(10.0),
        };
        assert!(matches_criteria(&CellValue::Int(15), &crit));
        assert!(!matches_criteria(&CellValue::Int(10), &crit));
        assert!(!matches_criteria(&CellValue::Int(5), &crit));
    }

    #[test]
    fn test_matches_criteria_text_eq() {
        let crit = Criteria {
            op: CriteriaOperator::Eq,
            rhs: CriteriaValue::Text("apple".to_string()),
        };
        assert!(matches_criteria(
            &CellValue::String("apple".to_string()),
            &crit
        ));
        assert!(!matches_criteria(
            &CellValue::String("banana".to_string()),
            &crit
        ));
    }

    #[test]
    fn test_matches_criteria_text_wildcard() {
        let crit = Criteria {
            op: CriteriaOperator::Eq,
            rhs: CriteriaValue::Text("a*e".to_string()),
        };
        assert!(matches_criteria(
            &CellValue::String("apple".to_string()),
            &crit
        ));
        assert!(matches_criteria(
            &CellValue::String("axe".to_string()),
            &crit
        ));
        assert!(!matches_criteria(
            &CellValue::String("banana".to_string()),
            &crit
        ));
    }

    #[test]
    fn test_matches_criteria_text_gt() {
        let crit = Criteria {
            op: CriteriaOperator::Gt,
            rhs: CriteriaValue::Text("m".to_string()),
        };
        assert!(matches_criteria(&CellValue::String("z".to_string()), &crit));
        assert!(!matches_criteria(
            &CellValue::String("a".to_string()),
            &crit
        ));
    }

    #[test]
    fn test_matches_criteria_non_number() {
        let crit = Criteria {
            op: CriteriaOperator::Eq,
            rhs: CriteriaValue::Number(10.0),
        };
        assert!(!matches_criteria(
            &CellValue::String("hello".to_string()),
            &crit
        ));
        assert!(!matches_criteria(&CellValue::Bool(true), &crit));
    }
}
