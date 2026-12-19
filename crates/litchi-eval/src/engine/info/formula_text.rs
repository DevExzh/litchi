//! The spelling Excel exposes through FORMULATEXT differs from the
//! expression stored in a worksheet. Preserve its original spacing.

use litchi_sheet::Cell;

fn identifier(c: char) -> bool {
    c.is_alphanumeric() || matches!(c, '_' | '.' | '$')
}

fn prefix<'a>(name: &'a str, prefix: &str) -> Option<&'a str> {
    let (head, tail) = name.split_at_checked(prefix.len())?;
    (head.eq_ignore_ascii_case(prefix) && !tail.is_empty()).then_some(tail)
}

/// A legacy scalar expression implicitly intersects a top-level range.
/// An array formula and a range passed to an aggregate keep the range.
fn starts_range(name: &str, tail: &str) -> bool {
    let Some(end) = tail.strip_prefix(':') else {
        return false;
    };
    let end = &end[..end.find(|c| !identifier(c)).unwrap_or(end.len())];
    Cell::from_a1(name).is_ok() && Cell::from_a1(end).is_ok()
}

pub(super) fn display(formula: &str, array: bool) -> String {
    let formula = formula.strip_prefix('=').unwrap_or(formula);
    let mut text = String::with_capacity(formula.len() + 1);
    text.push('=');
    let mut rest = formula;
    let mut closings = Vec::new();
    let mut quote = None;
    let mut brackets = 0usize;
    while let Some(ch) = rest.chars().next() {
        if quote.is_none() && brackets == 0 && identifier(ch) {
            let end = rest.find(|c| !identifier(c)).unwrap_or(rest.len());
            let (token, tail) = rest.split_at(end);
            rest = tail;
            if tail.starts_with('!') {
                text.push_str(token);
                continue;
            }
            let name = prefix(token, "_xlpm.")
                .or_else(|| prefix(token, "_xleta."))
                .unwrap_or(token);
            if let Some(parameter) = prefix(token, "_xlop.") {
                text.push('[');
                text.push_str(parameter);
                text.push(']');
                continue;
            }
            let implicit = !array && closings.is_empty() && !text.ends_with(['@', '!']);
            if let Some(arguments) = tail.strip_prefix('(') {
                if name.eq_ignore_ascii_case("SINGLE") {
                    text.push('@');
                    closings.push(None);
                    rest = arguments;
                    continue;
                }
                if name.eq_ignore_ascii_case("ANCHORARRAY") {
                    if implicit {
                        text.push('@');
                    }
                    closings.push(Some('#'));
                    rest = arguments;
                    continue;
                }
                if implicit && name.eq_ignore_ascii_case("UNIQUE") {
                    text.push('@');
                }
            } else if implicit && starts_range(name, tail) {
                text.push('@');
            }
            text.push_str(name);
            continue;
        }
        rest = &rest[ch.len_utf8()..];
        if quote == Some(ch) {
            quote = None;
        } else if quote.is_none() {
            match ch {
                '"' | '\'' if brackets == 0 => quote = Some(ch),
                '[' => brackets += 1,
                ']' => brackets = brackets.saturating_sub(1),
                '(' if brackets == 0 => closings.push(Some(')')),
                ')' if brackets == 0 => {
                    if let Some(end) = closings.pop().unwrap_or(Some(')')) {
                        text.push(end);
                    }
                    continue;
                },
                _ => {},
            }
        }
        text.push(ch);
    }
    text
}

#[cfg(test)]
mod tests {
    use super::display;

    #[test]
    fn show_intersection_and_spill_operators_in_their_original_context() {
        assert_eq!(display("A1:A2+B1:B2", false), "=@A1:A2+@B1:B2");
        assert_eq!(display("SINGLE(A1:A2)+B1:B2", true), "=@A1:A2+B1:B2");
        assert_eq!(display("SUM(A1:A2)", false), "=SUM(A1:A2)");
        assert_eq!(display("ANCHORARRAY(A1)", false), "=@A1#");
        assert_eq!(display("ANCHORARRAY(A1)", true), "=A1#");
        assert_eq!(
            display("SUM(ANCHORARRAY(OFFSET(B2,1,1)),ANCHORARRAY( A2))", false),
            "=SUM(OFFSET(B2,1,1)#, A2#)"
        );
    }

    #[test]
    fn keep_quoted_names_and_table_headers_intact() {
        assert_eq!(
            display(r#"IF(A2,"SINGLE(B3)",'東京 ANCHORARRAY(A1)'!D4)"#, false),
            r#"=IF(A2,"SINGLE(B3)",'東京 ANCHORARRAY(A1)'!D4)"#
        );
        assert_eq!(
            display(
                "LAMBDA(_xlpm.f,_xlop.x,_xlpm.f(_xlpm.x))(_xleta.COUNT,Table[_xlpm.x])",
                true
            ),
            "=LAMBDA(f,[x],f(x))(COUNT,Table[_xlpm.x])"
        );
    }
}
