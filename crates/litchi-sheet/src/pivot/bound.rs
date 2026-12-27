//! How Excel reads the operand of a label filter.

/// A label or an operand. Excel reads the text of both as in a cell.
#[derive(Clone, Copy, PartialEq)]
pub(super) enum Bound {
    Number(f64),
    Text,
    /// Excel can read a number, a date or a time in this text.
    Unclear,
}

impl Bound {
    pub(super) fn of(text: &str) -> Self {
        let text = text.trim();
        let digits = text.contains(|c: char| c.is_ascii_digit());
        if digits
            && let Ok(number) = text.parse::<f64>()
            && number.is_finite()
        {
            return Self::Number(number);
        }
        if !digits {
            return Self::Text;
        }
        // Signs, currencies, months and the halves of a day leave the text
        // unclear. Any other word makes it a text.
        static MONTHS: &[&str] = &[
            "january",
            "february",
            "march",
            "april",
            "may",
            "june",
            "july",
            "august",
            "september",
            "october",
            "november",
            "december",
        ];
        let named = text.starts_with(char::is_alphabetic);
        for word in text.split(|c: char| !c.is_alphabetic()) {
            // One or two letters can shorten the halves of a day only.
            let names = match word.len() {
                0 => continue,
                1 | 2 if named => return Self::Text,
                1 | 2 => &["am", "pm", "e"],
                _ => MONTHS,
            };
            if !names.iter().any(|name| {
                name.get(..word.len())
                    .is_some_and(|start| super::selection::alike(start, word))
            }) {
                return Self::Text;
            }
        }
        Self::Unclear
    }
}

#[cfg(test)]
mod tests {
    use super::Bound::{self, Number, Text, Unclear};

    #[test]
    fn operands_that_excel_may_convert_are_not_text() {
        for (text, bound) in [
            ("10.0", Number(10.0)),
            (" +10", Number(10.0)),
            ("1e1", Number(10.0)),
            ("007", Number(7.0)),
            ("1000%", Unclear),
            ("(4)", Unclear),
            ("1/2", Unclear),
            ("2023-10-02", Unclear),
            ("5 May", Unclear),
            ("12 pm", Unclear),
            ("1e999", Unclear),
            ("A5", Text),
            ("Store 12", Text),
            ("May", Text),
            ("inf", Text),
            ("(blank)", Text),
        ] {
            assert!(Bound::of(text) == bound, "{text}");
        }
    }
}
