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
        let unclear = digits
            // Signs, currencies, months and the halves of a day.
            && text.split(|c: char| !c.is_alphabetic())
                .filter(|word| !word.is_empty())
                .all(|word| {
                    let word = word.to_lowercase();
                    static WORDS: &str = "january february march april may june july august \
                                          september october november december";
                    (!text.starts_with(char::is_alphabetic)
                        && matches!(&*word, "a" | "p" | "am" | "pm" | "e"))
                        || word.len() > 2 && WORDS.split(' ').any(|month| month.starts_with(&word))
                });
        if unclear { Self::Unclear } else { Self::Text }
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
