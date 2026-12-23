//! The words a merge assignment accepts besides A1 ranges.

/// What a word asks for.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub(crate) enum MergeWord {
    Merge,
    Unmerge,
    Sweep,
}

/// The accepted words: three that merge, seven that unmerge, one that sweeps.
const WORDS: &str = "true,1,yes,,false,0,no,none,empty,unmerge,sweep";

/// The meaning of `text`, or `None` when it must name ranges.
pub(crate) fn merge_word(text: &str) -> Option<MergeWord> {
    let text = text.trim();
    let at = WORDS
        .split(',')
        .position(|word| text.eq_ignore_ascii_case(word))?;
    Some(match at {
        0..3 => MergeWord::Merge,
        3..10 => MergeWord::Unmerge,
        _ => MergeWord::Sweep,
    })
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn words_keep_their_meaning_and_ranges_are_not_words() {
        for (words, meaning) in [
            ("TRUE|1| yes ", MergeWord::Merge),
            ("|false|0|no|None|empty|unmerge", MergeWord::Unmerge),
            ("Sweep", MergeWord::Sweep),
        ] {
            for word in words.split('|') {
                assert_eq!(merge_word(word), Some(meaning), "{word:?}");
            }
        }
        for text in ["A1:B2", "true,1", ",", "y"] {
            assert_eq!(merge_word(text), None, "{text:?}");
        }
    }
}
