//! The words a merge assignment accepts besides A1 ranges.

/// What a word asks for.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub(crate) enum MergeWord {
    Merge,
    Unmerge,
    Sweep,
}

const WORDS: [(&str, MergeWord); 11] = [
    ("true", MergeWord::Merge),
    ("1", MergeWord::Merge),
    ("yes", MergeWord::Merge),
    ("false", MergeWord::Unmerge),
    ("", MergeWord::Unmerge),
    ("0", MergeWord::Unmerge),
    ("no", MergeWord::Unmerge),
    ("none", MergeWord::Unmerge),
    ("empty", MergeWord::Unmerge),
    ("unmerge", MergeWord::Unmerge),
    ("sweep", MergeWord::Sweep),
];

/// The meaning of `text`, or `None` when it must name ranges.
#[inline(never)]
pub(crate) fn merge_word(text: &str) -> Option<MergeWord> {
    let text = text.trim();
    WORDS
        .iter()
        .find(|(word, _)| text.eq_ignore_ascii_case(word))
        .map(|&(_, meaning)| meaning)
}
