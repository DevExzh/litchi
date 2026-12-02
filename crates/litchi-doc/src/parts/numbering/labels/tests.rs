use super::*;

#[test]
fn roman_and_letters_follow_word() {
    assert_eq!(roman(1994).as_deref(), Some("MCMXCIV"));
    assert_eq!(roman(0), None);
    assert_eq!(letters(1, b'A').as_deref(), Some("A"));
    assert_eq!(letters(27, b'a').as_deref(), Some("aa"));
    assert_eq!(letters(53, b'A').as_deref(), Some("AAA"));
    assert_eq!(letters(0, b'A'), None);
}

#[test]
fn english_words() {
    assert_eq!(english_cardinal(21).as_deref(), Some("twenty-one"));
    assert_eq!(english_cardinal(105).as_deref(), Some("one hundred five"));
    assert_eq!(english_ordinal(1).as_deref(), Some("first"));
    assert_eq!(english_ordinal(20).as_deref(), Some("twentieth"));
    assert_eq!(english_ordinal(42).as_deref(), Some("forty-second"));
    assert_eq!(ordinal_suffix(11), "th");
    assert_eq!(ordinal_suffix(22), "nd");
    assert_eq!(capitalized("one".to_owned()), "One");
}
