//! Accepted and refused worksheet date text.

use super::Date;

#[test]
fn date_cells_retain_valid_lexical_variants() {
    for text in [
        "-0001-02-28",
        "+10000-01-01",
        "2020-01-01t23:59:60z",
        "2020-01-01 00:00:00.1234567899-00:00",
    ] {
        assert_eq!(Date::new(text).unwrap().as_str(), text);
    }
    for bad in [
        "2020-01-01T01:02",
        "2020-01-01T01:02:03Z[UTC]",
        "2020-01-01T01:02:03+24:00",
    ] {
        assert!(Date::new(bad).is_err());
    }
}
