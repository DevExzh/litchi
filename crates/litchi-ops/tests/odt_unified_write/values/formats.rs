//! Number styles written by Writer and precision chosen for new cell values.
use super::{
    super::{File, flat_table, open_bytes},
    CELL, MODES, check, cli, flat_xml, one_cell, reopen, set,
};

fn formatted(version: &str, language: &str, country: &str, other: &str) -> File {
    let style = format!(
        r#"{other}<number:number-style style:name="N" number:language="{language}" number:country="{country}"><number:number number:decimal-places="2" number:min-integer-digits="1" number:grouping="true"/></number:number-style><style:style style:name="C" style:family="table-cell" style:data-style-name="N"/>"#
    );
    styled(
        version,
        &style,
        r#"office:value-type="float" office:value="1""#,
    )
}

fn styled(version: &str, style: &str, value: &str) -> File {
    let file = flat_table(
        "",
        "<table:table-column/>",
        &format!(
            r#"<table:table-row><table:table-cell table:style-name="C" {value}><text:p>1</text:p></table:table-cell></table:table-row>"#
        ),
    );
    let xml = String::from_utf8(file.to_bytes().unwrap()).unwrap()
        .replace(r#"office:version="1.3""#, &format!(r#"office:version="{version}""#))
        .replace("<office:document ",r#"<office:document xmlns:number="urn:oasis:names:tc:opendocument:xmlns:datastyle:1.0" xmlns:loext="urn:org:documentfoundation:names:experimental:office:xmlns:loext:1.0" "#)
        .replace("<office:automatic-styles>", &format!("<office:automatic-styles>{style}"));
    open_bytes(xml.into_bytes()).unwrap()
}

#[test]
fn current_writer_files_keep_their_number_style() {
    let file = formatted("1.4", "de", "DE", "");
    let edit = file.set(CELL, cli([("value", "2")])).unwrap();
    check(&reopen(&edit), CELL, &[("text", "2,00"), ("value", "2")]);
    assert!(flat_xml(&edit).contains(r#"table:style-name="C""#));
}

#[test]
fn an_unrelated_fraction_does_not_hide_the_edited_number_style() {
    let fraction = r#"<number:number-style style:name="F"><number:fraction number:min-integer-digits="0" number:min-numerator-digits="1" loext:max-numerator-digits="1" number:min-denominator-digits="1" number:max-denominator-value="9"/></number:number-style>"#;
    let file = formatted("1.3", "en", "US", fraction);
    let edit = file.set(CELL, cli([("value", "7")])).unwrap();
    check(&edit, CELL, &[("text", "7.00")]);
    assert!(flat_xml(&edit).contains(fraction));
}

#[test]
fn generated_precision_tracks_each_replacement_and_replays() {
    let mut file = one_cell("", "<text:p/>");
    for value in ["1", "2.5", "0.125", "1"] {
        file = reopen(&file.set(CELL, cli([("value", value)])).unwrap());
        check(&file, CELL, &[("text", value), ("value", value)]);
        assert!(file.dump().unwrap().items().iter().any(|i| {
            i.props
                .as_ref()
                .is_some_and(|p| p.get(litchi_ops::Key::wire("value")).is_some())
        }));
    }
    for mode in MODES {
        let changes = ["2.5", "0.125"].map(|v| set(CELL, &[("value", v)]));
        let edit = file.batch(changes, mode).unwrap();
        check(edit.file(), CELL, &[("text", "0.125"), ("value", "0.125")]);
    }
}

#[test]
fn french_grouping_uses_writer_nonbreaking_spaces() {
    let file = formatted("1.3", "fr", "FR", "");
    let edit = file.set(CELL, cli([("value", "-1234567.005")])).unwrap();
    check(&edit, CELL, &[("text", "-1\u{a0}234\u{a0}567,01")]);
}

#[test]
fn swiss_german_never_uses_germanys_separators() {
    let file = formatted("1.3", "de", "CH", "");
    let edit = file.set(CELL, cli([("value", "-1234567.005")])).unwrap();
    check(&edit, CELL, &[("text", "-1'234'567.01")]);
}

#[test]
fn writer_default_currency_uses_its_sign_once() {
    let file = styled(
        "1.4",
        r##"<number:currency-style style:name="NP0" style:volatile="true" number:language="en" number:country="US"><number:currency-symbol>$</number:currency-symbol><number:number number:decimal-places="2" number:grouping="true"/></number:currency-style>
    <number:currency-style style:name="N" number:language="en" number:country="US"><style:text-properties fo:color="#ff0000"/><number:text>-</number:text><number:currency-symbol>$</number:currency-symbol><number:number number:decimal-places="2" number:grouping="true"/><style:map style:condition="value()&gt;=0" style:apply-style-name="NP0"/></number:currency-style>
    <style:style style:name="C" style:family="table-cell" style:data-style-name="N"/>"##,
        r#"office:value-type="currency" office:currency="USD" office:value="1""#,
    );
    for (value, expected) in [
        ("USD 1234.5", "$1,234.50"),
        ("USD -1234.5", "-$1,234.50"),
        ("USD -0.001", "-$0.00"),
        ("USD 0", "$0.00"),
    ] {
        let edit = file.set(CELL, cli([("value", value)])).unwrap();
        check(&edit, CELL, &[("text", expected)]);
    }
}

#[test]
fn english_clock_uses_twelve_hours_across_noon_and_midnight() {
    let file = styled(
        "1.4",
        r#"<number:time-style style:name="N" number:language="en" number:country="US"><number:hours number:style="long"/><number:text>:</number:text><number:minutes number:style="long"/><number:text>:</number:text><number:seconds number:style="long"/><number:text> </number:text><number:am-pm/></number:time-style><style:style style:name="C" style:family="table-cell" style:data-style-name="N"/>"#,
        r#"office:value-type="time" office:time-value="PT1H""#,
    );
    for (value, expected) in [
        ("09:05:07", "09:05:07 AM"),
        ("12:05:07", "12:05:07 PM"),
        ("00:05:07", "12:05:07 AM"),
        ("23:59:59", "11:59:59 PM"),
    ] {
        let edit = file.set(CELL, cli([("value", value)])).unwrap();
        check(&edit, CELL, &[("text", expected)]);
    }
}

#[test]
fn french_language_date_uses_writers_four_digit_year() {
    let file = styled(
        "1.4",
        r#"<number:date-style style:name="N" number:language="fr" number:country="FR" number:automatic-order="true" number:format-source="language"><number:day/><number:text>/</number:text><number:month/><number:text>/</number:text><number:year/></number:date-style><style:style style:name="C" style:family="table-cell" style:data-style-name="N"/>"#,
        r#"office:value-type="date" office:date-value="2024-02-29""#,
    );
    let edit = file.set(CELL, cli([("value", "2030-07-09")])).unwrap();
    check(&edit, CELL, &[("text", "09/07/2030")]);
}

#[test]
fn very_small_numbers_round_only_the_display_at_writers_precision_limit() {
    let file = one_cell("", "<text:p/>");
    for (value, last) in [
        ("5e-324", "0"),
        ("1e-99", "0"),
        ("5e-99", "1"),
        ("1e-98", "1"),
    ] {
        let edited = file.set(CELL, cli([("value", value)])).unwrap();
        let expected = format!("0.{}{last}", "0".repeat(97));
        check(&edited, CELL, &[("text", &expected)]);
        assert!(flat_xml(&edited).contains(r#"number:decimal-places="98""#));
        let stored = super::prop(&edited, CELL, "value").unwrap();
        assert_eq!(
            stored.parse::<f64>().unwrap(),
            value.parse::<f64>().unwrap()
        );
    }
}

#[test]
fn imported_styles_can_keep_more_than_fifteen_fractional_places() {
    let src = formatted("1.4", "de", "DE", "");
    let xml = flat_xml(&src).replace(
        r#"number:decimal-places="2""#,
        r#"number:decimal-places="17""#,
    );
    let file = open_bytes(xml.into_bytes()).unwrap();
    let edit = file.set(CELL, cli([("value", "2.5")])).unwrap();
    check(&edit, CELL, &[("text", "2,50000000000000000")]);
}
