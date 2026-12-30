//! Cached values, display text and formulas in Writer tables.
use super::{
    CELL, FileFormat, flat_xml,
    marks::{add, check},
    one_cell, open, prop, reopen, text,
};
use litchi_ops::{
    BatchMode, Code, ItemResult, Key, Props,
    batch::{Options, Unsupported},
    create, props,
};

const SECOND: &str = "/body/tbl[1]/tr[1]/tc[2]";
fn cli<'a>(pairs: impl IntoIterator<Item = (&'a str, &'a str)>) -> Props<'static> {
    let args = pairs
        .into_iter()
        .map(|(k, v)| format!("{k}={v}"))
        .collect::<Vec<_>>();
    Props::from_cli(&args).unwrap().into_owned()
}
fn set<'a>(path: &'a str, pairs: &[(&str, &str)]) -> litchi_ops::BatchItem<'a> {
    let mut item = super::marks::set(path, &[]);
    item.props = Some(cli(pairs.iter().copied()));
    item
}

const MODES: [BatchMode; 2] = [BatchMode::Atomic, BatchMode::BestEffort];

#[test]
fn values_round_trip_in_new_and_existing_writer_tables() {
    let empty = create(FileFormat::Odt).unwrap();
    let table = add("/body", "table", &[("rows", "2"), ("cols", "2")]);
    let new = empty.batch([table.clone()], BatchMode::Atomic).unwrap();
    for file in [new.file(), &open("corpus/writer-table.odt")] {
        let other = text(file, SECOND);
        for (wire, kind, display) in [
            ("-3.25", "float", "-3.25"),
            ("2024-02-29", "date", "2024-02-29"),
            ("09:04:20", "time", "09:04:20"),
            ("29%", "percentage", "29.00%"),
            ("EUR 5.5", "currency", "EUR 5.50"),
            ("USD 101.01", "currency", "$101.01"),
        ] {
            let pairs = [("value", wire), ("fill", "#334455")];
            let edited = reopen(&file.set(CELL, cli(pairs)).unwrap());
            check(
                &edited,
                CELL,
                &[
                    ("value", wire),
                    ("valueType", kind),
                    ("text", display),
                    ("fill", "#334455"),
                ],
            );
            assert_eq!(text(&edited, SECOND), other);
            let same = edited.set(CELL, cli([("value", wire)])).unwrap();
            assert_eq!(same.to_bytes().unwrap(), edited.to_bytes().unwrap());
            for mode in MODES {
                let batch = file.batch([set(CELL, &pairs)], mode).unwrap();
                assert_eq!(batch.file().to_bytes().unwrap(), edited.to_bytes().unwrap());
                assert_eq!(
                    batch
                        .patch()
                        .inverse()
                        .apply(batch.file())
                        .unwrap()
                        .to_bytes()
                        .unwrap(),
                    file.to_bytes().unwrap()
                );
                let dump = edited.dump().unwrap();
                let replay = empty.batch(dump.items(), mode).unwrap();
                check(replay.file(), CELL, &[("value", wire), ("text", display)]);
                assert_eq!(text(replay.file(), SECOND), other);
            }
        }
    }
}

#[test]
fn formula_cache_and_plain_text_do_not_leave_competing_values() {
    let file = super::flat_table("",r#"<table:table-column table:number-columns-repeated="2"/>"#, &r#"<table:table-row><table:table-cell><text:p>1</text:p></table:table-cell><table:table-cell><text:p>2</text:p></table:table-cell></table:table-row>"#.repeat(2));
    let formula = [("formula", "SUM <A2:B2>"), ("value", "3")];
    let edited = reopen(&file.set(CELL, cli(formula)).unwrap());
    let xml = flat_xml(&edited);
    assert!(xml.contains(r#"table:formula="ooow:SUM &lt;A2:B2&gt;""#));
    assert!(xml.contains(r#"office:value="3""#));
    assert!(xml.contains("style:data-style-name="));
    check(&edited, CELL, &formula);
    for same in [("value", "3"), formula[0]] {
        let result = edited.set(CELL, cli([same])).unwrap();
        assert_eq!(result.to_bytes().unwrap(), edited.to_bytes().unwrap());
    }
    let reverse = cli(formula.into_iter().rev());
    assert_eq!(
        edited.set(CELL, reverse).unwrap().to_bytes().unwrap(),
        edited.to_bytes().unwrap()
    );
    for mode in MODES {
        let dump = edited.dump().unwrap();
        let blank = create(FileFormat::Odt).unwrap();
        let copy = blank.batch(dump.items(), mode).unwrap();
        check(copy.file(), CELL, &formula);
        let result = edited
            .batch(
                [
                    set(CELL, &[("value", "1"), ("formula", "1")]),
                    set(CELL, &formula),
                ],
                mode,
            )
            .unwrap();
        check(result.file(), CELL, &formula);
        let result = edited
            .batch(
                [
                    set(CELL, &[("value", "12%")]),
                    set(CELL, &[("text", "label")]),
                ],
                mode,
            )
            .unwrap();
        check(
            result.file(),
            CELL,
            &[("text", "label"), ("valueType", "string")],
        );
        for key in ["value", "formula"] {
            assert!(prop(result.file(), CELL, key).is_none());
        }
    }
}

#[test]
fn typed_value_never_replaces_an_unrelated_field() {
    let file = one_cell(
        "",
        r#"<text:p><text:page-number>3</text:page-number></text:p>"#,
    );
    for mode in MODES {
        let opts = Options::new().mode(mode).unsupported(Unsupported::Warn);
        for (k, v) in [("VaLue", "20"), ("Formula", "1+1")] {
            let result = file
                .batch_with([set(CELL, &[(k, v), ("fill", "#336699")])], &opts)
                .unwrap();
            let ItemResult::Applied(a) = &result.value()[0] else {
                panic!("expected the fill to apply")
            };
            assert_eq!(a.warnings[0].property_wire(), Some(k));
            check(result.file(), CELL, &[("fill", "#336699")]);
            assert!(flat_xml(result.file()).contains("text:page-number"));
        }
    }
    for bad in ["NaN", "2023-02-29", "24:00:00", "invalid", "USD NaN"] {
        let err = file.set(CELL, cli([("value", bad)])).unwrap_err();
        assert_eq!(err.code(), Code::InvalidValue);
    }
    let pairs = [("value", "2"), ("text", "label")];
    for p in [pairs, [pairs[1], pairs[0]], [pairs[0], pairs[0]]] {
        assert!(file.set(CELL, cli(p)).is_err());
    }
}

#[test]
fn formula_namespace_conflict_does_not_suppress_the_supplied_result() {
    let file = super::flat_table(
        "",
        "<table:table-column/>",
        r#"<table:table-row><table:table-cell xmlns:ooow="urn:other"><text:p>old</text:p></table:table-cell></table:table-row>"#,
    );
    let pairs = [("FormuLA", "1+1"), ("value", "2")];
    for mode in MODES {
        let options = Options::new().mode(mode).unsupported(Unsupported::Warn);
        for order in [pairs, [pairs[1], pairs[0]]] {
            let result = file.batch_with([set(CELL, &order)], &options).unwrap();
            let ItemResult::Applied(applied) = &result.value()[0] else {
                panic!("expected the separately supplied value")
            };
            assert_eq!(applied.warnings.len(), 1);
            assert_eq!(applied.warnings[0].property_wire(), Some("FormuLA"));
            check(result.file(), CELL, &[("value", "2"), ("text", "2")]);
            assert!(flat_xml(result.file()).contains(r#"xmlns:ooow="urn:other""#));
        }
    }
}

#[test]
fn writer_notes_block_typed_values_even_when_the_text_matches() {
    for kind in ["footnote", "endnote"] {
        let src = one_cell(
            "",
            &format!(
                r#"<text:p><text:span>8<text:note text:id="a" text:note-class="{kind}"><text:note-citation>1</text:note-citation><text:note-body><text:p>keep</text:p></text:note-body></text:note></text:span></text:p>"#
            ),
        );
        let err = src.set(CELL, props! {Key::wire("VaLue")=>8}).unwrap_err();
        assert_eq!(err.code(), Code::UnsupportedProperty);
        assert!(err.message().contains(kind), "{err}");
        for mode in MODES {
            let mut item = set(CELL, &[]);
            item.props = Some(
                Props::from_props(props! {Key::wire("VaLue")=>8,Key::wire("fill")=>"#332211"})
                    .unwrap(),
            );
            let result = src
                .batch_with(
                    [item],
                    &Options::new().mode(mode).unsupported(Unsupported::Warn),
                )
                .unwrap();
            let ItemResult::Applied(a) = &result.value()[0] else {
                panic!()
            };
            assert_eq!(a.warnings[0].property_wire(), Some("VaLue"));
            check(result.file(), CELL, &[("fill", "#332211")]);
            assert!(flat_xml(result.file()).contains("keep"));
        }
    }
}

#[test]
fn writer_rounds_decimal_digits_and_shares_equal_precision_styles() {
    let src = one_cell("", "<text:p/>");
    for (wire, shown) in [
        ("EUR 5.005", "EUR 5.01"),
        ("EUR 2.675", "EUR 2.68"),
        ("USD 0.125", "$0.13"),
        ("EUR -0.001", "EUR 0.00"),
        ("USD -101.01", "-$101.01"),
        ("2.675%", "2.68%"),
    ] {
        let edited = src
            .set(CELL, Props::from_cli(&[format!("value={wire}")]).unwrap())
            .unwrap();
        check(&edited, CELL, &[("text", shown)]);
    }
    for invalid in ["1582-10-14", "0001-01-01", "123456789012345678"] {
        assert_eq!(
            src.set(
                CELL,
                Props::from_cli(&[format!("value={invalid}")]).unwrap()
            )
            .unwrap_err()
            .code(),
            Code::InvalidValue
        );
    }
    let src = open("corpus/writer-table.odt");
    let file = src
        .set(
            "/body/tbl[1]/tr[1]/tc[covered=false]",
            props! {Key::wire("value")=>0.001},
        )
        .unwrap();
    let xml = super::list_regressions::part(&file, "content.xml");
    assert_eq!(xml.matches(r#"number:decimal-places="3""#).count(), 1);
    let changed = file
        .set(SECOND, props! {Key::wire("value")=>3.14159265})
        .unwrap();
    assert!(
        super::list_regressions::part(&changed, "content.xml")
            .contains(r#"number:decimal-places="8""#)
    );
}

#[test]
fn writer_string_assignment_clears_the_numeric_type_in_either_order() {
    let file = one_cell("", "<text:p/>")
        .set(CELL, props! {Key::wire("value")=>3})
        .unwrap();
    for pairs in [
        vec![("text", "3")],
        vec![("type", "string"), ("value", "01234")],
        vec![("value", "01234"), ("type", "string")],
    ] {
        let expected = pairs.iter().find(|(k, _)| *k != "type").unwrap().1;
        let edited = file.set(CELL, Props::from_wire(pairs)).unwrap();
        check(
            &edited,
            CELL,
            &[("text", expected), ("valueType", "string")],
        );
        assert!(prop(&edited, CELL, "value").is_none());
    }
    let json: Props<'_> = serde_json::from_str(r#"{"value":"3"}"#).unwrap();
    check(
        &file.set(CELL, json).unwrap(),
        CELL,
        &[("valueType", "string")],
    );
}

#[test]
fn writer_references_are_validated_for_the_destination() {
    let file = open("corpus/writer-table.odt");
    let dest = "/body/tbl[1]/tr[2]/tc[1]";
    for (expr, expected) in [
        ("=A1+B1", "<A1>+<B1>"),
        ("SUM(A1:B1)", "SUM <A1:B1>"),
        ("<A1>+<B1>", "<A1>+<B1>"),
    ] {
        let edited = file
            .set(
                dest,
                props! {Key::wire("formula")=>expr,Key::wire("value")=>15},
            )
            .unwrap();
        check(&edited, dest, &[("formula", expected)]);
    }
    for expr in [
        "of:=[.A1]",
        "<A1>+<Z9>",
        "<A0>",
        "<Missing.A1>",
        "<A2>",
        "SUM(A1:Z9)",
        "<A1>+",
        "BAD(A1)",
    ] {
        let items = props! {Key::wire("FormulA")=>expr,Key::wire("value")=>15};
        let err = file.set(dest, items).unwrap_err();
        assert_eq!(err.code(), Code::UnsupportedProperty, "{expr}");
        assert_eq!(err.property_wire(), Some("FormulA"));
    }
}

#[test]
fn writer_formula_warnings_keep_the_cache_but_never_store_foreign_syntax() {
    let file = open("corpus/writer-table.odt");
    let dest = "/body/tbl[1]/tr[2]/tc[1]";
    for mode in MODES {
        for expr in ["of:=[.A1]", "<A1>+<Z9>", "<A2>", "SUM(A1:Z9)", "<A1>+"] {
            let pairs = [("FormuLA", expr), ("value", "15")];
            for order in [pairs, [pairs[1], pairs[0]]] {
                let applied = file
                    .batch_with(
                        [set(dest, &order)],
                        &Options::new().mode(mode).unsupported(Unsupported::Warn),
                    )
                    .unwrap();
                let ItemResult::Applied(item) = &applied.value()[0] else {
                    panic!()
                };
                assert_eq!(item.warnings[0].property_wire(), Some("FormuLA"));
                check(applied.file(), dest, &[("value", "15")]);
                assert_eq!(prop(applied.file(), dest, "formula"), None);
            }
        }
    }
}
