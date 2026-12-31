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
    let changed = src.set(SECOND, cli([("value", "3.14159265")])).unwrap();
    check(&changed, SECOND, &[("text", "3.14159265")]);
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

fn linked() -> super::File {
    let src = super::flat_table(
        "",
        r#"<table:table-column table:number-columns-repeated="2"/>"#,
        r#"<table:table-row><table:table-cell office:value-type="float" office:value="10"><text:p>10</text:p></table:table-cell><table:table-cell office:value-type="float" office:value="20"><text:p>20</text:p></table:table-cell></table:table-row><table:table-row><table:table-cell table:formula="ooow:SUM &lt;A1:B1&gt;" office:value-type="float" office:value="30"><text:p>30</text:p></table:table-cell><table:table-cell table:formula="ooow:&lt;A2&gt;*2" office:value-type="float" office:value="60"><text:p>60</text:p></table:table-cell></table:table-row>"#,
    );
    let xml=flat_xml(&src).replace("</office:text>",r#"<table:table table:name="Other"><table:table-column table:number-columns-repeated="2"/><table:table-row><table:table-cell table:formula="ooow:&lt;T.B2&gt;*2" office:value-type="float" office:value="120"><text:p>120</text:p></table:table-cell><table:table-cell table:formula="ooow:&lt;T.B1&gt;*2" office:value-type="float" office:value="40"><text:p>40</text:p></table:table-cell></table:table-row></table:table></office:text>"#);
    super::open_bytes(xml.into_bytes()).unwrap()
}

#[test]
fn writer_drops_dependent_results_across_tables_and_keeps_unrelated_formulas() {
    let file = linked();
    for path in [
        CELL,
        "/body/tbl[1]/tr[1]/tc[1]/p[1]",
        "/body/tbl[1]/tr[1]/tc[1]/p[1]/r[1]",
    ] {
        for mode in MODES {
            let edit = file.batch([set(path, &[("text", "100")])], mode).unwrap();
            let f = edit.file();
            for p in [
                "/body/tbl[1]/tr[2]/tc[1]",
                "/body/tbl[1]/tr[2]/tc[2]",
                "/body/tbl[2]/tr[1]/tc[1]",
            ] {
                assert_eq!(prop(f, p, "value"), None, "{p}");
                assert_eq!(text(f, p), "");
                assert!(prop(f, p, "formula").is_some());
            }
            assert_eq!(prop(f, CELL, "value"), None);
            check(f, "/body/tbl[2]/tr[1]/tc[2]", &[("value", "40")]);
            assert_eq!(
                edit.patch().inverse().apply(f).unwrap().to_bytes().unwrap(),
                file.to_bytes().unwrap()
            );
        }
    }
}

#[test]
fn writer_dependencies_see_the_order_of_changes_and_explicit_recaching() {
    let file = linked();
    let total = "/body/tbl[1]/tr[2]/tc[1]";
    let input = set(CELL, &[("value", "100")]);
    let result = set(total, &[("value", "120"), ("formula", "SUM <A1:B1>")]);
    for mode in MODES {
        let a = file.batch([input.clone(), result.clone()], mode).unwrap();
        check(a.file(), total, &[("text", "120"), ("value", "120")]);
        let b = file.batch([result.clone(), input.clone()], mode).unwrap();
        assert!(prop(b.file(), total, "value").is_none());
        assert_eq!(text(b.file(), total), "");
        assert!(prop(b.file(), total, "formula").is_some());
        let c = file
            .batch(
                [
                    input.clone(),
                    set(CELL, &[("value", "10")]),
                    set(total, &[("value", "30"), ("formula", "SUM <A1:B1>")]),
                ],
                mode,
            )
            .unwrap();
        check(c.file(), total, &[("text", "30"), ("value", "30")]);
    }
    let outer = file
        .set(
            "/body/tbl[2]/tr[1]/tc[1]",
            cli([("formula", "<T.A1>*2"), ("value", "20")]),
        )
        .unwrap();
    assert!(
        prop(
            &outer.set(CELL, cli([("value", "200")])).unwrap(),
            "/body/tbl[2]/tr[1]/tc[1]",
            "value"
        )
        .is_none()
    );
    let style = file
        .set(CELL, props! {Key::wire("fill")=>"#336699"})
        .unwrap();
    check(&style, total, &[("value", "30")]);
}

#[test]
fn writer_row_edits_follow_linked_results_in_both_tables() {
    let file = linked();
    let first = super::ROW;
    let insert = super::NewNode::wire("row").at(super::Placement::before(first).unwrap());
    let edited = file.add(super::TABLE, insert).unwrap().file;
    for (path, formula, value) in [
        ("/body/tbl[1]/tr[3]/tc[1]", "SUM <A2:B2>", "30"),
        ("/body/tbl[1]/tr[3]/tc[2]", "<A3>*2", "60"),
        ("/body/tbl[2]/tr[1]/tc[1]", "<T.B3>*2", "120"),
        ("/body/tbl[2]/tr[1]/tc[2]", "<T.B2>*2", "40"),
    ] {
        check(
            &edited,
            path,
            &[("formula", formula), ("value", value), ("text", value)],
        );
    }
    let after = file.remove("/body/tbl[1]/tr[2]").unwrap();
    assert_eq!(prop(&after, "/body/tbl[2]/tr[1]/tc[1]", "value"), None);
    check(&after, "/body/tbl[2]/tr[1]/tc[2]", &[("value", "40")]);
    let swapped = file.swap(first, "/body/tbl[1]/tr[2]").unwrap();
    check(
        &swapped,
        CELL,
        &[("formula", "SUM <A2:B2>"), ("value", "30")],
    );
    check(&swapped, SECOND, &[("formula", "<A1>*2"), ("text", "60")]);
    check(&swapped, "/body/tbl[1]/tr[2]/tc[1]", &[("value", "10")]);
}

#[test]
fn writer_reuses_german_formats_for_the_same_type() {
    let xml = flat_xml(&super::flat_table(
        r#"<number:currency-style xmlns:number="urn:oasis:names:tc:opendocument:xmlns:datastyle:1.0" style:name="N" number:language="de" number:country="DE"><number:number number:decimal-places="2" number:grouping="true"/><number:text> </number:text><number:currency-symbol>€</number:currency-symbol></number:currency-style><style:style style:name="C" style:family="table-cell" style:data-style-name="N"/>"#,
        "<table:table-column/>",
        r#"<table:table-row><table:table-cell table:style-name="C" office:value-type="currency" office:currency="EUR" office:value="1234.5"><text:p>1.234,50 €</text:p></table:table-cell></table:table-row>"#,
    ));
    let src=super::open_bytes(xml.replace("<office:document ",r#"<office:document xmlns:number="urn:oasis:names:tc:opendocument:xmlns:datastyle:1.0" "#).into_bytes()).unwrap();
    let changed = src
        .set(CELL, Props::from_cli(&["value=EUR 2000".into()]).unwrap())
        .unwrap();
    check(&changed, CELL, &[("text", "2.000,00 €")]);
    assert!(flat_xml(&changed).contains(r#"table:style-name="C""#));
}

#[test]
fn writer_preserves_decimal_and_date_patterns() {
    for (style, kind, attr, before, value, expected) in [
        (
            r#"<number:number-style xmlns:number="urn:oasis:names:tc:opendocument:xmlns:datastyle:1.0" style:name="N" number:language="de"><number:number number:decimal-places="3" number:min-decimal-places="3"/></number:number-style>"#,
            "float",
            "value",
            "1.5",
            "2.5",
            "2,500",
        ),
        (
            r#"<number:date-style xmlns:number="urn:oasis:names:tc:opendocument:xmlns:datastyle:1.0" style:name="N" number:language="de"><number:day number:style="long"/><number:text>.</number:text><number:month number:style="long"/><number:text>.</number:text><number:year number:style="long"/></number:date-style>"#,
            "date",
            "date-value",
            "2024-02-29",
            "2025-01-02",
            "02.01.2025",
        ),
    ] {
        let src = super::flat_table(
            &format!(
                r#"{style}<style:style style:name="C" style:family="table-cell" style:data-style-name="N"/>"#
            ),
            "<table:table-column/>",
            &format!(
                r#"<table:table-row><table:table-cell table:style-name="C" office:value-type="{kind}" office:{attr}="{before}"><text:p>old</text:p></table:table-cell></table:table-row>"#
            ),
        );
        let src=super::open_bytes(flat_xml(&src).replace("<office:document ",r#"<office:document xmlns:number="urn:oasis:names:tc:opendocument:xmlns:datastyle:1.0" "#).into_bytes()).unwrap();
        let result = src.set(CELL, cli([("value", value)])).unwrap();
        check(&result, CELL, &[("text", expected), ("value", value)]);
        let same = result.set(CELL, cli([("value", value)])).unwrap();
        assert_eq!(same.to_bytes().unwrap(), result.to_bytes().unwrap());
    }
}

#[test]
fn writer_dump_keeps_large_typed_grids_within_the_item_limit() {
    let row = r#"<table:table-row><table:table-cell office:value-type="float" office:value="42"><text:p>42</text:p></table:table-cell></table:table-row>"#;
    let src = super::flat_table("", "<table:table-column/>", &row.repeat(1500));
    let dump = src.dump().unwrap();
    assert_eq!(
        dump.items()
            .iter()
            .filter(|i| i
                .props
                .as_ref()
                .is_some_and(|p| p.get(Key::wire("value")).is_some()))
            .count(),
        1500
    );
}

#[test]
fn writer_replay_orders_forward_formulas_after_their_inputs() {
    let f = open("corpus/writer-table.odt");
    let input = "/body/tbl[1]/tr[2]/tc[1]";
    let f = f
        .set(input, cli([("value", "5")]))
        .unwrap()
        .set(SECOND, cli([("value", "10"), ("formula", "<A2>*2")]))
        .unwrap()
        .set(CELL, cli([("value", "20"), ("formula", "<B1>*2")]))
        .unwrap();
    for mode in MODES {
        let blank = create(FileFormat::Odt).unwrap();
        let dump = f.dump().unwrap();
        let copy = blank.batch(dump.items(), mode).unwrap();
        check(
            copy.file(),
            CELL,
            &[("formula", "<B1>*2"), ("value", "20"), ("text", "20")],
        );
    }
}

#[test]
fn fractional_precision_underflow_and_negative_currency_follow_writer() {
    let file = one_cell("", "<text:p/>");
    for (input, visible) in [
        ("-0", "0"),
        ("EUR -1.005", "-EUR 1.01"),
        ("GBP -45.995", "-GBP 46.00"),
        ("0.3333333333333333", "0.3333333333333330"),
        ("1.2345678901234567", "1.2345678901234600"),
        ("0.30000000000000004", "0.30000000000000000"),
        ("1e-9", "0.000000001"),
    ] {
        let changed = file.set(CELL, cli([("value", input)])).unwrap();
        check(&changed, CELL, &[("text", visible)]);
        let same = changed.set(CELL, cli([("value", input)])).unwrap();
        assert_eq!(changed.to_bytes().unwrap(), same.to_bytes().unwrap());
    }
    for invalid in [
        "1e-350",
        "123456789012345678.0",
        "123456789012345678e0",
        "EUR 123456789012345678.0",
    ] {
        assert_eq!(
            file.set(CELL, cli([("value", invalid)]))
                .unwrap_err()
                .code(),
            Code::InvalidValue
        );
    }
}

#[test]
fn writer_preserves_the_only_styled_run_of_an_edited_value() {
    let file = one_cell(
        r#"<style:style style:name="T" style:family="text"><style:text-properties fo:font-weight="bold"/></style:style>"#,
        r#"<text:p><text:span text:style-name="T">1</text:span></text:p>"#,
    );
    let file = file.set(CELL, cli([("value", "25.5")])).unwrap();
    assert!(flat_xml(&file).contains(r#"<text:span text:style-name="T">25.5</text:span>"#));
    check(&file, CELL, &[("bold", "true"), ("value", "25.5")]);
}

#[test]
fn writer_refuses_indirect_cycles_and_invalid_unary_operators() {
    let file = open("corpus/writer-table.odt");
    let file = file
        .set(SECOND, cli([("value", "2"), ("formula", "<A1>+1")]))
        .unwrap();
    for expr in ["=B1+1", "++A2", "=+B2", "SUM <B1:B2>"] {
        let err = file
            .set(CELL, cli([("FoRmUlA", expr), ("value", "3")]))
            .unwrap_err();
        assert_eq!(err.code(), Code::UnsupportedProperty);
        assert_eq!(err.property_wire(), Some("FoRmUlA"));
    }
    for mode in MODES {
        let opts = Options::new().mode(mode).unsupported(Unsupported::Warn);
        let batch = open("corpus/writer-table.odt")
            .batch_with(
                [
                    set(SECOND, &[("value", "2"), ("formula", "<A1>+1")]),
                    set(CELL, &[("FoRmUlA", "=B1+1"), ("value", "3")]),
                ],
                &opts,
            )
            .unwrap();
        let ItemResult::Applied(item) = &batch.value()[1] else {
            panic!()
        };
        assert_eq!(item.warnings[0].property_wire(), Some("FoRmUlA"));
        assert!(prop(batch.file(), CELL, "formula").is_none());
        check(batch.file(), CELL, &[("value", "3")]);
    }
}

#[test]
fn typed_section_tables_replay_at_their_final_paths() {
    let source = super::flat_table(
        "",
        r#"<table:table-column table:number-columns-repeated="2"/>"#,
        r#"<table:table-row><table:table-cell table:formula="ooow:&lt;B1&gt;*2" office:value-type="float" office:value="46"><text:p>46</text:p></table:table-cell><table:table-cell office:value-type="float" office:value="23"><text:p>23</text:p></table:table-cell></table:table-row>"#,
    );
    let xml = flat_xml(&source)
        .replace("<table:table table:name=", r#"<text:section text:name="S"><table:table table:name="#)
        .replace("</table:table>", r#"</table:table></text:section>
        <table:table table:name="Other"><table:table-column/><table:table-row><table:table-cell office:value-type="float" office:value="71"><text:p>71</text:p></table:table-cell></table:table-row></table:table>"#);
    let file = super::open_bytes(xml.into_bytes()).unwrap();
    let dump = file.dump().unwrap();
    let path = "/body/section[1]/tbl[1]/tr[1]";
    for mode in MODES {
        let blank = create(FileFormat::Odt).unwrap();
        let result = blank.batch(dump.items(), mode).unwrap();
        let copy = reopen(result.file());
        check(
            &copy,
            &format!("{path}/tc[1]"),
            &[("text", "46"), ("value", "46"), ("formula", "<B1>*2")],
        );
        check(
            &copy,
            &format!("{path}/tc[2]"),
            &[("text", "23"), ("value", "23")],
        );
        check(&copy, CELL, &[("text", "71"), ("value", "71")]);
    }
}

#[test]
fn formatted_numbers_replay_in_groups_in_best_effort_too() {
    let row = r#"<table:table-row><table:table-cell office:value-type="float" office:value="23"><text:p text:style-name="P">23</text:p></table:table-cell></table:table-row>"#;
    let src = super::flat_table(
        r#"<style:style style:family="paragraph" style:name="P"><style:text-properties fo:font-weight="bold"/></style:style>"#,
        "<table:table-column/>",
        &row.repeat(50),
    );
    let dump = src.dump().unwrap();
    for mode in MODES {
        let copy = create(FileFormat::Odt)
            .unwrap()
            .batch(dump.items(), mode)
            .unwrap();
        assert!(
            copy.diagnostics().commits() < 12,
            "{}",
            copy.diagnostics().commits()
        );
        check(copy.file(), CELL, &[("value", "23"), ("bold", "true")]);
        check(
            copy.file(),
            "/body/tbl[1]/tr[50]/tc[1]",
            &[("value", "23"), ("bold", "true")],
        );
    }
}

#[test]
fn writer_unsupported_resets_name_the_wire_key_and_preserve_other_assignments() {
    let file = open("corpus/writer-table.odt");
    for key in ["VaLuE", "ForMuLa", "TyPe"] {
        for mode in MODES {
            let mut item = set(CELL, &[("fill", "#114477")]);
            item.props
                .as_mut()
                .unwrap()
                .push(Key::wire(key), litchi_ops::PropValue::Null);
            let result = file
                .batch_with(
                    [item],
                    &Options::new().mode(mode).unsupported(Unsupported::Warn),
                )
                .unwrap();
            let ItemResult::Applied(applied) = &result.value()[0] else {
                panic!()
            };
            assert_eq!(applied.warnings[0].property_wire(), Some(key));
            check(result.file(), CELL, &[("fill", "#114477")]);
        }
    }
}

#[test]
fn writer_field_refresh_and_ruby_base_edits_invalidate_readers() {
    let source = flat_xml(&linked());
    for (old, markup) in [
        ("field", "<text:title>10</text:title>"),
        (
            "ruby",
            "<text:ruby><text:ruby-base>10</text:ruby-base><text:ruby-text>ten</text:ruby-text></text:ruby>",
        ),
    ] {
        let xml = source.replacen(">10</text:p>", &format!(">{markup}</text:p>"), 1);
        let file =
            super::list_regressions::modify(&create(FileFormat::Odt).unwrap(), |name, source| {
                Some(if name == "content.xml" {
                    xml.replace("office:document", "office:document-content")
                        .replace("<office:styles/>", "")
                } else {
                    source
                })
            });
        let changed = if old == "ruby" {
            file.set("/ruby[1]", cli([("base", "100")])).unwrap()
        } else {
            let file = file.set("/", cli([("title", "100")])).unwrap();
            file.refresh(&litchi_ops::refresh::Options::new())
                .unwrap()
                .file()
                .clone()
        };
        assert_eq!(prop(&changed, CELL, "value"), None);
        assert_eq!(prop(&changed, "/body/tbl[1]/tr[2]/tc[2]", "value"), None);
        assert_eq!(
            prop(&changed, "/body/tbl[2]/tr[1]/tc[2]", "value").as_deref(),
            Some("40")
        );
    }
}

#[test]
fn a_large_typed_table_can_share_the_replay_budget_with_body_paragraphs() {
    let row=format!("<table:table-row>{}</table:table-row>",r#"<table:table-cell office:value-type="float" office:value="7"><text:p>7</text:p></table:table-cell>"#.repeat(10));
    let table = super::flat_table(
        "",
        r#"<table:table-column table:number-columns-repeated="10"/>"#,
        &row.repeat(900),
    );
    let xml =
        flat_xml(&table).replace("<text:p>end</text:p>", &"<text:p>word</text:p>".repeat(800));
    let source = super::open_bytes(xml.into_bytes()).unwrap();
    let dump = source.dump().unwrap();
    assert_eq!(
        dump.items()
            .iter()
            .filter(|i| i
                .props
                .as_ref()
                .is_some_and(|p| p.get(Key::wire("value")).is_some()))
            .count(),
        9000
    );
    for mode in MODES {
        let copy = create(FileFormat::Odt)
            .unwrap()
            .batch(dump.items(), mode)
            .unwrap();
        assert!(copy.diagnostics().commits() < 32);
        check(
            copy.file(),
            "/body/tbl[1]/tr[900]/tc[10]",
            &[("value", "7")],
        );
        assert_eq!(text(copy.file(), "/body/p[801]"), "word");
    }
}

#[path = "values/dump.rs"]
mod dump;
#[path = "values/formats.rs"]
mod formats;
#[path = "values/references.rs"]
mod references;
