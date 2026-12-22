//! Sheet-level filter and print ranges.

use super::{BatchMode, FileFormat, Must, NewNode, json, props, styled_inputs};
use litchi_ops::{Key, PropValue, create, open_bytes};

#[test]
fn sheet_filter_and_print_ranges_round_trip_in_both_orders() {
    for input in styled_inputs(
        "",
        "<table:table-column/><table:table-row><table:table-cell/></table:table-row>",
    ) {
        let file = open_bytes(input).must();
        for assignments in [
            props! {Key::wire("printArea")=>"A1:B5,C1:D6",Key::wire("autoFilter")=>"$A$1:$B$5"},
            props! {Key::wire("autoFilter")=>"A1:B5",Key::wire("printArea")=>"A1:B5 C1:D6"},
        ] {
            let bytes = file.set("/S", assignments).must().to_bytes().must();
            let file = open_bytes(bytes.clone()).must();
            assert_eq!(json(&file, "/S")["format"]["autoFilter"], "A1:B5");
            assert_eq!(json(&file, "/S")["format"]["printArea"], "A1:B5 C1:D6");
            assert_eq!(json(&file, "/S/autofilter")["format"]["range"], "A1:B5");
            assert_eq!(
                file.set(
                    "/S",
                    props! {Key::wire("autoFilter")=>"A1:B5",Key::wire("printArea")=>"A1:B5 C1:D6"}
                )
                .must()
                .to_bytes()
                .must(),
                bytes
            );
            assert_eq!(
                file.set("/S/autofilter", props! {Key::wire("range")=>"A1:B5"})
                    .must()
                    .to_bytes()
                    .must(),
                bytes
            );
            let edited=file.set("/S",props!{Key::wire("autoFilter")=>"A1:B5",Key::wire("printArea")=>PropValue::Null}).must();
            assert_eq!(json(&edited, "/S")["format"]["autoFilter"], "A1:B5");
            assert!(json(&edited, "/S")["format"]["printArea"].is_null());
            let cleared = edited.remove("/S/autofilter").must();
            assert!(json(&cleared, "/S")["format"]["autoFilter"].is_null());
            let added = cleared
                .add(
                    "/S",
                    NewNode::wire("autofilter").prop(Key::wire("range"), "C1:D4"),
                )
                .must();
            assert_eq!(json(&added.file, "/S")["format"]["autoFilter"], "C1:D4");
            assert!(
                file.set(
                    "/S",
                    props! {Key::wire("autoFilter")=>"A1:B5",Key::wire("autofilter")=>"none"}
                )
                .is_err()
            );
        }
    }
}

#[test]
fn a_new_sheet_filter_replays_with_its_name() {
    let blank = create(FileFormat::Ods).must();
    let file = blank
        .add(
            "/",
            NewNode::wire("sheet")
                .prop(Key::wire("autoFilter"), "B2:F9")
                .prop(Key::wire("name"), "Data"),
        )
        .must()
        .file;
    let dump = file.dump().must();
    let replay = blank.batch(dump.items(), BatchMode::Atomic).must();
    assert_eq!(
        json(replay.file(), "/Data")["format"]["autoFilter"],
        "B2:F9"
    );
    let cleared = file
        .set("/Data", props! {Key::wire("autoFilter")=>"none"})
        .must();
    assert_eq!(cleared.query("autofilter").must().count(), 0);
}
