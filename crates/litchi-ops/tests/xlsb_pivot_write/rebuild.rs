use super::*;
#[test]
fn presentation_then_rebuild_uses_the_current_source_and_keeps_shared_reports() {
    for (key, value) in [
        ("layout", "tabular"),
        ("layout", "outline"),
        ("subtotals", "off"),
        ("defaultSubtotal", "false"),
        ("grandTotals", "none"),
        ("grandTotalCaption", "Overall"),
        ("blankRows", "true"),
        ("repeatLabels", "true"),
    ] {
        for path in [FIRST, SECOND] {
            let file = reports();
            let next = file.set(FIRST, props! {Key::wire(key)=>value}).unwrap();
            if path == FIRST && matches!(key, "blankRows" | "repeatLabels") {
                let err = next
                    .set(path, props! {Key::wire("values")=>"Amount:max"})
                    .err()
                    .unwrap();
                assert!(err.message().contains(key), "{err}");
            }
            let mut operations = vec![format!(
                r#"{{"command":"set","path":"{FIRST}","props":{{"{key}":"{value}"}}}}"#
            )];
            let next = if path == FIRST && matches!(key, "blankRows" | "repeatLabels") {
                operations.push(format!(
                    r#"{{"command":"set","path":"{FIRST}","props":{{"{key}":false}}}}"#
                ));
                next.set(FIRST, props! {Key::wire(key)=>false}).unwrap()
            } else {
                next
            };
            let after = next
                .set(path, props! {Key::wire("values")=>"Amount:max"})
                .unwrap_or_else(|e| panic!("{key}, {path}: {e}"));
            assert_eq!(prop(&after, path, "values"), "Amount:max");
            assert_eq!(
                prop(&after, FIRST, "cacheId"),
                prop(&after, SECOND, "cacheId")
            );
            assert_eq!(prop(&after, FIRST, "refreshOnLoad"), "true");
            operations.push(format!(
                r#"{{"command":"set","path":"{path}","props":{{"values":"Amount:max"}}}}"#
            ));
            let script = format!("[{}]", operations.join(","));
            let items =
                batch::from_bytes(script.as_bytes(), &batch::SourceLimits::default()).unwrap();
            let combined = file.batch(items, BatchMode::Atomic).unwrap();
            assert!(
                combined.file().to_bytes().unwrap() == after.to_bytes().unwrap(),
                "{key} {path}"
            );
        }
    }
}

#[test]
fn edited_source_cells_can_be_reaggregated_or_replaced() {
    let file = reports()
        .set("/Sheet1/C3", props! {Key::wire("value")=>110})
        .unwrap()
        .set("/Sheet1/A4", props! {Key::wire("value")=>"North"})
        .unwrap();
    for (key, value, want) in [
        ("values", "Amount:max", "110"),
        ("source", "Sheet1!A1:C3", "60"),
    ] {
        let edited = file.set(SECOND, props! {Key::wire(key)=>value}).unwrap();
        let total = if key == "values" {
            "/Sheet1/G14"
        } else {
            "/Sheet1/G13"
        };
        assert_eq!(prop(&edited, total, "display"), want);
        assert_ne!(
            prop(&edited, FIRST, "cacheId"),
            prop(&edited, SECOND, "cacheId")
        );
        assert_eq!(prop(&edited, "/Sheet1/I7", "display"), "70");
    }
}
