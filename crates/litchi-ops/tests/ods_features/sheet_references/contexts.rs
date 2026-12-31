//! Worksheet references held outside the ordinary cell grid.

use super::{Book, Code, Key, Must, PLAIN, Placement, at, prop, props, rename, xml};

const CONTROLS: &str = r#"<office:forms xmlns:f="urn:oasis:names:tc:opendocument:xmlns:form:1.0"><f:form f:name="Panel"><f:listbox f:name="Sales" f:id="box" f:linked-cell="$Data.$B1" f:source-cell-range="Data.A1:Data.A3" f:label="Data.A1"/></f:form></office:forms><table:shapes><draw:control draw:control="box" table:end-cell-address="Data.C3"/></table:shapes>"#;

#[test]
fn controls_follow_the_sheet_and_keep_their_ids() {
    let file = Book {
        other: CONTROLS,
        ..PLAIN
    }
    .open();
    let before = file.to_bytes().must();
    let commit = file
        .edit(|tx| {
            tx.set("/Data", props! {Key::wire("name")=>"Bob's Shop"})?;
            tx.move_to("/sheet[1]", Placement::End)?;
            Ok(())
        })
        .must();
    let out = xml(commit.file())
        .replace("&apos;", "'")
        .replace("&#39;", "'");
    let expected = CONTROLS
        .replace("Data.", "'Bob''s Shop'.")
        .replace("label=\"'Bob''s Shop'.", "label=\"Data.");
    assert!(out.contains(&expected), "{out}");
    assert_eq!(
        commit
            .patch()
            .inverse()
            .apply(commit.file())
            .must()
            .to_bytes()
            .must(),
        before
    );
    let error = file.remove("/Data").unwrap_err();
    assert!(error.message().contains("linked-cell"), "{error}");
    let mut copy = litchi_ops::BatchItem::new("add");
    copy.parent = Some("/".into());
    copy.from = Some("/Other".into());
    let error = file.apply(copy).err().unwrap();
    assert!(error.message().contains("Panel"), "{error}");
}

#[test]
fn event_targets_and_macro_names_are_distinct() {
    let link = r##"<office:event-listeners xmlns:p="urn:oasis:names:tc:opendocument:xmlns:presentation:1.0"><p:event-listener p:action="show" xlink:href="#Data.A1"/></office:event-listeners>"##;
    let file = Book {
        other: link,
        ..PLAIN
    }
    .open();
    assert!(xml(&rename(&file, "West").must()).contains("#West.A1"));
    assert!(
        file.remove("/Data")
            .unwrap_err()
            .message()
            .contains("Data.A1")
    );
    let event = r#"<office:event-listeners><script:event-listener script:event-name="dom:click" script:macro-name="VBAProject.Data.Play"/></office:event-listeners>"#;
    let file = Book {
        other: event,
        ..PLAIN
    }
    .open();
    let error = rename(&file, "West").unwrap_err();
    assert_eq!(error.code(), Code::UnsupportedProperty);
    assert!(error.message().contains("VBAProject.Data.Play"), "{error}");
}

#[test]
fn calc_recorded_cells_follow_the_original_sheet_only() {
    let file = litchi_ops::open(concat!(
        env!("CARGO_MANIFEST_DIR"),
        "/../../test-data/libreoffice-core/sc/qa/unit/data/ods/change-tracking.ods"
    ))
    .must();
    let before = file.to_bytes().must();
    let mut copy = litchi_ops::BatchItem::new("add");
    copy.parent = Some("/".into());
    copy.from = Some("/sheet[1]".into());
    copy.index = Some(0);
    let copied = file.apply(copy).must();
    let after = copied.file();
    assert_eq!(xml(after).matches(r#"table:table="1""#).count(), 2);
    assert_eq!(
        prop(after, "/sheet[2]", "name").as_deref(),
        Some("Tabelle1")
    );
    assert_eq!(
        copied
            .patch()
            .inverse()
            .apply(after)
            .must()
            .to_bytes()
            .must(),
        before
    );
    let moved = after.move_to("/sheet[2]", at(0)).must();
    let removed = after.remove("/sheet[1]").must();
    for book in [moved, removed] {
        assert_eq!(xml(&book).matches(r#"table:table="0""#).count(), 2);
        assert_eq!(
            prop(&book, "/sheet[1]", "name").as_deref(),
            Some("Tabelle1")
        );
    }
}

#[test]
fn recorded_addresses_and_previous_formulas_follow_a_rename() {
    let tracked = r#"<table:tracked-changes><table:cell-content-change table:id="ct1"><table:cell-address table:column="0" table:row="1" table:table="1"/><table:previous><table:change-track-table-cell table:cell-address="Data.A1" table:formula="of:=[Data.B3]"/></table:previous></table:cell-content-change></table:tracked-changes>"#;
    let file = Book {
        before: tracked,
        ..PLAIN
    }
    .open();
    let out = rename(&file, "West").must();
    assert!(xml(&out).contains(&tracked.replace("Data.", "West.")));
    assert!(out.remove("/West").is_err());
}

#[test]
fn copied_events_use_the_new_sheet_but_history_stays_with_the_original() {
    let event = r##"<office:event-listeners xmlns:p="urn:oasis:names:tc:opendocument:xmlns:presentation:1.0"><p:event-listener xlink:href="#Data.B3"/></office:event-listeners>"##;
    let changes = r#"<table:tracked-changes><table:insertion table:id="i" table:type="table" table:position="2"/><table:insertion table:id="r" table:type="row" table:table="0" table:position="4"/></table:tracked-changes>"#;
    let file = Book {
        own: event,
        before: changes,
        ..PLAIN
    }
    .open();
    let mut copy = litchi_ops::BatchItem::new("add");
    copy.parent = Some("/".into());
    copy.from = Some("/Data".into());
    copy.props = Some(litchi_ops::Props::new().with(Key::wire("name"), "Clone"));
    copy.index = Some(0);
    let result = file.apply(copy).must();
    let out = xml(result.file());
    assert_eq!(out.matches("#Clone.B3").count(), 1);
    assert_eq!(out.matches("#Data.B3").count(), 1);
    assert!(out.contains(r#"table:type="table" table:position="3""#));
    assert!(out.contains(r#"table:table="1" table:position="4""#));
}

#[test]
fn event_targets_that_cannot_be_respelled_stop_the_rename() {
    for target in ["My%20Tab.A1", "My Tab.A1", "%27My%20Tab%27.A1"] {
        let link = format!(
            r##"<office:event-listeners xmlns:p="urn:oasis:names:tc:opendocument:xmlns:presentation:1.0"><p:event-listener xlink:href="#{target}"/></office:event-listeners>"##
        );
        let file = Book {
            other: Box::leak(link.into_boxed_str()),
            ..PLAIN
        }
        .open();
        // No sheet of that name exists yet, so the rename goes through.
        let file = rename(&file, "My Tab").must();
        let error = rename(&file, "West").unwrap_err();
        assert!(error.message().contains(target), "{error}");
        assert!(
            file.set("/Other", props! {Key::wire("name")=>"Rest"})
                .is_ok()
        );
    }
}
