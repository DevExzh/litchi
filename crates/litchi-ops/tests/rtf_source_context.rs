//! Run addresses in RTF bodies with other stories and inline objects.
#![cfg(feature = "rtf")]

use litchi_ops::{BatchMode, File, batch, open_bytes, wire_props};

fn text(file: &File, path: &str) -> String {
    file.get(path)
        .unwrap()
        .view()
        .text()
        .unwrap()
        .unwrap()
        .into_owned()
}

#[test]
fn body_run_edits_leave_other_stories_and_breaks_in_place() {
    let row = r"\trowd\cellx2000\pard\intbl First\par second\cell\row";
    let field = r"{\field{\*\fldinst PAGE}{\fldrslt 42}}";
    let rest = r"{\*\bkmkstart x}keep{\*\bkmkend x}{\*\private x}{\pict\pngblip 89504e47}{\super\chftn{\footnote\pard\plain\chftn Note}}";
    let source = format!(
        r"{{\rtf1\ansi{{\header Head\par}}\pard Top\par {row}\pard Left{field}{{\b Middle}}\line Right{rest}\par\sect\pard End\par}}"
    );
    let file = open_bytes(source.as_bytes().to_vec()).unwrap();
    let items = batch::from_bytes(
        br#"[
        {"command":"set","path":"/body/p[2]/r[2]","props":{"text":"Longer","italic":true}},
        {"command":"remove","path":"/body/p[2]/r[1]"},
        {"command":"add","path":"/body/p[2]","type":"r","index":1,"props":{"text":"extra"}},
        {"command":"set","path":"/body/p[2]/r[3]","props":{"text":"Last"}}
    ]"#,
        &batch::SourceLimits::default(),
    )
    .unwrap();
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let commit = file.batch(&items, mode).unwrap();
        let bytes = commit.file().to_bytes().unwrap();
        for original in [
            field,
            row,
            rest,
            r"{\header Head\par}",
            r"\sect\pard End\par",
        ] {
            assert!(
                std::str::from_utf8(&bytes).unwrap().contains(original),
                "{original}"
            );
        }
        let reopened = open_bytes(bytes).unwrap();
        assert_eq!(text(&reopened, "/body/p[2]"), "Longer\nextraLastkeep");
        assert_eq!(
            commit
                .patch()
                .inverse()
                .apply(&reopened)
                .unwrap()
                .to_bytes()
                .unwrap(),
            source.as_bytes()
        );
    }
}

#[test]
fn repeated_text_in_cells_is_never_a_body_run() {
    let source = br"{\rtf1\ansi\trowd\cellx1000{\pard\intbl Same\par Same\cell}\row\pard Same\par}";
    let file = open_bytes(source.to_vec()).unwrap();
    let path = "/body/p[1]/r[1]";
    let same = file
        .set(path, wire_props! {"text"=>"Same","bold"=>false})
        .unwrap();
    assert_eq!(same.to_bytes().unwrap(), source);
    let changed = file
        .set(path, wire_props! {"bold"=>true,"text"=>"New"})
        .unwrap();
    assert_eq!(text(&changed, path), "New");
    assert!(
        changed
            .to_bytes()
            .unwrap()
            .starts_with(br"{\rtf1\ansi\trowd\cellx1000{\pard\intbl Same\par Same\cell}\row\pard ")
    );
}

#[test]
fn run_order_preserves_intervening_objects_formats_and_undo() {
    let field = r"{\field{\*\fldinst PAGE}{\fldrslt 42}}";
    let input = format!(
        r"{{\rtf1\ansi\pard {{\i One}}{field}{{\b Two}}\line Three\par\trowd\cellx1200\intbl Cell\cell\row\pard Tail\par}}"
    );
    let source = open_bytes(input.as_bytes().to_vec()).unwrap();
    let items = batch::from_bytes(
        br#"[
        {"command":"swap","path":"/body/p[1]/r[1]","path2":"/body/p[1]/r[2]"},
        {"command":"move","path":"/body/p[1]/r[2]","index":2}
    ]"#,
        &batch::SourceLimits::default(),
    )
    .unwrap();
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let commit = source.batch(&items, mode).unwrap();
        let bytes = commit.file().to_bytes().unwrap();
        assert!(std::str::from_utf8(&bytes).unwrap().contains(field));
        let reopened = open_bytes(bytes).unwrap();
        assert_eq!(text(&reopened, "/body/p[1]"), "Two\nThreeOne");
        assert_eq!(text(&reopened, "/body/p[2]"), "Tail");
        for (key, expected) in [("bold", "Two"), ("italic", "One")] {
            let selector = format!("r[{key}=true]");
            let node = reopened
                .query(selector.as_str())
                .unwrap()
                .next()
                .unwrap()
                .unwrap();
            assert_eq!(node.view().text().unwrap().as_deref(), Some(expected));
        }
        assert_eq!(
            commit
                .patch()
                .inverse()
                .apply(&reopened)
                .unwrap()
                .to_bytes()
                .unwrap(),
            input.as_bytes()
        );
    }
    let path = "/body/p[1]/r[1]";
    let noop = source
        .move_to(
            path,
            litchi_ops::Placement::before("/body/p[1]/r[2]").unwrap(),
        )
        .unwrap();
    assert_eq!(noop.to_bytes().unwrap(), input.as_bytes());
    assert!(source.swap(path, "/body/p[2]/r[1]").is_err());
}

#[test]
fn reordering_cannot_detach_bookmarked_text() {
    let bytes = br"{\rtf1\ansi{\*\bkmkstart x}A{\*\bkmkend x}B}";
    let file = open_bytes(bytes.as_slice()).unwrap();
    let first = "/body/p[1]/r[1]";
    assert!(file.move_to(first, litchi_ops::Placement::End).is_err());
    assert!(file.swap(first, "/body/p[1]/r[2]").is_err());
    assert_eq!(file.to_bytes().unwrap(), bytes);
}
