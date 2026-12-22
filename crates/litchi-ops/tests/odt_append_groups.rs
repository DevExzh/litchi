//! Grouped ODT paragraph and run appends match separately committed ones.

#![cfg(feature = "odt")]

use litchi_core::FileFormat;
use litchi_ops::{File, NewNode, open_bytes};

fn text(file: &File, path: &str) -> String {
    file.get(path)
        .expect("path")
        .view()
        .text()
        .expect("text")
        .unwrap_or_default()
        .into_owned()
}

#[test]
fn table_run_appends_keep_sequential_style_names_paths_and_undo() {
    use litchi_ops::{BatchItem, BatchMode, ItemResult, Key, Props};

    let file = litchi_ops::create(FileFormat::Odt)
        .unwrap()
        .add(
            "/body",
            NewNode::wire("table")
                .prop(Key::wire("rows"), 6)
                .prop(Key::wire("cols"), 2),
        )
        .unwrap()
        .file;
    let mut items = Vec::new();
    for row in 1..=6 {
        for col in 1..=2 {
            let path = format!("/body/tbl[1]/tr[{row}]/tc[{col}]/p[1]");
            let mut set = BatchItem::new("set");
            set.path = Some(path.clone().into());
            set.props = Some(Props::from_wire([("bold", "true")]));
            items.push(set);
            for props in [
                Props::from_wire([("text", "x")]),
                Props::from_wire([("italic", "true"), ("text", " y & z")]),
            ] {
                let mut add = BatchItem::new("add");
                add.parent = Some(path.clone().into());
                add.kind = Some("run".into());
                add.props = Some(props);
                items.push(add);
            }
        }
    }
    let grouped = file.batch(&items, BatchMode::Atomic).unwrap();
    let single = file.batch(&items, BatchMode::BestEffort).unwrap();
    assert_eq!(grouped.diagnostics().operations(), items.len());
    assert_eq!(grouped.diagnostics().commits(), 2);
    assert_eq!(single.diagnostics().commits(), items.len());
    for (left, right) in grouped.value().iter().zip(single.value()) {
        let (ItemResult::Applied(a), ItemResult::Applied(b)) = (left, right) else {
            panic!("unexpected failure")
        };
        assert_eq!(a.path, b.path);
        assert!(a.changed && b.changed);
    }
    let bytes = grouped.file().to_bytes().unwrap();
    assert_eq!(bytes, single.file().to_bytes().unwrap());
    let undone = grouped
        .patch()
        .inverse()
        .apply(&open_bytes(bytes.clone()).unwrap())
        .unwrap();
    assert_eq!(undone.to_bytes().unwrap(), file.to_bytes().unwrap());
    assert_eq!(
        grouped.patch().apply(&undone).unwrap().to_bytes().unwrap(),
        bytes
    );
}

#[test]
fn appends_publish_before_addressing_new_content_and_report_the_failed_item() {
    use litchi_ops::{BatchMode, ItemResult, batch};
    let input = br#"[
        {"command":"add","parent":"/body","type":"paragraph","props":{"text":"one"}},
        {"command":"add","parent":"/body","type":"paragraph","props":{"text":"two"}},
        {"command":"add","parent":"/body/p[2]","type":"run","props":{"text":"X"}},
        {"command":"set","path":"/body/p[2]/r[2]","props":{"text":"Y"}},
        {"command":"add","parent":"/body/p[2]","type":"run","props":{"bold":"bogus"}},
        {"command":"add","parent":"/body/p[2]","type":"run","props":{"text":"Z"}}
    ]"#;
    let file = litchi_ops::create(FileFormat::Odt).unwrap();
    let original = file.to_bytes().unwrap();
    let items = batch::from_bytes(input, &batch::SourceLimits::default()).unwrap();
    let error = file.batch(&items, BatchMode::Atomic).unwrap_err();
    assert_eq!(error.item(), Some(4));
    assert_eq!(file.to_bytes().unwrap(), original);
    let partial = file.batch(&items, BatchMode::BestEffort).unwrap();
    assert!(matches!(&partial.value()[4], ItemResult::Failed(_)));
    assert_eq!(text(partial.file(), "/body/p[2]"), "twoYZ");
    assert_eq!(
        partial
            .patch()
            .inverse()
            .apply(partial.file())
            .unwrap()
            .to_bytes()
            .unwrap(),
        original
    );
}

#[test]
fn closure_appends_publish_on_read_and_poison_on_failure() {
    let file = litchi_ops::create(FileFormat::Odt).unwrap();
    let add = NewNode::wire("paragraph").prop(litchi_ops::Key::wire("text"), "one");
    let commit = file
        .edit(|edit| {
            edit.add("/body", &add)?;
            let path = edit.add("/body", &add)?;
            assert_eq!(edit.get(&path)?.view().text()?.as_deref(), Some("one"));
            edit.add("/body", &add)?;
            Ok(())
        })
        .unwrap();
    assert_eq!(commit.diagnostics().commits(), 2);
    assert_eq!(commit.diagnostics().operations(), 3);
    let error = file
        .edit(|edit| {
            edit.add("/body", &add)?;
            let _ = edit.add("/body/p[99]", NewNode::wire("run"));
            Ok(())
        })
        .unwrap_err();
    assert_eq!(error.item(), Some(1));
}

/// Compare one grouped batch with separate commits: paths, bytes and undo.
fn assert_groups_match(items: &[litchi_ops::BatchItem<'_>], commits: std::ops::Range<usize>) {
    use litchi_ops::{BatchMode, ItemResult};

    let file = litchi_ops::create(FileFormat::Odt)
        .unwrap()
        .add("/body", NewNode::wire("paragraph"))
        .unwrap()
        .file;
    let grouped = file
        .batch(items, BatchMode::Atomic)
        .unwrap_or_else(|error| panic!("item {:?}: {error}", error.item()));
    let count = grouped.diagnostics().commits();
    assert!(commits.contains(&count), "{count} commits");
    let single = file.batch(items, BatchMode::BestEffort).unwrap();
    assert_eq!(single.diagnostics().commits(), items.len());
    for (left, right) in grouped.value().iter().zip(single.value()) {
        let (ItemResult::Applied(left), ItemResult::Applied(right)) = (left, right) else {
            panic!("unexpected failure")
        };
        assert_eq!(left.path, right.path);
    }
    // Do not print megabytes of package bytes on failure.
    assert!(grouped.file().to_bytes().unwrap() == single.file().to_bytes().unwrap());
    let undone = grouped.patch().inverse().apply(grouped.file()).unwrap();
    assert!(undone.to_bytes().unwrap() == file.to_bytes().unwrap());
}

fn add(parent: &'static str, kind: &'static str, text: String) -> litchi_ops::BatchItem<'static> {
    let mut item = litchi_ops::BatchItem::new("add");
    item.parent = Some(parent.into());
    item.kind = Some(kind.into());
    item.props = Some(litchi_ops::Props::new().with(litchi_ops::Key::wire("text"), text));
    item
}

#[test]
fn paragraphs_above_the_authored_text_limit_publish_in_several_groups() {
    let items: Vec<_> = (0..17)
        .map(|n| {
            add(
                "/body",
                "paragraph",
                format!("{n} {}", "plain words ".repeat(83_000)),
            )
        })
        .collect();
    assert_groups_match(&items, 2..10);
}

#[test]
fn runs_above_the_authored_text_limit_publish_in_several_groups() {
    let items: Vec<_> = (0..17)
        .map(|n| {
            let mut item = add("/body/p[1]", "run", format!("{n}{}", "x".repeat(1_000_000)));
            let props = item.props.take().unwrap();
            item.props = Some(props.with(litchi_ops::Key::wire("bold"), true));
            item
        })
        .collect();
    assert_groups_match(&items, 2..10);
}

#[test]
fn encoded_spaces_and_references_count_towards_the_group() {
    use litchi_ops::BatchMode;

    // Each paragraph authors 9,000 attributes or 80,000 parser events. All
    // of them together exceed the audit limits of one publication.
    for (count, sample) in [(28, "\t  ".repeat(9_000)), (14, "a&".repeat(40_000))] {
        let items: Vec<_> = (0..count)
            .map(|_| add("/body", "paragraph", sample.clone()))
            .collect();
        let file = litchi_ops::create(FileFormat::Odt).unwrap();
        let grouped = file.batch(&items, BatchMode::Atomic).unwrap();
        assert!((2..count / 2).contains(&grouped.diagnostics().commits()));
        let last = text(grouped.file(), &format!("/body/p[{count}]"));
        assert!(last == sample);
    }
}

#[test]
fn an_append_that_is_too_large_by_itself_reports_its_own_item() {
    use litchi_ops::BatchMode;

    let mut items = vec![add("/body", "paragraph", "one".to_owned())];
    items.push(add("/body", "paragraph", "\t  ".repeat(300_000)));
    items.push(add("/body", "paragraph", "three".to_owned()));
    let file = litchi_ops::create(FileFormat::Odt).unwrap();
    let error = file.batch(&items, BatchMode::Atomic).unwrap_err();
    assert_eq!(error.item(), Some(1));
}

#[test]
fn a_signed_document_refuses_an_append_before_returning_a_path() {
    let path = std::path::Path::new(env!("CARGO_MANIFEST_DIR"))
        .join("../../test-data/libreoffice-core/xmlsecurity/qa/unit/signing/data/signed_with_x509certificate_chain.odt");
    let file = open_bytes(std::fs::read(path).unwrap()).unwrap();
    let error = file
        .edit(|edit| {
            let error = edit
                .add("/body", NewNode::wire("paragraph"))
                .expect_err("a signed document is read-only");
            assert_eq!(error.code(), litchi_ops::Code::DocumentProtected);
            Err::<(), _>(error)
        })
        .unwrap_err();
    assert_eq!(error.item(), Some(0));
}
