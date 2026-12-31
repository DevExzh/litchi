//! RTF find/replace through `set` with `find=` and `replace=`:
//! one native run-text replacement per changed run, each run keeping
//! its character formatting; a cross-run match collapses into the run where
//! it starts.
#![cfg(feature = "rtf")]

use litchi_ops::{BatchItem, Code, File, Props, open_bytes};

const INPUT: &[u8] =
    br"{\rtf1\ansi{\fonttbl{\f0\fnil Example Sans;}}\f0 draft one, dra{\b ft two}\par Draft tail}";

fn find(file: &File, path: &str, props: Props<'_>) -> litchi_ops::Result<(File, Option<usize>)> {
    let mut item = BatchItem::new("set");
    item.path = Some(path.into());
    item.props = Some(props);
    let commit = file.apply(&item)?;
    Ok((commit.file().clone(), commit.value().matched()))
}

fn text(file: &File, path: &str) -> String {
    file.get(path)
        .unwrap()
        .view()
        .text()
        .unwrap()
        .map(std::borrow::Cow::into_owned)
        .unwrap_or_default()
}

#[test]
fn matches_collapse_into_their_first_run() {
    let file = open_bytes(INPUT).unwrap();
    assert_eq!(text(&file, "/body/p[1]/r[2]"), "ft two");
    let (after, matched) = find(
        &file,
        "/",
        Props::new()
            .with(litchi_ops::Key::wire("find"), "draft")
            .with(litchi_ops::Key::wire("replace"), "final"),
    )
    .unwrap();
    assert_eq!(matched, Some(2));
    assert_eq!(text(&after, "/body/p[1]"), "final one, final two");
    assert_eq!(text(&after, "/body/p[1]/r[1]"), "final one, final");
    assert_eq!(text(&after, "/body/p[1]/r[2]"), " two");
    assert_eq!(text(&after, "/body/p[2]"), "Draft tail");
    let reopened = open_bytes(after.to_bytes().unwrap()).unwrap();
    assert_eq!(text(&reopened, "/body/p[1]"), "final one, final two");
    // Run scope, case folding and zero matches.
    let (_, matched) = find(
        &file,
        "/body/p[1]/r[2]",
        Props::new()
            .with(litchi_ops::Key::wire("find"), "draft")
            .with(litchi_ops::Key::wire("replace"), "x"),
    )
    .unwrap();
    assert_eq!(matched, Some(0));
    let (_, matched) = find(
        &file,
        "/body",
        Props::new()
            .with(litchi_ops::Key::wire("find"), "DRAFT")
            .with(litchi_ops::Key::wire("replace"), "x")
            .with(litchi_ops::Key::wire("matchCase"), false),
    )
    .unwrap();
    assert_eq!(matched, Some(3));
    let before = file.to_bytes().unwrap();
    let (after, matched) = find(
        &file,
        "/",
        Props::new()
            .with(litchi_ops::Key::wire("find"), "absent")
            .with(litchi_ops::Key::wire("replace"), "x"),
    )
    .unwrap();
    assert_eq!(matched, Some(0));
    assert_eq!(after.to_bytes().unwrap(), before);
}

#[test]
fn formatting_is_refused() {
    let file = open_bytes(INPUT).unwrap();
    let error = find(
        &file,
        "/",
        Props::new()
            .with(litchi_ops::Key::wire("find"), "draft")
            .with(litchi_ops::Key::wire("replace"), "x")
            .with(litchi_ops::Key::wire("bold"), true),
    )
    .unwrap_err();
    assert_eq!(error.code(), Code::UnsupportedProperty);
    assert_eq!(error.property_wire(), Some("bold"));
}

#[test]
fn empty_unicode_replacement_lets_equal_neighbors_join() {
    let bytes = br"{\rtf1\ansi\pard caf\u233? au lait{\b chaud}\par}";
    let source = open_bytes(bytes).unwrap();
    let (after, matched) = find(
        &source,
        "/body/p[1]",
        Props::new()
            .with(litchi_ops::Key::wire("find"), "é")
            .with(litchi_ops::Key::wire("replace"), ""),
    )
    .unwrap();
    assert_eq!(matched, Some(1));
    let file = open_bytes(after.to_bytes().unwrap()).unwrap();
    assert_eq!(text(&file, "/body/p[1]/r[1]"), "caf au lait");
    assert_eq!(text(&file, "/body/p[1]/r[2]"), "chaud");
    assert_eq!(file.query("r[bold=true]").unwrap().count(), 1);
    assert_eq!(source.to_bytes().unwrap(), bytes);
}

#[test]
fn cell_find_and_replace_is_declared_as_a_body_only_operation() {
    use litchi_ops::capabilities::Subject;
    let f = open_bytes(br"{\rtf1\trowd\cellx1000\pard\intbl A\cell\row}".as_slice()).unwrap();
    assert!(f.capabilities().gaps().any(|gap| matches!(
        gap.subject(),
        Subject::OperationWire {
            context: "table-cell-find-replace",
            ..
        }
    )));
    for suffix in ["", "/p[1]", "/p[1]/r[1]"] {
        let path = format!("/body/tbl[1]/tr[1]/tc[1]{suffix}");
        let e = find(
            &f,
            &path,
            Props::from_wire([("find", "A"), ("replace", "B")]),
        )
        .unwrap_err();
        assert_eq!(e.code(), Code::UnsupportedType);
    }
}
