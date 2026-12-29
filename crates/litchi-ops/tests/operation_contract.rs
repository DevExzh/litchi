//! Exercise the operations reported by the format registry.
#![cfg(all(
    feature = "doc",
    feature = "docx",
    feature = "ppt",
    feature = "pptx",
    feature = "rtf",
    feature = "xls",
    feature = "xlsb",
    feature = "xlsx",
    feature = "equation"
))]
use std::num::{NonZeroU64, NonZeroUsize};

use litchi_core::{
    Budget, CancellationSource, ExecutionContext, ExecutionLimits, FileFormat, Limits,
};
use litchi_ops::capabilities::Capabilities;
use litchi_ops::{
    File, NewNode, OpenOptions, Placement, create, open, open_bytes_with, props::wire_entries,
};

const FORMATS: [FileFormat; 8] = [
    FileFormat::Doc,
    FileFormat::Docx,
    FileFormat::Rtf,
    FileFormat::Ppt,
    FileFormat::Pptx,
    FileFormat::Xls,
    FileFormat::Xlsb,
    FileFormat::Xlsx,
];

fn fixture(name: &str) -> File {
    open(
        std::path::Path::new(env!("CARGO_MANIFEST_DIR"))
            .join("../../test-data")
            .join(name),
    )
    .unwrap()
}

fn add(f: &File, path: &str, kind: &str, props: &[&str]) -> File {
    f.add(
        path,
        NewNode::wire(kind).with_props(wire_entries(props)).unwrap(),
    )
    .unwrap_or_else(|e| panic!("{:?} {kind} add {path} {e}", f.format()))
    .file
}

fn set(f: &File, path: &str, props: &[&str]) -> File {
    f.set(path, wire_entries(props))
        .unwrap_or_else(|e| panic!("{:?} set {path} {e}", f.format()))
}

#[path = "operation_contract/flags.rs"]
mod flags;
#[path = "operation_contract/refusals.rs"]
mod refusals;

fn batch(file: &File, json: &str) -> litchi_ops::Result<File> {
    let items = litchi_ops::batch::from_bytes(json.as_bytes(), &Default::default()).unwrap();
    file.batch(items, litchi_ops::BatchMode::Atomic)
        .map(litchi_ops::BatchCommit::into_file)
}

#[test]
fn execution_options_allow_ordinary_edits() {
    let budget = Budget::root(
        "open",
        Limits::new(u64::MAX, u64::MAX, u64::MAX, u64::MAX, u64::MAX, u64::MAX),
    );
    let (_source, token) = CancellationSource::pair();
    let limits =
        ExecutionLimits::new(NonZeroUsize::MIN, NonZeroUsize::MIN, NonZeroU64::MAX, 0).unwrap();
    let options = OpenOptions::new().execution(ExecutionContext::new(budget, token, limits));
    for fmt in [FileFormat::Doc, FileFormat::Docx] {
        let first = add(&create(fmt).unwrap(), "/body", "paragraph", &["text=First"]);
        let second = add(&first, "/body", "paragraph", &["text=Next"]);
        let doc = open_bytes_with(second.to_bytes().unwrap(), &options).unwrap();
        let added = add(&doc, "/body", "paragraph", &["text=Last"]);
        let before = added.to_bytes().unwrap();
        let structural_batch = if fmt == FileFormat::Doc {
            r#"[{"command":"add","parent":"/body","type":"paragraph","props":{"text":"Another"}}]"#
        } else {
            r#"[{"command":"add","parent":"/body","type":"paragraph","props":{"text":"one\ntwo\u000bthree"}}]"#
        };
        for changed in [
            set(&added, "/body/p[2]", &["align=center"]),
            added.remove("/body/p[2]").unwrap(),
            added.move_to("/body/p[2]", Placement::Start).unwrap(),
            added.swap("/body/p[1]", "/body/p[2]").unwrap(),
            batch(&added, structural_batch).unwrap(),
        ] {
            assert!(
                before != changed.to_bytes().unwrap(),
                "{fmt:?} structural edit"
            );
        }
    }
    let book = create(FileFormat::Xlsx).unwrap().to_bytes().unwrap();
    let opened = open_bytes_with(book, &options).unwrap();
    let changed = set(&opened, "/Sheet1/A1", &["value=Example"]);
    let directory = tempfile::tempdir().unwrap();
    let output = directory.path().join("edited.xlsx");
    changed.save_as(&output).unwrap();
    assert!(open(output).unwrap().text().unwrap().contains("Example"));

    let bytes = fixture("poi/test-data/xmldsign/hello-world-signed.pptx")
        .to_bytes()
        .unwrap();
    let File::Signed(locked) = open_bytes_with(bytes, &options).unwrap() else {
        panic!("signed fixture")
    };
    let deck = set(&locked.unsign(), "/", &["title=New"]);
    assert!(
        !litchi_ops::open_bytes(deck.to_bytes().unwrap())
            .unwrap()
            .is_signed()
    );
}

#[test]
fn ppt_frame_names_and_structural_batches_are_writable() {
    let deck = fixture("poi/test-data/slideshow/sound.ppt");
    let named = set(&deck, "/slide[1]/picture[1]", &["name=Frame"]);
    assert!(named.to_bytes().unwrap() != deck.to_bytes().unwrap());
    let commands = r#"[
        {"command":"add","parent":"/","type":"slide"},
        {"command":"set","path":"/slide[1]","props":{"hidden":true}}
    ]"#;
    let edited = batch(&deck, commands).unwrap();
    assert!(edited.to_bytes().unwrap() != deck.to_bytes().unwrap());
}

#[test]
fn pptx_merged_dividers_accept_borders() {
    let slide = add(
        &create(FileFormat::Pptx).unwrap(),
        "/",
        "slide",
        &["layout=Blank"],
    );
    let grid = add(&slide, "/slide[1]", "table", &["rows=2", "cols=2"]);
    let merged = set(&grid, "/slide[1]/table[1]/tr[1]/tc[1]", &["colspan=2"]);
    let styled = set(
        &merged,
        "/slide[1]/table[1]",
        &["border.vertical=1pt solid #FF0000"],
    );
    assert!(styled.to_bytes().unwrap() != merged.to_bytes().unwrap());
}

#[test]
fn rtf_body_edits_work_beside_fields_and_in_compressed_files() {
    fn text(file: &File, path: &str) -> String {
        file.get(path)
            .unwrap()
            .view()
            .text()
            .unwrap()
            .unwrap()
            .into_owned()
    }

    let body = br"{\rtf1\ansi\pard One{\field{\*\fldinst PAGE}{\fldrslt 42}}{\b two}{\i three}\par\pard Other\par\trowd\cellx2000\pard\intbl {\b A}{\i B}\cell\row}";
    let compressed = litchi_rtf::transport::compress(body, true, Default::default()).unwrap();
    let first = "/body/p[1]/r[1]";
    let third = "/body/p[1]/r[3]";
    let p = "/body/p[1]";
    let q = "/body/p[2]";
    let cell = "/body/tbl[1]/tr[1]/tc[1]";
    for bytes in [body.as_slice(), &compressed] {
        let file = litchi_ops::open_bytes(bytes).unwrap();
        let moved = file
            .move_to(first, Placement::after(third).unwrap())
            .unwrap();
        assert_eq!(text(&moved, p), "twothreeOne");
        assert_eq!(text(&file.swap(first, third).unwrap(), p), "threetwoOne");
        assert_eq!(text(&set(&file, first, &["text=New"]), p), "Newtwothree");
        assert_eq!(text(&file.remove(first).unwrap(), p), "twothree");
        assert_eq!(text(&set(&file, cell, &["text=New"]), cell), "New");
        assert_eq!(text(&set(&file, q, &["text=New"]), q), "New");
        assert_eq!(text(&file.swap(p, q).unwrap(), p), "Other");
        assert!(file.remove(q).unwrap().find(q).unwrap().is_none());
        let added = add(&file, "/body", "paragraph", &["text=New"]);
        assert_eq!(text(&added, "/body/p[3]"), "New");
    }
}

#[test]
fn rtf_compressed_body_picture_can_be_removed() {
    let body = br"{\rtf1\ansi\pard First{\i {\pict\pngblip\picw10\pich10 89504e470d0a1a0a0000000d49484452}} End\par}";
    let compressed = litchi_rtf::transport::compress(body, true, Default::default()).unwrap();
    let file = litchi_ops::open_bytes(compressed).unwrap();
    let changed = file.remove("/body/p[1]/picture[1]").unwrap();
    assert_eq!(changed.query("picture").unwrap().count(), 0);
    assert_eq!(file.text().unwrap(), changed.text().unwrap());
}
