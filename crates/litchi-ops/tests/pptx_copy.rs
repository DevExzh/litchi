//! Same-file copies with property overrides and ordered batch references.
#![cfg(feature = "pptx")]

use litchi_core::FileFormat;
use litchi_ops::batch::{Options, SourceLimits, Unsupported, from_bytes};
use litchi_ops::{
    BatchItem, BatchMode, Code, File, ItemResult, Key, NewNode, Placement, create, open_bytes,
};

fn commands(json: &str) -> Vec<BatchItem<'_>> {
    from_bytes(json.as_bytes(), &SourceLimits::default()).unwrap()
}

fn deck() -> File {
    let source=create(FileFormat::Pptx).unwrap().batch(commands(r#"[
        {"command":"add","parent":"/","type":"slide","props":{"layout":"Blank","name":"Sample"}},
        {"command":"add","parent":"/slide[1]","type":"shape","props":{"text":"Hello","x":"1in","y":"2in","width":"2in","height":"1in"}},
        {"command":"add","parent":"/slide[1]/shape[1]","type":"animation","props":{"effect":"fade"}},
        {"command":"set","path":"/slide[1]","props":{"notes":"Original speaker"}},
        {"command":"add","parent":"/","type":"slide","props":{"layout":"Blank"}}
    ]"#),BatchMode::Atomic).unwrap();
    open_bytes(source.file().to_bytes().unwrap()).unwrap()
}

fn property(file: &File, path: &str, key: &str) -> String {
    file.get(path)
        .unwrap()
        .view()
        .format()
        .unwrap()
        .find(|p| p.key() == key)
        .unwrap_or_else(|| panic!("missing {path} {key}"))
        .value()
        .to_string()
}

#[test]
fn position_assignments_notes_and_exact_undo() {
    let file = deck();
    let before = file.to_bytes().unwrap();
    let commit = file
        .edit(|edit| {
            let added = edit.add(
                "/",
                NewNode::copy_from("/slide[1]")
                    .at(Placement::before("/slide[1]")?)
                    .prop(Key::wire("name"), "Copy")
                    .prop(Key::wire("hidden"), true),
            )?;
            assert_eq!(added.to_string(), "/slide[1]");
            edit.set(
                "/slide[1]",
                litchi_ops::Props::from_wire([("notes", "New speaker")]),
            )
        })
        .unwrap();
    let after = open_bytes(commit.file().to_bytes().unwrap()).unwrap();
    assert_eq!(property(&after, "/slide[1]", "name"), "Copy");
    assert_eq!(property(&after, "/slide[2]", "name"), "Sample");
    assert_eq!(
        after
            .get("/slide[1]/notes")
            .unwrap()
            .view()
            .text()
            .unwrap()
            .unwrap(),
        "New speaker"
    );
    assert_eq!(
        after
            .get("/slide[2]/notes")
            .unwrap()
            .view()
            .text()
            .unwrap()
            .unwrap(),
        "Original speaker"
    );
    assert!(after.get("/slide[1]/shape[1]/animation[1]").is_ok());
    assert_eq!(
        commit
            .patch()
            .inverse()
            .apply(commit.file())
            .unwrap()
            .to_bytes()
            .unwrap(),
        before
    );
}

#[test]
fn appended_slides_follow_the_staged_order_and_report_each_item() {
    let source = deck();
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let mut items = commands(
            r#"[
            {"command":"add","parent":"/","from":"/slide[1]"},
            {"command":"add","parent":"/","from":"/slide[3]"},
            {"command":"add","parent":"/","from":"/slide[4]","props":{"name":"Sample"}}
        ]"#,
        );
        let result = source.batch(items.clone(), mode).unwrap();
        for (index, item) in result.value().iter().enumerate() {
            let ItemResult::Applied(added) = item else {
                panic!("{item:?}")
            };
            assert!(added.changed);
            assert_eq!(
                added.path.as_ref().unwrap().to_string(),
                format!("/slide[{}]", index + 3)
            );
        }
        assert!(
            open_bytes(result.file().to_bytes().unwrap())
                .unwrap()
                .get("/slide[5]/shape[1]")
                .is_ok()
        );
        items[1].from = Some("/slide[99]".into());
        items[2].from = Some("/slide[1]".into());
        let failed = source.batch(items, mode);
        if mode == BatchMode::Atomic {
            assert_eq!(failed.unwrap_err().item(), Some(1));
        } else {
            let partial = failed.unwrap();
            assert!(matches!(&partial.value()[1],ItemResult::Failed(e) if e.item()==Some(1)));
            assert!(partial.file().get("/slide[4]").is_ok());
        }
    }
}

#[test]
fn copy_uses_the_new_drawing_and_keeps_the_original_animation() {
    let source = deck();
    let commit=source.batch(commands(r#"[
        {"command":"add","parent":"/slide[1]","from":"/slide[1]/shape[1]","props":{"x":"3cm","text":"Second"}},
        {"command":"add","parent":"/slide[2]","from":"/slide[1]/shape[2]","props":{"y":"1cm"}}
    ]"#),BatchMode::Atomic).unwrap();
    let file = open_bytes(commit.file().to_bytes().unwrap()).unwrap();
    for (path, text, x, y) in [
        ("/slide[1]/shape[1]", "Hello", "2.54cm", "5.08cm"),
        ("/slide[1]/shape[2]", "Second", "3cm", "156pt"),
        ("/slide[2]/shape[1]", "Second", "3cm", "1cm"),
    ] {
        assert_eq!(
            file.get(path).unwrap().view().text().unwrap().unwrap(),
            text
        );
        assert_eq!(property(&file, path, "x"), x);
        assert_eq!(property(&file, path, "y"), y);
        assert!(file.get(&format!("{path}/animation[1]")).is_ok());
    }
}

#[test]
fn warnings_retry_the_copy_once_and_invalid_values_abort() {
    let source = deck();
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let opts = Options::new().mode(mode).unsupported(Unsupported::Warn);
        let result=source.batch_with(commands(r#"[
            {"command":"add","parent":"/","from":"/slide[1]","props":{"BadField":"x","name":"Draft"}}
        ]"#),&opts).unwrap();
        let ItemResult::Applied(added) = &result.value()[0] else {
            panic!("copy should succeed")
        };
        assert_eq!(added.warnings[0].property_wire(), Some("BadField"));
        assert_eq!(property(result.file(), "/slide[3]", "name"), "Draft");
        assert!(result.file().get("/slide[4]").is_err());
    }
    assert_eq!(
        source
            .add(
                "/",
                NewNode::copy_from("/slide[1]").prop(Key::wire("hidden"), "foo")
            )
            .unwrap_err()
            .code(),
        Code::InvalidValue
    );
}

#[test]
fn powerpoint_comment_parts_follow_the_slide() {
    for (fixture, index, kind) in [
        (
            "libreoffice-core/sd/qa/unit/data/pptx/tdf89064.pptx",
            1,
            "comment",
        ),
        (
            "microsoft-office/powerpoint/powerpoint-navigation-review.pptx",
            4,
            "modernComment",
        ),
    ] {
        let path = std::path::Path::new(env!("CARGO_MANIFEST_DIR"))
            .join("../../test-data")
            .join(fixture);
        let deck = open_bytes(std::fs::read(path).unwrap()).unwrap();
        let source = format!("/slide[{index}]");
        let copy = deck
            .add("/", NewNode::copy_from(&source))
            .unwrap_or_else(|e| panic!("{fixture} {e} {}", e.message()));
        let reopened = open_bytes(copy.to_bytes().unwrap()).unwrap();
        for slide in [source, copy.path.to_string()] {
            let path = format!("{slide}/{kind}[1]");
            assert!(reopened.get(&path).is_ok(), "{fixture} {path}");
        }
    }
}

#[test]
fn charts_are_private_but_the_source_keeps_its_data() {
    let file=deck().batch(commands(r#"[
        {"command":"add","parent":"/slide[1]","type":"chart","props":{"chartType":"column","data":"Sales:1,2","title":"Original"}},
        {"command":"add","parent":"/","from":"/slide[1]"},
        {"command":"add","parent":"/slide[2]","from":"/slide[1]/chart[1]","props":{"title":"Drawing"}},
        {"command":"set","path":"/slide[3]/chart[1]","props":{"title":"Slide"}}
    ]"#),BatchMode::Atomic).unwrap().into_file();
    let reopened = open_bytes(file.to_bytes().unwrap()).unwrap();
    for (i, title) in [(1, "Original"), (2, "Drawing"), (3, "Slide")] {
        assert_eq!(
            property(&reopened, &format!("/slide[{i}]/chart[1]"), "title"),
            title
        );
    }
}

#[test]
fn jumps_within_the_slide_follow_the_copy_and_other_links_keep_their_target() {
    let items = commands(
        r#"[
          {"command":"set","path":"/slide[1]/shape[1]","props":{"link":"slide[1]"}},
          {"command":"add","parent":"/slide[1]","type":"shape","props":{"text":"Other","link":"slide[2]","width":"1cm","height":"1cm"}},
          {"command":"add","parent":"/","from":"/slide[1]"}
        ]"#,
    );
    let copied = deck().batch(items, BatchMode::Atomic).unwrap().into_file();
    let file = open_bytes(copied.to_bytes().unwrap()).unwrap();
    for (slide, jump) in [(1, "slide[1]"), (3, "slide[3]")] {
        for (shape, target) in [(1, jump), (2, "slide[2]")] {
            let link = format!("/slide[{slide}]/shape[{shape}]/hyperlink");
            assert_eq!(property(&file, &link, "link"), target);
        }
    }
}

#[path = "pptx_copy/producer.rs"]
mod producer;
