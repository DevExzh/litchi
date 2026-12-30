//! Placement counts top-level drawings of all kinds. Returned paths count one kind.
use super::{shape, slide, text};
use litchi_core::{FileFormat, Position};
use litchi_ops::batch::{Options, Unsupported};
use litchi_ops::{
    BatchItem, BatchMode, Code, File, ItemResult, Key, NewNode, OpenOptions, Placement, Props,
    SourceMode, open_bytes, open_bytes_with,
};

const SLIDE: &str = "/slide[1]";
const FIRST: &str = "/slide[1]/shape[1]";
const CONNECTOR: &str = "/slide[1]/connector[1]";
const PNG: &str = "data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==";

fn property(file: &File, path: &str, key: &str) -> String {
    file.get(path)
        .unwrap()
        .view()
        .format()
        .unwrap()
        .find(|p| p.key() == key)
        .unwrap_or_else(|| panic!("missing {path}.{key}"))
        .to_string()
}

#[test]
fn every_drawing_can_go_between_a_connector_and_a_rectangle() {
    let bytes = include_bytes!("../../../../test-data/ooxml/pptx/connectorConnection.pptx");
    let open =
        |mode| open_bytes_with(bytes.to_vec(), &OpenOptions::new().source_mode(mode)).unwrap();
    let created = slide()
        .edit(|edit| {
            edit.add(SLIDE, shape())?;
            edit.add(SLIDE, shape().prop(Key::wire("x"), "4in"))?;
            edit.add(
                SLIDE,
                NewNode::wire("connector")
                    .prop(Key::wire("from"), FIRST)
                    .prop(Key::wire("to"), "/slide[1]/shape[2]")
                    .at(Placement::Start),
            )
        })
        .unwrap();
    for file in [
        open(SourceMode::Auto),
        open(SourceMode::Eager),
        created.file().clone(),
    ] {
        let bytes = file.to_bytes().unwrap();
        let start = property(&file, CONNECTOR, "startShape");
        for (node, path) in [
            (shape().prop(Key::wire("geometry"), "ellipse"), FIRST),
            (
                NewNode::wire("textbox")
                    .prop(Key::wire("width"), "2cm")
                    .prop(Key::wire("height"), "1cm"),
                FIRST,
            ),
            (
                NewNode::wire("img").prop(Key::wire("src"), PNG),
                "/slide[1]/picture[1]",
            ),
            (NewNode::wire("table"), "/slide[1]/table[1]"),
            (
                NewNode::wire("chart").prop(Key::wire("data"), "S:1,2"),
                "/slide[1]/chart[1]",
            ),
            (
                NewNode::wire("connection")
                    .prop(Key::wire("from"), FIRST)
                    .prop(Key::wire("to"), "/slide[1]/shape[2]"),
                "/slide[1]/connector[2]",
            ),
        ] {
            for placement in [
                Placement::Position(Position::new(1)),
                Placement::before(FIRST).unwrap(),
                Placement::after(CONNECTOR).unwrap(),
            ] {
                let commit = file
                    .edit(|edit| {
                        let placed = node.clone().prop(Key::wire("name"), "Placed").at(placement);
                        edit.add(SLIDE, placed)
                    })
                    .unwrap();
                assert_eq!(commit.value().to_string(), path);
                let reopened = open_bytes(commit.file().to_bytes().unwrap()).unwrap();
                assert_eq!(property(&reopened, path, "name"), "Placed");
                assert_eq!(property(&reopened, path, "zorder"), "2");
                assert_eq!(property(&reopened, CONNECTOR, "startShape"), start);
                assert!(
                    commit
                        .patch()
                        .inverse()
                        .apply(&reopened)
                        .unwrap()
                        .to_bytes()
                        .unwrap()
                        == bytes
                );
            }
        }
    }
}

#[test]
fn warnings_and_replay_keep_the_staged_order() {
    let source = slide();
    let bytes = source.to_bytes().unwrap();
    let add = |text: &'static str| {
        let mut item = BatchItem::new("add");
        item.parent = Some(SLIDE.into());
        item.kind = Some("shape".into());
        item.props = Some(Props::from_wire([
            ("width", "1in"),
            ("height", "1in"),
            ("text", text),
        ]));
        item
    };
    let mut first = add("first");
    first.index = Some(0);
    let mut second = add("second");
    second.after = Some(FIRST.into());
    let mut third = add("third");
    third.before = Some("/slide[1]/shape[3]".into());
    third
        .props
        .as_mut()
        .unwrap()
        .push(Key::wire("OpAcItY"), "0.5");
    let items = [add("last"), first, second, third];
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let options = Options::new().mode(mode).unsupported(Unsupported::Warn);
        let batch = source.batch_with(&items, &options).unwrap();
        let ItemResult::Applied(applied) = &batch.value()[3] else {
            panic!("expected a placed shape {mode:?} {:?}", batch.value())
        };
        assert!(applied.changed);
        assert_eq!(applied.warnings[0].property_wire(), Some("OpAcItY"));
        let saved = open_bytes(batch.file().to_bytes().unwrap()).unwrap();
        assert!(
            batch
                .patch()
                .inverse()
                .apply(&saved)
                .unwrap()
                .to_bytes()
                .unwrap()
                == bytes
        );
        let replay = litchi_ops::create(FileFormat::Pptx)
            .unwrap()
            .batch(saved.dump().unwrap().items(), mode)
            .unwrap();
        for (n, expected) in ["first", "second", "third", "last"].iter().enumerate() {
            let path = format!("{SLIDE}/shape[{}]", n + 1);
            assert_eq!(text(&saved, &path), *expected);
            assert_eq!(text(replay.file(), &path), *expected);
        }
    }
}

#[test]
fn placement_requires_an_existing_sibling_and_a_single_destination() {
    let file = slide()
        .add("/", NewNode::wire("slide"))
        .unwrap()
        .file
        .add("/slide[2]", shape())
        .unwrap()
        .file;
    let original = file.to_bytes().unwrap();
    for (placement, code) in [
        (Placement::before(FIRST).unwrap(), Code::PathNotFound),
        (
            Placement::after("/slide[2]/shape[1]").unwrap(),
            Code::UnsupportedType,
        ),
        (Placement::before(SLIDE).unwrap(), Code::UnsupportedType),
        (
            Placement::inside("/slide[2]").unwrap(),
            Code::UnsupportedType,
        ),
    ] {
        assert_eq!(
            file.add(SLIDE, shape().at(placement)).unwrap_err().code(),
            code
        );
    }
    for node in [
        shape()
            .prop(Key::wire("Z-Order"), "back")
            .at(Placement::Start),
        shape()
            .at(Placement::Start)
            .prop(Key::wire("Z-Order"), "back"),
    ] {
        let error = file.add(SLIDE, node).unwrap_err();
        assert_eq!(
            (error.code(), error.property_wire()),
            (Code::InvalidArgument, Some("Z-Order"))
        );
    }
    assert!(file.to_bytes().unwrap() == original);
}

#[test]
fn masters_and_layouts_own_their_drawings_and_protect_inherited_titles() {
    for file in [
        litchi_ops::create(FileFormat::Pptx).unwrap(),
        open_bytes(
            include_bytes!("../../../../test-data/ooxml/pptx/shape-soft-edges.pptx").to_vec(),
        )
        .unwrap(),
    ] {
        let bytes = file.to_bytes().unwrap();
        for owner in ["/slideMaster[1]", "/slideMaster[1]/slideLayout[1]"] {
            for kind in ["textbox", "shape", "picture", "table", "chart", "connector"] {
                let mut add = BatchItem::new("add");
                add.kind = Some(kind.into());
                add.parent = Some(owner.into());
                add.index = Some(0);
                let mut props = match kind {
                    "picture" => Props::from_wire([("src", PNG)]),
                    "chart" => Props::from_wire([("data", "S:1,2")]),
                    _ => Props::from_wire([("width", "2cm"), ("height", "1cm")]),
                };
                props.push(Key::wire("name"), "Design");
                if kind == "textbox" {
                    props.push(Key::wire("OpAcItY"), "0.5");
                }
                add.props = Some(props);
                for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
                    let options = Options::new().mode(mode).unsupported(Unsupported::Warn);
                    let commit = file
                        .batch_with(std::slice::from_ref(&add), &options)
                        .unwrap();
                    let ItemResult::Applied(result) = &commit.value()[0] else {
                        panic!("add {owner} {kind}")
                    };
                    if kind == "textbox" {
                        assert_eq!(result.warnings[0].property_wire(), Some("OpAcItY"));
                    }
                    let path = result.path.as_ref().unwrap().to_string();
                    let saved = commit.file().to_bytes().unwrap();
                    let copy = open_bytes(saved.clone()).unwrap();
                    assert_eq!(property(&copy, &path, "name"), "Design");
                    assert_eq!(property(&copy, &path, "zorder"), "1");
                    let dump = copy.dump().unwrap();
                    assert!(
                        dump.warnings()
                            .iter()
                            .any(|w| w.message().contains("masters and layouts"))
                    );
                    litchi_ops::create(FileFormat::Pptx)
                        .unwrap()
                        .batch(dump.into_items(), mode)
                        .unwrap();
                    let mut remove = BatchItem::new("remove");
                    remove.path = Some(path.into());
                    let removed = copy.batch(&[remove], mode).unwrap_or_else(|err| {
                        panic!(
                            "remove {owner} {kind} {err} {:?}",
                            std::error::Error::source(&err)
                        )
                    });
                    assert!(matches!(&removed.value()[0], ItemResult::Applied(r) if r.changed));
                    assert!(
                        removed
                            .patch()
                            .inverse()
                            .apply(removed.file())
                            .unwrap()
                            .to_bytes()
                            .unwrap()
                            == saved
                    );
                    assert!(
                        commit
                            .patch()
                            .inverse()
                            .apply(&copy)
                            .unwrap()
                            .to_bytes()
                            .unwrap()
                            == bytes
                    );
                }
            }
        }
    }
    let mut deck = litchi_ops::create(FileFormat::Pptx).unwrap();
    for layout in ["Title Slide", "Blank", "Title Slide"] {
        deck = deck
            .add(
                "/",
                NewNode::wire("slide").prop(Key::wire("layout"), layout),
            )
            .unwrap()
            .file;
    }
    for owner in ["/slideMaster[1]", "/slideLayout[1]"] {
        let error = deck
            .remove(format!("{owner}/shape[1]").as_str())
            .unwrap_err();
        assert_eq!(error.code(), Code::UnsupportedCapability);
        assert!(error.message().contains("[1, 3]"), "{error}");
    }
}
