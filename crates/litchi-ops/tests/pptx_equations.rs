//! PPTX equations through the unified API: add, set and remove in
//! PowerPoint's form, for source and eager owners, with read-back, untouched
//! equations kept, and typed refusals that leave the input intact.
#![cfg(feature = "pptx")]

use litchi_core::FileFormat;
#[cfg(feature = "equation")]
use litchi_ops::batch::{Options, Unsupported};
#[cfg(feature = "equation")]
use litchi_ops::{BatchItem, BatchMode, ItemResult};
use litchi_ops::{Code, File, NewNode, OpenOptions, SourceMode, props};

const HANDOUT: &[u8] = include_bytes!(
    "../../../test-data/microsoft-office/powerpoint/powerpoint-fonts-math-handout.pptx"
);
#[cfg(feature = "pptx-math")]
const MCE: &[u8] =
    include_bytes!("../../../test-data/libreoffice-core/oox/qa/unit/data/import-mce.pptx");

#[cfg(feature = "pptx-math")]
fn prop(file: &File, path: &str, key: &str) -> Option<String> {
    file.get(path)
        .unwrap()
        .view()
        .format()
        .unwrap()
        .find(|prop| prop.key() == key)
        .map(|prop| prop.value().to_string())
}

#[cfg(feature = "pptx-math")]
/// The OMML of the `index`-th equation of slide `slide` (both from 1).
fn omml(file: &File, slide: usize, index: usize) -> String {
    prop(file, &format!("/slide[{slide}]/equation[{index}]"), "omml").unwrap_or_default()
}

/// Both owners of `bytes`: source-backed and eager.
fn owners(bytes: &[u8]) -> [File; 2] {
    [SourceMode::Auto, SourceMode::Eager].map(|mode| {
        litchi_ops::open_bytes_with(bytes.to_vec(), &OpenOptions::new().source_mode(mode)).unwrap()
    })
}

#[cfg(feature = "pptx-math")]
fn reopen(file: &File) -> File {
    litchi_ops::open_bytes(file.to_bytes().unwrap()).unwrap()
}

#[cfg(feature = "pptx-math")]
fn compact(text: Option<String>) -> Option<String> {
    text.map(|text| text.chars().filter(|ch| !ch.is_whitespace()).collect())
}

#[cfg(feature = "pptx-math")]
fn equation_paths(file: &File) -> Vec<String> {
    file.query("equation")
        .unwrap()
        .map(|node| node.unwrap().view().path().to_string())
        .collect()
}

#[cfg(not(feature = "pptx-math"))]
#[test]
fn writes_need_the_equation_feature() {
    for file in owners(HANDOUT) {
        let error = file
            .set(
                "/slide[2]/equation[1]",
                props! { litchi_ops::Key::wire("latex") => "x" },
            )
            .unwrap_err();
        assert_eq!(error.code(), Code::UnsupportedProperty);
        assert_eq!(error.property_wire(), Some("latex"));
        let error = file.remove("/slide[2]/equation[1]").unwrap_err();
        assert_eq!(error.code(), Code::UnsupportedCapability);
        let error = file
            .add(
                "/slide[1]",
                NewNode::wire("equation").prop(litchi_ops::Key::wire("latex"), "x"),
            )
            .unwrap_err();
        assert_eq!(error.code(), Code::UnsupportedProperty);
        assert_eq!(error.property_wire(), Some("latex"));
    }
}

#[cfg(feature = "pptx-math")]
#[test]
fn equations_are_added_to_a_slide_as_text_boxes() {
    for file in owners(HANDOUT) {
        let before = file.to_bytes().unwrap();
        let added = file
            .add(
                "/slide[1]",
                NewNode::wire("equation")
                    .prop(litchi_ops::Key::wire("latex"), r"\int_0^1 x\,dx")
                    .prop(litchi_ops::Key::wire("x"), "1in")
                    .prop(litchi_ops::Key::wire("y"), "2in")
                    .prop(litchi_ops::Key::wire("size"), "24pt"),
            )
            .unwrap();
        assert_eq!(added.path.to_string(), "/slide[1]/equation[1]");
        assert_eq!(file.to_bytes().unwrap(), before, "input unchanged");
        let read = reopen(&added.file);
        assert_eq!(
            compact(prop(&read, "/slide[1]/equation[1]", "latex")).as_deref(),
            Some(r"\int_{0}^{1}x\,dx")
        );
        let written = omml(&read, 1, 1);
        assert!(written.starts_with("<m:oMathPara "), "{written}");
        assert!(written.contains(r#"sz="2400""#), "{written}");
        // The equation is reachable through its new shape as well.
        let paths = equation_paths(&read);
        assert_eq!(paths.len(), 4, "{paths:?}");
        assert!(paths[0].starts_with("/slide[1]/shape["), "{paths:?}");
        // OMML is written as given.
        let raw = r#"<m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><m:r><m:t>q</m:t></m:r></m:oMath>"#;
        let added = read
            .add(
                "/slide[1]",
                NewNode::wire("math").prop(litchi_ops::Key::wire("omml"), raw),
            )
            .unwrap();
        assert_eq!(added.path.to_string(), "/slide[1]/equation[2]");
        let read = reopen(&added.file);
        assert_eq!(omml(&read, 1, 2), raw);
    }
}

#[cfg(feature = "pptx-math")]
#[test]
fn a_powerpoint_equation_is_replaced_and_the_others_keep_their_bytes() {
    for file in owners(HANDOUT) {
        let others = [omml(&file, 3, 1), omml(&file, 4, 1)];
        let changed = file
            .set(
                "/slide[2]/equation[1]",
                props! { litchi_ops::Key::wire("latex") => r"\frac{1}{2}" },
            )
            .unwrap();
        let read = reopen(&changed);
        assert_eq!(
            compact(prop(&read, "/slide[2]/equation[1]", "latex")).as_deref(),
            Some(r"\frac{1}{2}")
        );
        assert_eq!([omml(&read, 3, 1), omml(&read, 4, 1),], others);
        // Through the shape path, with OMML.
        let raw = r#"<m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><m:r><m:t>w</m:t></m:r></m:oMath>"#;
        let shape = equation_paths(&read)[0].clone();
        assert!(shape.starts_with("/slide[2]/shape["), "{shape}");
        let changed = read
            .set(
                shape.as_str(),
                props! { litchi_ops::Key::wire("omml") => raw },
            )
            .unwrap();
        let read = reopen(&changed);
        assert_eq!(omml(&read, 2, 1), raw);
        assert_eq!(
            prop(&read, "/slide[2]/equation[1]", "latex").as_deref(),
            Some("w")
        );
        // The same content again is an exact no-op.
        let bytes = read.to_bytes().unwrap();
        let same = read
            .set(
                "/slide[2]/equation[1]",
                props! { litchi_ops::Key::wire("omml") => raw },
            )
            .unwrap();
        assert_eq!(same.to_bytes().unwrap(), bytes);
    }
}

#[cfg(feature = "pptx-math")]
#[test]
fn an_equation_is_removed_with_its_shape() {
    for file in owners(HANDOUT) {
        let before = equation_paths(&file);
        let removed = file.remove("/slide[3]/equation[1]").unwrap();
        let read = reopen(&removed);
        let after = equation_paths(&read);
        assert_eq!(after.len() + 1, before.len(), "{after:?}");
        assert!(after.iter().all(|path| !path.starts_with("/slide[3]/")));
        assert!(read.get("/slide[3]/equation[1]").is_err());
        assert_eq!(omml(&read, 4, 1), omml(&file, 4, 1));
    }
}

#[cfg(feature = "pptx-math")]
#[test]
fn an_autofit_text_box_equation_round_trips() {
    for file in owners(MCE) {
        let changed = file
            .set(
                "/slide[1]/equation[1]",
                props! { litchi_ops::Key::wire("latex") => r"a^2+b^2=c^2" },
            )
            .unwrap();
        let read = reopen(&changed);
        assert_eq!(
            compact(prop(&read, "/slide[1]/shape[1]/equation[1]", "latex")).as_deref(),
            Some("a^{2}+b^{2}=c^{2}")
        );
        let removed = read.remove("/slide[1]/shape[1]/equation[1]").unwrap();
        assert!(equation_paths(&reopen(&removed)).is_empty());
    }
}

#[cfg(feature = "pptx-math")]
#[test]
fn bad_equation_writes_are_typed_and_leave_the_input_intact() {
    for file in owners(HANDOUT) {
        let bytes = file.to_bytes().unwrap();
        let code = |result: litchi_ops::Result<litchi_ops::Added>| result.unwrap_err().code();
        assert_eq!(
            file.set(
                "/slide[2]/equation[1]",
                props! { litchi_ops::Key::wire("latex") => "x", litchi_ops::Key::wire("omml") => "<m:oMath/>" }
            )
            .unwrap_err()
            .code(),
            Code::InvalidArgument
        );
        assert_eq!(
            file.set(
                "/slide[2]/equation[1]",
                props! { litchi_ops::Key::wire("latex") => r"\frac{" }
            )
            .unwrap_err()
            .code(),
            Code::InvalidValue
        );
        assert_eq!(
            file.set(
                "/slide[2]/equation[1]",
                props! { litchi_ops::Key::wire("latex") => "" }
            )
            .unwrap_err()
            .code(),
            Code::InvalidValue
        );
        assert!(
            file.set(
                "/slide[2]/equation[1]",
                props! { litchi_ops::Key::wire("omml") => "<m:oMath><m:r>" }
            )
            .is_err()
        );
        assert!(
            file.set(
                "/slide[2]/equation[9]",
                props! { litchi_ops::Key::wire("latex") => "x" }
            )
            .is_err()
        );
        assert_eq!(
            code(
                file.add(
                    "/slide[1]/shape[1]",
                    NewNode::wire("equation")
                        .prop(litchi_ops::Key::wire("latex"), "x")
                        .prop(litchi_ops::Key::wire("x"), "1in")
                )
            ),
            Code::UnsupportedProperty
        );
        assert_eq!(
            code(file.add(
                "/",
                NewNode::wire("equation").prop(litchi_ops::Key::wire("latex"), "x")
            )),
            Code::UnsupportedType
        );
        // Caller OMML cannot refer to relationships the slide does not have.
        let linked = r#"<m:oMath><m:r><a:rPr><a:hlinkClick r:id="rId77"/></a:rPr><m:t>x</m:t></m:r></m:oMath>"#;
        assert!(
            file.set(
                "/slide[2]/equation[1]",
                props! { litchi_ops::Key::wire("omml") => linked }
            )
            .is_err()
        );
        assert_eq!(
            code(file.add("/slide[1]", NewNode::wire("equation"))),
            Code::MissingProperty
        );
        assert_eq!(
            code(
                file.add(
                    "/slide[1]",
                    NewNode::wire("equation")
                        .prop(litchi_ops::Key::wire("latex"), "x")
                        .prop(litchi_ops::Key::wire("size"), "0pt")
                )
            ),
            Code::InvalidValue
        );
        assert_eq!(file.to_bytes().unwrap(), bytes);
    }
}

#[cfg(feature = "pptx-math")]
#[test]
fn an_equation_beside_text_is_edited_with_a_text_fallback() {
    // A text box holding text and an equation, in PowerPoint's block.
    let slide = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/><mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main"><mc:Choice Requires="a14"><p:sp><p:nvSpPr><p:cNvPr id="5" name="T"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>where </a:t></a:r><a14:m><m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><m:r><m:t>x</m:t></m:r></m:oMath></a14:m></a:p></p:txBody></p:sp></mc:Choice><mc:Fallback><p:sp><p:nvSpPr><p:cNvPr id="5" name="T"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr><a:blipFill><a:blip r:embed="rId2"/><a:stretch><a:fillRect/></a:stretch></a:blipFill></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p/></p:txBody></p:sp></mc:Fallback></mc:AlternateContent></p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>"#;
    let mut package =
        litchi_opc::OpcPackage::from_bytes(HANDOUT, litchi_opc::SourceLimits::default()).unwrap();
    package
        .get_part_mut(&litchi_opc::PackURI::new("/ppt/slides/slide2.xml").unwrap())
        .unwrap()
        .set_blob(slide.as_bytes().to_vec());
    let mut bytes = Vec::new();
    package.write_to(std::io::Cursor::new(&mut bytes)).unwrap();
    for file in owners(&bytes) {
        let changed = file
            .set(
                "/slide[2]/equation[1]",
                props! { litchi_ops::Key::wire("latex") => "y" },
            )
            .unwrap();
        let read = reopen(&changed);
        assert_eq!(
            prop(&read, "/slide[2]/equation[1]", "latex").as_deref(),
            Some("y")
        );
        let removed = read.remove("/slide[2]/equation[1]").unwrap();
        let read = reopen(&removed);
        assert!(read.get("/slide[2]/equation[1]").is_err());
        // The shape stays with its text.
        assert!(
            read.query("shape").unwrap().any(|node| node
                .unwrap()
                .view()
                .text()
                .unwrap()
                .as_deref()
                == Some("where "))
        );
    }
}

#[test]
fn capabilities_report_equation_writes() {
    let capabilities = litchi_ops::capabilities::Capabilities::of(FileFormat::Pptx);
    let equation = capabilities
        .elements()
        .find(|element| element.name() == "equation")
        .expect("equation element");
    let latex = equation
        .property(litchi_ops::Key::wire("latex"))
        .expect("latex");
    let native = cfg!(feature = "pptx-math");
    assert_eq!(
        (latex.get(), latex.set(), latex.add()),
        (native, native, native)
    );
    for key in ["x", "y", "width", "height"] {
        let property = equation.property(litchi_ops::Key::wire(key)).expect(key);
        assert_eq!(
            (property.add(), property.set(), property.get()),
            (native, true, true),
            "{key}"
        );
    }
    let size = equation
        .property(litchi_ops::Key::wire("size"))
        .expect("size");
    assert_eq!((size.add(), size.set(), size.get()), (native, false, false));
    let id = equation.property(litchi_ops::Key::wire("id")).expect("id");
    assert!(!id.add() && !id.set() && id.get());
}

#[cfg(feature = "pptx-math")]
#[test]
fn an_equation_is_added_to_a_shapes_text_and_edited_there() {
    for file in owners(HANDOUT) {
        // The subtitle of slide 1 is ordinary text.
        let added = file
            .add(
                "/slide[1]/shape[2]",
                NewNode::wire("equation").prop(litchi_ops::Key::wire("latex"), r"e^{i\pi}"),
            )
            .unwrap();
        assert_eq!(added.path.to_string(), "/slide[1]/equation[1]");
        let read = reopen(&added.file);
        let paths = equation_paths(&read);
        assert!(
            paths[0].starts_with("/slide[1]/shape[2]/equation[1]"),
            "{paths:?}"
        );
        assert!(omml(&read, 1, 1).starts_with("<m:oMath "));
        // Replace it, then remove it: the shape keeps its text.
        let changed = read
            .set(
                "/slide[1]/equation[1]",
                props! { litchi_ops::Key::wire("latex") => "x" },
            )
            .unwrap();
        let read = reopen(&changed);
        assert_eq!(
            prop(&read, "/slide[1]/equation[1]", "latex").as_deref(),
            Some("x")
        );
        let removed = read.remove("/slide[1]/equation[1]").unwrap();
        let read = reopen(&removed);
        assert!(read.get("/slide[1]/equation[1]").is_err());
        assert!(read.get("/slide[1]/shape[2]").is_ok());
    }
}

#[cfg(feature = "equation")]
#[test]
fn an_equation_reads_and_takes_the_place_of_its_text_box() {
    let frame = |file: &File, path: &str| {
        ["id", "x", "y", "width", "height"].map(|key| prop(file, path, key).unwrap_or_default())
    };
    for file in owners(HANDOUT) {
        let added = file
            .add(
                "/slide[1]",
                props_node(&[
                    ("formula", "x^2"),
                    ("x", "1in"),
                    ("y", "2in"),
                    ("width", "3in"),
                    ("height", "1in"),
                ]),
            )
            .unwrap()
            .file;
        let path = "/slide[1]/equation[1]";
        let [id, rest @ ..] = frame(&added, path);
        assert!(id.parse::<u32>().is_ok(), "{id}");
        assert_eq!(rest, ["2.54cm", "5.08cm", "7.62cm", "2.54cm"]);
        let before = added.to_bytes().unwrap();
        // Only height is assigned. Width follows the replacement content.
        let resized = added
            .set(path, props! { litchi_ops::Key::wire("formula") => "y" })
            .unwrap();
        let width = prop(&resized, path, "width").unwrap();
        assert_ne!(width, "7.62cm");
        let moved = added
            .set(
                path,
                props! {
                    litchi_ops::Key::wire("formula") => "y",
                    litchi_ops::Key::wire("x") => "4in",
                    litchi_ops::Key::wire("height") => "2in",
                },
            )
            .unwrap();
        assert_eq!(
            frame(&moved, path),
            [id.as_str(), "10.16cm", "5.08cm", &width, "5.08cm"]
        );
        assert_eq!(prop(&moved, path, "latex").as_deref(), Some("y"));
        // What it reads changes nothing.
        let same = added
            .set(path, props! { litchi_ops::Key::wire("x") => "2.54cm" })
            .unwrap();
        assert_eq!(same.to_bytes().unwrap(), before);
        let error = added
            .set(path, props! { litchi_ops::Key::wire("id") => "9" })
            .unwrap_err();
        assert_eq!(error.code(), Code::UnsupportedProperty);
        assert_eq!(error.property_wire(), Some("id"));
        // A placeholder has no place of its own.
        let error = file
            .set(
                "/slide[2]/equation[1]",
                props! { litchi_ops::Key::wire("y") => "1in" },
            )
            .unwrap_err();
        assert_eq!(error.code(), Code::UnsupportedProperty);
        assert_eq!(error.property_wire(), Some("y"));
    }
}

#[cfg(feature = "equation")]
#[test]
fn an_equation_enters_and_leaves_a_group_with_its_picture() {
    for file in owners(HANDOUT) {
        let mut deck = file
            .add(
                "/slide[1]",
                props_node(&[("latex", "x^2"), ("x", "1in"), ("y", "2in")]),
            )
            .unwrap()
            .file;
        deck = deck
            .add("/slide[1]", props_node(&[("latex", "y"), ("x", "5in")]))
            .unwrap()
            .file;
        let before = deck.to_bytes().unwrap();
        let grouped = deck
            .add(
                "/slide[1]",
                NewNode::wire("group")
                    .prop(litchi_ops::Key::wire("shapes"), "1,2")
                    .prop(litchi_ops::Key::wire("name"), "Both"),
            )
            .unwrap()
            .file;
        assert_eq!(
            prop(&grouped, "/slide[1]/equation[2]", "x").as_deref(),
            Some("12.7cm")
        );
        assert_eq!(
            &equation_paths(&grouped)[..2],
            [
                "/slide[1]/group[1]/shape[1]/equation[1]",
                "/slide[1]/group[1]/shape[2]/equation[1]"
            ]
        );
        let matches: Vec<_> = grouped
            .query("group > shape:has(equation)")
            .unwrap()
            .map(|n| n.unwrap().view().path().to_string())
            .collect();
        assert_eq!(
            matches,
            ["/slide[1]/group[1]/shape[1]", "/slide[1]/group[1]/shape[2]"]
        );
        let back = grouped
            .set(
                "/slide[1]/group[1]",
                props! { litchi_ops::Key::wire("ungroup") => "true" },
            )
            .unwrap();
        assert_eq!(back.to_bytes().unwrap(), before);
    }
}

/// `add` or `set` of properties under `path`.
#[cfg(feature = "equation")]
fn step(
    command: &'static str,
    path: &'static str,
    props: &[(&'static str, &'static str)],
) -> BatchItem<'static> {
    let mut item = BatchItem::new(command);
    if command == "add" {
        item.parent = Some(path.into());
        item.kind = Some("equation".into());
    } else {
        item.path = Some(path.into());
    }
    item.props = Some(litchi_ops::Props::from_wire(props.iter().copied()));
    item
}

/// The key that `item` is refused for is the only one that a warning skips:
/// alone, in an atomic batch and in a best-effort batch.
#[cfg(feature = "equation")]
fn skips(file: &File, item: &BatchItem<'static>, key: &str) -> File {
    let error = file.apply(item).unwrap_err();
    assert_eq!(error.code(), Code::UnsupportedProperty, "{key}: {error}");
    assert_eq!(error.property_wire(), Some(key), "{error}");
    let warn = Options::new().unsupported(Unsupported::Warn);
    let single = file.apply_with(item, &warn).unwrap();
    let [warning] = &*single.value().warnings else {
        panic!("{key}: one skipped property");
    };
    assert_eq!(warning.property_wire(), Some(key));
    let bytes = single.file().to_bytes().unwrap();
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let items = std::slice::from_ref(item);
        let batch = file.batch_with(items, &warn.mode(mode)).unwrap();
        assert!(matches!(&batch.value()[0], ItemResult::Applied(done)
            if done.warnings.len() == 1 && done.warnings[0].property_wire() == Some(key)));
        assert_eq!(batch.file().to_bytes().unwrap(), bytes, "{key}");
    }
    single.file().clone()
}

#[cfg(feature = "equation")]
#[test]
fn a_place_that_an_equation_cannot_take_is_refused_by_its_typed_name() {
    for file in owners(HANDOUT) {
        // An equation in the text of a shape has no place of its own.
        for key in ["Width", "height", "X", "y", "Size"] {
            let value = if key == "Size" { "20" } else { "2in" };
            let add = step("add", "/slide[1]/shape[2]", &[(key, value), ("latex", "z")]);
            let added = skips(&file, &add, key);
            assert_eq!(
                prop(&added, "/slide[1]/equation[1]", "latex").as_deref(),
                Some("z")
            );
        }
        // Nor has one in a placeholder that takes its place from the layout.
        let set = step(
            "set",
            "/slide[2]/equation[1]",
            &[("Width", "2in"), ("latex", "z")],
        );
        let changed = skips(&file, &set, "Width");
        assert_eq!(
            prop(&changed, "/slide[2]/equation[1]", "latex").as_deref(),
            Some("z")
        );
        // A bad value keeps its code and names the key as it was typed.
        for item in [
            step("set", "/slide[2]/equation[1]", &[("Width", "wide")]),
            step("add", "/slide[1]", &[("latex", "x"), ("Width", "wide")]),
        ] {
            let error = file.apply(&item).unwrap_err();
            assert_eq!(error.code(), Code::InvalidValue);
            assert_eq!(error.property_wire(), Some("Width"));
        }
    }
}

/// A deck with three equations as text boxes on slide 1.
#[cfg(feature = "equation")]
fn three() -> File {
    let mut file = litchi_ops::open_bytes(HANDOUT.to_vec()).unwrap();
    for (latex, x) in [("a", "1in"), ("b", "2in"), ("c", "3in")] {
        file = file
            .add("/slide[1]", props_node(&[("latex", latex), ("x", x)]))
            .unwrap()
            .file;
    }
    file
}

#[cfg(feature = "equation")]
fn edit_slide(file: &File, edit: impl FnOnce(&str) -> String) -> Vec<u8> {
    let bytes = file.to_bytes().unwrap();
    let mut package = litchi_opc::OpcPackage::from_bytes(&bytes, Default::default()).unwrap();
    let part = package
        .get_part_mut(&litchi_opc::PackURI::new("/ppt/slides/slide1.xml").unwrap())
        .unwrap();
    let xml = edit(std::str::from_utf8(part.blob()).unwrap());
    part.set_blob(xml.into_bytes());
    let mut bytes = Vec::new();
    package.write_to(std::io::Cursor::new(&mut bytes)).unwrap();
    bytes
}

#[cfg(feature = "equation")]
#[test]
fn an_equation_with_an_unknown_drawing_leaves_the_others_their_place() {
    let deck = three();
    let id = prop(&deck, "/slide[1]/equation[1]", "id").unwrap();
    // The first of the two branches of the text box has another ID.
    let bytes = edit_slide(&deck, |xml| {
        let old = format!(r#"<p:cNvPr id="{id}""#);
        assert!(xml.contains(&old));
        xml.replacen(&old, r#"<p:cNvPr id="999""#, 1)
    });
    for file in owners(&bytes) {
        let place = ["1", "2", "3"].map(|n| prop(&file, &format!("/slide[1]/equation[{n}]"), "x"));
        assert_eq!(
            place.each_ref().map(Option::as_deref),
            [None, Some("5.08cm"), Some("7.62cm")]
        );
        let moved = file.apply(step("set", "/slide[1]/equation[2]", &[("x", "5in")]));
        let moved = moved.unwrap();
        assert_eq!(
            prop(moved.file(), "/slide[1]/equation[2]", "x").as_deref(),
            Some("12.7cm")
        );
    }
}

#[cfg(feature = "equation")]
#[test]
fn an_equation_whose_drawing_shares_its_id_is_not_placed() {
    let deck = three();
    let [first, second] =
        ["1", "2"].map(|n| prop(&deck, &format!("/slide[1]/equation[{n}]"), "id").unwrap());
    let bytes = edit_slide(&deck, |xml| {
        xml.replace(
            &format!(r#"<p:cNvPr id="{second}""#),
            &format!(r#"<p:cNvPr id="{first}""#),
        )
    });
    for file in owners(&bytes) {
        let item = step("set", "/slide[1]/equation[2]", &[("x", "5in")]);
        let error = file.apply(&item).unwrap_err();
        let error = std::error::Error::source(&error).unwrap().to_string();
        assert!(error.contains("place_drawing"), "{error}");
        assert!(!error.contains("group"), "{error}");
        assert_eq!(file.to_bytes().unwrap(), bytes);
    }
}

#[cfg(feature = "equation")]
fn props_node(props: &[(&'static str, &'static str)]) -> NewNode<'static> {
    props
        .iter()
        .fold(NewNode::wire("equation"), |node, &(key, value)| {
            node.prop(litchi_ops::Key::wire(key), value)
        })
}

#[cfg(feature = "pptx-math")]
#[test]
fn removing_math_keeps_an_existing_empty_shape() {
    let slide = "/slide[1]";
    let shape = "/slide[1]/shape[1]";
    for text in [None, Some(""), Some("   ")] {
        let file = litchi_ops::create(FileFormat::Pptx)
            .unwrap()
            .add(
                "/",
                NewNode::wire("slide").prop(litchi_ops::Key::wire("layout"), "Blank"),
            )
            .unwrap()
            .file;
        let mut logo = NewNode::wire("shape")
            .prop(litchi_ops::Key::wire("name"), "Logo")
            .prop(litchi_ops::Key::wire("geometry"), "ellipse")
            .prop(litchi_ops::Key::wire("fill"), "ABC123")
            .prop(litchi_ops::Key::wire("width"), "5cm")
            .prop(litchi_ops::Key::wire("height"), "5cm");
        if let Some(text) = text {
            logo = logo.prop(litchi_ops::Key::wire("text"), text);
        }
        let original = file.add(slide, logo).unwrap().file;
        let added = original
            .add(
                shape,
                NewNode::wire("equation").prop(litchi_ops::Key::wire("latex"), "x"),
            )
            .unwrap()
            .file;
        for path in ["/slide[1]/equation[1]", "/slide[1]/shape[1]/equation[1]"] {
            let removed = reopen(&reopen(&added).remove(path).unwrap());
            assert!(removed.get(shape).is_ok(), "{path} {text:?}");
            for key in ["name", "id", "geometry", "fill", "width"] {
                assert_eq!(
                    prop(&removed, shape, key),
                    prop(&original, shape, key),
                    "{key}"
                );
            }
            assert!(equation_paths(&removed).is_empty());
        }
    }
}

#[cfg(feature = "pptx-math")]
#[test]
fn explicit_extents_override_resizing_when_the_equation_changes() {
    let original = owners(HANDOUT)[0]
        .add(
            "/slide[1]",
            NewNode::wire("equation").prop(litchi_ops::Key::wire("latex"), "x"),
        )
        .unwrap()
        .file;
    let path = "/slide[1]/equation[1]";
    for key in ["width", "height"] {
        let length = prop(&original, path, key).unwrap();
        let source = ("formula", r"\frac{a+b+c+d}{n}");
        let extent = (key, length.as_str());
        for fields in [[extent, source], [source, extent]] {
            let changed = original
                .set(path, litchi_ops::Props::from_wire(fields))
                .unwrap();
            assert_eq!(prop(&changed, path, key).as_deref(), Some(length.as_str()));
            assert_ne!(prop(&changed, path, "latex").as_deref(), Some("x"));
        }
    }
}

#[cfg(feature = "pptx-math")]
#[test]
fn unspecified_axes_keep_the_replacement_geometry() {
    let path = "/slide[1]/equation[1]";
    let original = owners(HANDOUT)[0]
        .add(
            "/slide[1]",
            NewNode::wire("equation")
                .prop(litchi_ops::Key::wire("latex"), "x")
                .prop(litchi_ops::Key::wire("size"), "26pt"),
        )
        .unwrap()
        .file;
    for source in [
        ("latex", r"\frac{a+b+c+d}{n}"),
        ("formula", r"\frac{a+b+c+d}{n}"),
        ("omml", "<m:oMath><m:r><m:t>abcd</m:t></m:r></m:oMath>"),
    ] {
        let resized = original
            .set(path, litchi_ops::Props::from_wire([source]))
            .unwrap();
        for key in ["width", "height", "x", "y"] {
            let axis = (key, "6cm");
            let expected = resized
                .set(path, litchi_ops::Props::from_wire([axis]))
                .unwrap();
            for fields in [[source, axis], [axis, source]] {
                let together = original
                    .set(path, litchi_ops::Props::from_wire(fields))
                    .unwrap();
                for name in ["width", "height", "x", "y"] {
                    assert_eq!(
                        prop(&together, path, name),
                        prop(&expected, path, name),
                        "{fields:?} {name}"
                    );
                }
            }
        }
    }
}

#[cfg(feature = "equation")]
fn inline_math_slide() -> File {
    litchi_ops::create(FileFormat::Pptx)
        .unwrap()
        .add(
            "/",
            NewNode::wire("slide").prop(litchi_ops::Key::wire("layout"), "Blank"),
        )
        .unwrap()
        .file
        .add(
            "/slide[1]",
            NewNode::wire("shape")
                .prop(litchi_ops::Key::wire("text"), "item ")
                .prop(litchi_ops::Key::wire("width"), "4cm")
                .prop(litchi_ops::Key::wire("height"), "2cm"),
        )
        .unwrap()
        .file
        .add("/slide[1]/shape[1]", props_node(&[("latex", "x")]))
        .unwrap()
        .file
}

#[cfg(feature = "equation")]
#[test]
fn inline_math_dump_warns_about_a_fallback_larger_than_a_slide_string() {
    let bytes = edit_slide(&inline_math_slide(), |xml| {
        let chunk = "x".repeat(1024 * 1024);
        xml.replace("item ", &[chunk.as_str(); 5].join("</a:t></a:r><a:r><a:t>"))
    });
    let dump = litchi_ops::open_bytes(bytes).unwrap().dump().unwrap();
    assert!(
        dump.warnings()
            .iter()
            .any(|w| w.message().contains("text") && w.message().contains("limit"))
    );
    litchi_ops::create(FileFormat::Pptx)
        .unwrap()
        .batch(dump.into_items(), BatchMode::Atomic)
        .unwrap();
}

#[cfg(feature = "equation")]
#[test]
fn inline_math_dump_keeps_the_text_box_in_one_edit_on_a_crowded_slide() {
    use std::fmt::Write as _;
    let bytes = edit_slide(&inline_math_slide(), |xml| {
        let block = &xml[xml.find("<mc:AlternateContent").unwrap()
            ..xml.find("</mc:AlternateContent>").unwrap() + "</mc:AlternateContent>".len()];
        let mut copies = String::new();
        for i in 2..1202 {
            write!(
                copies,
                "{}",
                block.replace(" id=\"2\"", &format!(" id=\"{i}\""))
            )
            .unwrap();
        }
        xml.replace(block, &copies)
    });
    let dump = litchi_ops::open_bytes(bytes).unwrap().dump().unwrap();
    let mut shapes = dump
        .items()
        .iter()
        .filter(|item| item.kind.as_deref() == Some("shape"));
    assert_eq!(shapes.clone().count(), 1200);
    assert!(shapes.all(|item| {
        item.props
            .as_ref()
            .unwrap()
            .get(litchi_ops::Key::wire("text"))
            .is_some()
    }));
}

#[cfg(feature = "equation")]
#[test]
fn a_shared_fallback_that_prevents_placement_still_takes_new_math() {
    let label = r#"<p:sp><p:nvSpPr><p:cNvPr id="42" name="Label"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:p><a:r><a:t>Keep me</a:t></a:r></a:p></p:txBody></p:sp>"#;
    let bytes = edit_slide(&inline_math_slide(), |xml| {
        xml.replace("</mc:Choice>", &format!("{label}</mc:Choice>"))
            .replace("</mc:Fallback>", &format!("{label}</mc:Fallback>"))
    });
    let path = "/slide[1]/equation[1]";
    for file in owners(&bytes) {
        for axis in ["X", "Y", "Width", "Height"] {
            let place = (axis, "7cm");
            let math = ("formula", "q");
            for fields in [[math, place], [place, math]] {
                let changed = skips(&file, &step("set", path, &fields), axis);
                assert_eq!(prop(&changed, path, "latex").as_deref(), Some("q"));
                assert_eq!(
                    prop(&changed, path, &axis.to_ascii_lowercase()),
                    prop(&file, path, &axis.to_ascii_lowercase())
                );
            }
        }
    }
}
