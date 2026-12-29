//! Wire-order errors when a pending edit fails only at publication.
use super::{ItemResult, item, open, prop, run};
use litchi_ops::{BatchItem, BatchMode, Code, File, Key, Props};

fn deck() -> Vec<u8> {
    let mut builder = litchi_pptx::builder::Builder::new().unwrap();
    let slides = builder.presentation().unwrap();
    slides.add_slide().unwrap();
    let slide = slides.add_slide().unwrap();
    for text in ["one", "two", "three"] {
        slide.add_text_box(text, 0, 0, 914400, 914400);
    }
    slide.add_rectangle(0, 0, 914400, 914400, None);
    builder.build().unwrap().to_bytes().unwrap()
}

fn remove(path: &'static str) -> BatchItem<'static> {
    let mut cmd = BatchItem::new("remove");
    cmd.path = Some(path.into());
    cmd
}

fn first_error(file: &File, commands: &[BatchItem<'_>], index: usize) -> litchi_ops::Error {
    let before = file.to_bytes().unwrap();
    let mut current = file.clone();
    for command in &commands[..index] {
        current = current.apply(command).unwrap().file().clone();
    }
    let single = current.apply(&commands[index]).unwrap_err();
    let batch = file.batch(commands, BatchMode::Atomic).unwrap_err();
    assert_eq!(batch.item(), Some(index), "{batch}");
    assert_eq!(batch.code(), single.code());
    assert_eq!(batch.message(), single.message());
    assert_eq!(batch.property_wire(), single.property_wire());
    assert_eq!(file.to_bytes().unwrap(), before);
    batch
}

#[test]
fn mixed_fill_and_bold_on_a_bodyless_shape_cannot_hide_a_commit_failure() {
    let file = open(&deck(), false);
    let fill = item(
        "/slide[2]/shape[4]".into(),
        Props::new().with(Key::wire("fill"), "#112233"),
    );
    let painted = file.batch([fill], BatchMode::Atomic).unwrap();
    assert!(painted.diagnostics().changed());
    let bold = item(
        "/slide[1]/shape[1]".into(),
        Props::new().with(Key::wire("bold"), true),
    );
    let mixed = item(
        "/slide[1]/shape[4]".into(),
        Props::new()
            .with(Key::wire("fill"), "#112233")
            .with(Key::wire("bold"), true),
    );
    let error = first_error(&file, &[remove("/slide[1]"), bold, mixed], 1);
    assert_eq!(error.code(), Code::UnsupportedCapability);
    assert!(
        error
            .message()
            .contains("combined slide and formatting changes")
    );
}

#[test]
fn paragraph_and_run_publication_precede_a_later_fill_staging_error() {
    // The fill alone needs no text body, but the final shape lacks spPr.
    let mut package = litchi_opc::OpcPackage::from_bytes(&deck(), Default::default()).unwrap();
    let slide = package
        .get_part_mut(&litchi_opc::PackURI::new("/ppt/slides/slide2.xml").unwrap())
        .unwrap();
    let mut xml = std::str::from_utf8(slide.blob()).unwrap().to_owned();
    let start = xml.rfind("<p:spPr>").unwrap();
    let end = xml.rfind("</p:spPr>").unwrap() + "</p:spPr>".len();
    xml.replace_range(start..end, "");
    slide.set_blob(xml.into_bytes());
    let mut bytes = Vec::new();
    package.write_to(std::io::Cursor::new(&mut bytes)).unwrap();
    let file = open(&bytes, false);
    // The second item changes text. The third reapplies a value, so its
    // wire index is absent from the slice sent to the native editor.
    let text = item(
        "/slide[1]/shape[2]".into(),
        Props::new().with(Key::wire("text"), "changed"),
    );
    let same = item(
        "/slide[1]/shape[3]".into(),
        Props::new().with(
            Key::wire("width"),
            prop(&file, "/slide[2]/shape[3]", "width").unwrap(),
        ),
    );
    let fill = item(
        "/slide[1]/shape[4]".into(),
        Props::new().with(Key::wire("fill"), "#112233"),
    );
    for edit in [
        item(
            "/slide[1]/shape[1]/paragraph[1]".into(),
            Props::new().with(Key::wire("level"), "2"),
        ),
        item(run(1), Props::new().with(Key::wire("lang"), "de-DE")),
    ] {
        let error = first_error(
            &file,
            &[
                remove("/slide[1]"),
                text.clone(),
                same.clone(),
                edit,
                fill.clone(),
            ],
            3,
        );
        assert_eq!(error.code(), Code::UnsupportedCapability);
    }
    // If that same prefix commits, keep the real staging failure.
    let error = first_error(&file, &[remove("/slide[1]"), text, same, fill], 3);
    assert_eq!(error.code(), Code::UnsupportedType);
}

#[test]
fn failing_add_group_keeps_the_first_refusal() {
    let file = open(&deck(), false);
    let add = |width: &'static str| {
        let mut cmd = BatchItem::new("add");
        cmd.parent = Some("/slide[2]".into());
        cmd.kind = Some("shape".into());
        cmd.props = Some(
            Props::new()
                .with(Key::wire("width"), width)
                .with(Key::wire("height"), "24pt"),
        );
        cmd
    };
    first_error(&file, &[add("20pt"), add("0pt"), add("invalid")], 1);
}

#[test]
fn failing_remove_group_keeps_the_first_missing_ordinal() {
    let file = open(&deck(), false);
    first_error(
        &file,
        &[
            remove("/slide[2]/shape[1]"),
            remove("/slide[2]/shape[4]"),
            remove("/slide[2]/shape[99]"),
        ],
        1,
    );
}

#[test]
fn removing_a_connector_after_its_target_preserves_the_detachment_warning() {
    let bytes = include_bytes!("../../../../test-data/ooxml/pptx/connectorConnection.pptx");
    for eager in [false, true] {
        let file = open(bytes, eager);
        let shape = remove("/slide[1]/shape[1]");
        let connector = remove("/slide[1]/connector[1]");
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let removed = file
                .batch([shape.clone(), connector.clone()], mode)
                .unwrap();
            let [ItemResult::Applied(first), ItemResult::Applied(last)] = removed.value() else {
                panic!("both removals must succeed");
            };
            assert_eq!(first.warnings.len(), 1);
            assert_eq!(first.warnings[0].item(), Some(0));
            assert!(first.warnings[0].message().contains("Elbow 6"));
            assert!(last.warnings.is_empty());
            let reverse = file
                .batch([connector.clone(), shape.clone()], mode)
                .unwrap();
            assert!(
                reverse
                    .value()
                    .iter()
                    .all(|r| matches!(r, ItemResult::Applied(a) if a.warnings.is_empty()))
            );
        }
    }
}

#[test]
fn a_later_removal_cannot_erase_an_earlier_refusal() {
    // Publish a pending formatting run before removing its target.
    let file = open(&deck(), false);
    let bold = item(
        "/slide[1]/shape[1]".into(),
        Props::new().with(Key::wire("bold"), true),
    );
    first_error(
        &file,
        &[remove("/slide[1]"), bold, remove("/slide[1]/shape[1]")],
        1,
    );
}

#[test]
fn a_shorter_replacement_does_not_mask_an_earlier_snapshot_limit() {
    use litchi_ops::{EditOptions, transaction::SemanticLimits};
    let mut builder = litchi_pptx::builder::Builder::new().unwrap();
    let slide = builder.presentation().unwrap().add_slide().unwrap();
    for size in [1, 1, 4096, 1, 1] {
        slide.add_text_box(&"x".repeat(size), 0, 0, 914400, 914400);
    }
    let file = open(&builder.build().unwrap().to_bytes().unwrap(), false);
    let edits: Vec<_> = [2, 2048, 1, 2, 8192]
        .into_iter()
        .enumerate()
        .map(|(i, n)| {
            item(
                format!("/slide[1]/shape[{}]", i + 1),
                Props::new().with(Key::wire("text"), "y".repeat(n)),
            )
        })
        .collect();
    let size = file
        .batch(&edits[..2], BatchMode::Atomic)
        .unwrap()
        .diagnostics()
        .snapshot_bytes();
    let limits = SemanticLimits::builder()
        .max_snapshot_bytes(size - 1)
        .unwrap()
        .build()
        .unwrap();
    let options = EditOptions::new().semantic_limits(limits);
    let check = |len| file.batch_with_options(&edits[..len], BatchMode::Atomic, options);
    check(1).unwrap();
    let expected = check(2).unwrap_err();
    assert_eq!(expected.item(), Some(1));
    let failure = check(edits.len()).unwrap_err();
    assert_eq!(failure.code(), Code::LimitExceeded);
    assert_eq!(failure.item(), expected.item());
}

#[test]
fn early_refusals_do_not_collect_the_rest_of_the_stream() {
    use std::cell::Cell;
    let file = open(&deck(), false);
    let mut invalid_add = BatchItem::new("add");
    invalid_add.parent = Some("/slide[2]".into());
    invalid_add.kind = Some("shape".into());
    invalid_add.props = Some(
        Props::new()
            .with(Key::wire("width"), "0pt")
            .with(Key::wire("height"), "1pt"),
    );
    for command in [invalid_add, remove("/slide[2]/shape[5]")] {
        let seen = Cell::new(0);
        let commands = std::iter::repeat_n(command, 4000).inspect(|_| seen.set(seen.get() + 1));
        let error = file.batch(commands, BatchMode::Atomic).unwrap_err();
        assert_eq!(error.item(), Some(0));
        // The iterator peeks at the next verb to recognize a group.
        assert!(
            seen.get() <= 2,
            "consumed {} commands for {error}",
            seen.get()
        );
    }
    let seen = Cell::new(0);
    let commands = std::iter::once(remove("/slide[1]"))
        .chain((1..=4000).map(|n| {
            item(
                format!("/slide[1]/shape[{n}]"),
                Props::new().with(Key::wire("fill"), "#112233"),
            )
        }))
        .inspect(|_| seen.set(seen.get() + 1));
    let error = file.batch(commands, BatchMode::Atomic).unwrap_err();
    assert_eq!(error.item(), Some(1));
    assert!(
        seen.get() <= 3,
        "consumed {} commands for {error}",
        seen.get()
    );
}
