//! Whole-text replacement on the text bodies real presentations carry:
//! several formatting runs, empty bodies, shapes without a `ClientTextbox`
//! and replacements a `TextBytesAtom` cannot hold.

use litchi_ppt::Package;
use litchi_ppt::package::edit::{Position, Target};
use litchi_ppt::slide_order;
use litchi_ppt::text_edit::TextRuns;
use litchi_ppt::writer::{Builder, Paragraph, TextRun};

fn encode(mut writer: Builder) -> Vec<u8> {
    let mut output = std::io::Cursor::new(Vec::new());
    litchi_ppt::raw::encode(&mut writer, &mut output).unwrap();
    output.into_inner()
}

fn texts(package: &Package) -> Vec<String> {
    let presentation = package.presentation().unwrap();
    let slide = presentation.slide_at(0).unwrap().unwrap();
    slide
        .shapes()
        .unwrap()
        .iter()
        .map(|shape| shape.text().unwrap())
        .collect()
}

fn runs(package: &Package, shape: usize) -> TextRuns {
    let presentation = package.presentation().unwrap();
    let slide = presentation.slide_at(0).unwrap().unwrap();
    let id = slide.shapes().unwrap()[shape].id();
    slide.shape_text_runs(id).unwrap().expect("text body")
}

fn target(shape: usize) -> Target {
    Target::new(Position::new(0), Position::new(shape))
}

/// Replaces shape `shape` of slide 1, then checks the readback, every other
/// shape's text, a fresh reopen and the exact inverse.
fn replace(source_bytes: &[u8], shape: usize, text: &str) -> Package {
    let source = Package::from_bytes(source_bytes).unwrap();
    let mut expected = texts(&source);
    let mut edit = source.edit().unwrap();
    if let Err(error) = edit.set_shape_text(target(shape), text) {
        let mut chain = error.to_string();
        let mut source = std::error::Error::source(&error);
        while let Some(current) = source {
            chain.push_str(" <- ");
            chain.push_str(&current.to_string());
            source = current.source();
        }
        panic!("{chain}");
    }
    let commit = edit.commit().unwrap();
    expected[shape] = text.to_owned();
    let published = Package::from_bytes(&commit.package().to_bytes().unwrap()).unwrap();
    assert_eq!(texts(&published), expected);
    let restored = commit
        .package()
        .apply(&commit.patch().inverse())
        .unwrap()
        .into_package();
    assert_eq!(restored.to_bytes().unwrap(), source_bytes);
    published
}

fn two_paragraph_deck() -> Vec<u8> {
    let mut writer = Builder::new();
    let slide = writer.add_slide().unwrap();
    writer
        .add_rich_textbox(
            slide,
            10,
            10,
            400,
            80,
            vec![
                Paragraph::with_runs(vec![
                    TextRun::new("Bold start").bold(),
                    TextRun::new(" and plain rest"),
                ]),
                Paragraph::new("A second paragraph"),
            ],
        )
        .unwrap();
    encode(writer)
}

/// `(start, length, bold)` of every run.
fn run_layout(body: &TextRuns) -> Vec<(usize, usize, bool)> {
    body.runs()
        .iter()
        .map(|run| {
            (
                run.start,
                run.length,
                run.format.font_style().is_some_and(|style| style.bold()),
            )
        })
        .collect()
}

#[test]
fn a_whole_replacement_takes_the_first_run_formatting() {
    let source = two_paragraph_deck();
    assert!(runs(&Package::from_bytes(&source).unwrap(), 0).runs().len() > 1);
    let published = replace(&source, 0, "LitchiMarker");
    let after = runs(&published, 0);
    // The replacement takes the bold first run; the paragraph mark keeps the
    // last run's formatting.
    let layout = run_layout(&after);
    assert_eq!(layout.first(), Some(&(0, "LitchiMarker".len(), true)));
    assert_eq!(
        layout.iter().map(|(_, length, _)| length).sum::<usize>(),
        "LitchiMarker".len() + 1
    );
}

#[test]
fn a_partial_replacement_keeps_every_run_beside_it() {
    let source = two_paragraph_deck();
    let before = run_layout(&runs(&Package::from_bytes(&source).unwrap(), 0));
    let published = replace(&source, 0, "Bold start and other words\rA second paragraph");
    let after = run_layout(&runs(&published, 0));
    // The bold run is unchanged and every later run moves by the length
    // difference.
    assert_eq!(after.len(), before.len());
    assert_eq!(after[0], before[0]);
    let delta = " and other words".len() - " and plain rest".len();
    for (after, before) in after.iter().zip(&before).skip(1) {
        assert_eq!(after.2, before.2);
    }
    assert_eq!(after[1].1, before[1].1 + delta);
}

#[test]
fn a_rectangle_without_a_text_body_gains_a_client_textbox() {
    let mut writer = Builder::new();
    let slide = writer.add_slide().unwrap();
    writer.add_rectangle(slide, 10, 10, 200, 100).unwrap();
    writer
        .add_textbox(slide, 10, 200, 200, 40, "Untouched")
        .unwrap();
    let source = encode(writer);
    assert_eq!(texts(&Package::from_bytes(&source).unwrap())[0], "");

    let published = replace(&source, 0, "LitchiMarker");
    let after = runs(&published, 0);
    assert_eq!(after.text(), "LitchiMarker");
    assert_eq!(after.runs().len(), 1);
    // An empty replacement leaves a shape without text unchanged.
    let package = Package::from_bytes(&source).unwrap();
    let mut edit = package.edit().unwrap();
    edit.set_shape_text(target(0), "").unwrap();
    assert!(!edit.commit().unwrap().diagnostics().changed());
}

#[test]
fn a_line_label_keeps_its_endpoints_and_shape_type() {
    let mut writer = Builder::new();
    let slide = writer.add_slide().unwrap();
    writer.add_line(slide, 10, 10, 200, 100).unwrap();
    let bytes = encode(writer);
    let source = Package::from_bytes(&bytes).unwrap();
    let endpoints = |package: &Package| {
        let p = package.presentation().unwrap();
        p.slides().unwrap()[0].shapes().unwrap()[0]
            .as_line()
            .unwrap()
            .endpoints()
    };
    let edited = replace(&bytes, 0, "Line label");
    assert_eq!(endpoints(&source), endpoints(&edited));
    assert_eq!(runs(&edited, 0).text(), "Line label");
}

#[test]
fn empty_placeholders_gain_their_native_text_header_and_complete_style() {
    use litchi_ppt::writer::{ShapeOptions, ShapeProperties};
    use litchi_ppt::{PlaceholderKind, TextType};
    for (kind, text_type) in [
        (PlaceholderKind::Title, TextType::Title),
        (PlaceholderKind::CenterTitle, TextType::CenterTitle),
        (PlaceholderKind::Body, TextType::Body),
        (PlaceholderKind::SubTitle, TextType::CenterBody),
    ] {
        let mut builder = Builder::new();
        let slide = builder.add_slide().unwrap();
        builder
            .add_shape_with(
                slide,
                ShapeProperties::default(),
                ShapeOptions::new().placeholder(kind),
            )
            .unwrap();
        let edited = replace(&encode(builder), 0, "日本😀");
        let p = edited.presentation().unwrap();
        let slide = p.slide_at(0).unwrap().unwrap();
        let d = slide.officeart_drawing().unwrap().unwrap();
        let textbox = d.shapes()[0].textbox().unwrap().data();
        assert_eq!(&textbox[8..12], &text_type.value().to_le_bytes());
        assert_eq!(runs(&edited, 0).runs()[0].length, 5);
    }
}

#[test]
fn a_shorter_linked_shape_keeps_the_surviving_utf16_range_and_records_its_repair() {
    use litchi_ppt::{TextRange, leniency::Defect, writer::Hyperlink};
    let mut builder = Builder::new();
    let slide = builder.add_slide().unwrap();
    builder
        .add_textbox(slide, 10, 10, 200, 100, "ax long link label")
        .unwrap();
    let link = builder.add_hyperlink(Hyperlink::url("https://example.org"));
    builder
        .set_last_shape_text_hyperlink(slide, TextRange::new(1, 12).unwrap(), link)
        .unwrap();
    let source = Package::from_bytes(&encode(builder)).unwrap();
    let mut edit = source.edit().unwrap();
    edit.set_shape_text(target(0), "ax😀y").unwrap();
    let edited = edit.commit().unwrap().into_package();
    let p = edited.presentation().unwrap();
    let repair = p
        .tolerance_report()
        .defects()
        .iter()
        .find(|entry| entry.defect == Defect::EditedTextRange)
        .unwrap();
    assert_eq!(
        repair.context,
        u32::from(litchi_ppt::RecordType::TextInteractiveInfoAtom as u16)
    );
    assert_eq!(
        repair.location.shape_id,
        Some(p.slides().unwrap()[0].shapes().unwrap()[0].id())
    );
    let reopened = Package::from_bytes(&edited.to_bytes().unwrap()).unwrap();
    let runs = runs(&reopened, 0);
    assert_eq!((runs.links()[0].start, runs.links()[0].end), (1, 5));
}

#[test]
fn a_link_strictly_inside_replaced_text_is_removed_even_at_equal_length() {
    use litchi_ppt::{TextRange, leniency::Defect, writer::Hyperlink};
    let original = "Visit example.com today";
    let mut builder = Builder::new();
    let slide = builder.add_slide().unwrap();
    builder
        .add_textbox(slide, 10, 10, 200, 100, original)
        .unwrap();
    let id = builder.add_hyperlink(Hyperlink::url("https://example.com"));
    builder
        .set_last_shape_text_hyperlink(slide, TextRange::new(6, 17).unwrap(), id)
        .unwrap();
    let source = Package::from_bytes(&encode(builder)).unwrap();
    for replacement in ["Call 555 1234 tomorrow", "Call 555 12345 tomorrow"] {
        let mut edit = source.edit().unwrap();
        edit.set_shape_text(target(0), replacement).unwrap();
        let edited = edit.commit().unwrap().into_package();
        let presentation = edited.presentation().unwrap();
        assert!(
            presentation
                .tolerance_report()
                .defects()
                .iter()
                .any(|d| d.defect == Defect::RemovedReplacedTextInteraction
                    && d.context
                        == u32::from(litchi_ppt::RecordType::TextInteractiveInfoAtom as u16)
                    && d.location.shape_id
                        == Some(presentation.slides().unwrap()[0].shapes().unwrap()[0].id()))
        );
        let reopened = Package::from_bytes(&edited.to_bytes().unwrap()).unwrap();
        let body = runs(&reopened, 0);
        assert_eq!(body.text(), replacement);
        assert!(body.links().is_empty());
        assert_eq!(
            reopened
                .presentation()
                .unwrap()
                .hyperlinks()
                .unwrap()
                .hyperlinks
                .len(),
            1
        );
    }
}

#[test]
fn an_empty_hyperlink_range_removes_just_its_paired_action() {
    use litchi_ppt::{TextRange, leniency::Defect, writer::Hyperlink};
    let mut builder = Builder::new();
    let slide = builder.add_slide().unwrap();
    builder
        .add_textbox(slide, 10, 10, 200, 100, "one other link")
        .unwrap();
    let id = builder.add_hyperlink(Hyperlink::url("https://example.org"));
    builder
        .set_last_shape_text_hyperlink(slide, TextRange::new(10, 14).unwrap(), id)
        .unwrap();
    let source = Package::from_bytes(&encode(builder)).unwrap();
    let mut edit = source.edit().unwrap();
    edit.set_shape_text(target(0), "two").unwrap();
    let pkg = edit.commit().unwrap().into_package();
    assert!(
        pkg.presentation()
            .unwrap()
            .tolerance_report()
            .defects()
            .iter()
            .any(|d| d.defect == Defect::RemovedEmptyTextInteraction)
    );
    let reopened = Package::from_bytes(&pkg.to_bytes().unwrap()).unwrap();
    assert_eq!(runs(&reopened, 0).text(), "two");
    assert!(runs(&reopened, 0).links().is_empty());
    assert_eq!(
        reopened
            .presentation()
            .unwrap()
            .hyperlinks()
            .unwrap()
            .hyperlinks
            .len(),
        1
    );
}

#[test]
fn an_empty_text_body_gains_a_text_atom() {
    let mut writer = Builder::new();
    let slide = writer.add_slide().unwrap();
    writer.add_textbox(slide, 10, 10, 200, 40, "").unwrap();
    let source = encode(writer);
    assert_eq!(texts(&Package::from_bytes(&source).unwrap())[0], "");
    let published = replace(&source, 0, "LitchiMarker");
    assert_eq!(runs(&published, 0).text(), "LitchiMarker");
}

#[test]
fn a_bytes_atom_is_rewritten_as_chars_for_text_it_cannot_hold() {
    let mut writer = Builder::new();
    let slide = writer.add_slide().unwrap();
    writer
        .add_textbox(slide, 10, 10, 200, 40, "Plain Latin text")
        .unwrap();
    let source = encode(writer);
    // Both a same-length and a longer replacement above U+00FF.
    replace(&source, 0, "中文");
    replace(&source, 0, "Ünïcode \u{2013} text with a longer length");
}

fn govdocs_fixture(name: &str) -> Vec<u8> {
    let path = std::path::PathBuf::from(env!("CARGO_MANIFEST_DIR"))
        .join("../../test-data/govdocs1/ppt")
        .join(name);
    std::fs::read(path).expect("GovDocs1 PPT fixture")
}

#[test]
fn records_after_the_end_document_atom_do_not_block_edits() {
    // The DocumentContainer ends with EndDocumentAtom followed by an
    // undocumented 64-byte record (type 0x041A).
    let source = govdocs_fixture("213579.ppt");
    let trailing = [0x00, 0x00, 0x1A, 0x04, 0x40, 0x00, 0x00, 0x00];
    assert!(source.windows(8).any(|window| window == trailing));
    let published = replace(&source, 0, "LitchiMarker");
    let bytes = published.to_bytes().unwrap();
    assert!(bytes.windows(8).any(|window| window == trailing));
}

#[test]
fn unreadable_reviewer_history_is_a_review_history_refusal() {
    // PowerPoint's Diff10 containers in this deck omit the typed flags that
    // MS-PPT 2.4.20 places after the Diff10Atom.
    let package = Package::from_bytes(&govdocs_fixture("123307.ppt")).unwrap();
    let mut edit = package.edit().unwrap();
    let error = edit.set_shape_text(target(0), "LitchiMarker").unwrap_err();
    let mut source: Option<&(dyn std::error::Error + 'static)> = Some(&error);
    let mut review_history = false;
    while let Some(current) = source {
        review_history |= matches!(
            current.downcast_ref::<slide_order::Error>(),
            Some(slide_order::Error::Refused(
                slide_order::Refusal::ReviewHistoryDependency
            ))
        );
        source = current.source();
    }
    assert!(review_history, "{error}");
}

/// `source` with a `MsoDataStore` storage holding one stream and an empty
/// `Empty` storage, both carrying state bits and timestamps.
fn with_nested_storages(source: &[u8]) -> Vec<u8> {
    use litchi_cfb::{OleFile, OleFileLimits, OleWriter};
    let mut ole = OleFile::open(std::io::Cursor::new(source), OleFileLimits::default()).unwrap();
    let mut writer = OleWriter::new();
    for path in ole.list_streams() {
        let names: Vec<&str> = path.iter().map(String::as_str).collect();
        let data = ole.open_stream(&names).unwrap();
        writer.create_stream(&names, &data).unwrap();
    }
    writer
        .create_stream(&["MsoDataStore", "Item"], b"<custom-xml/>")
        .unwrap();
    writer.create_storage(&["MsoDataStore"]).unwrap();
    writer
        .set_storage_metadata(
            &["MsoDataStore"],
            7,
            0x01D0_0000_0000_0001,
            0x01D0_0000_0000_0002,
        )
        .unwrap();
    writer.create_storage(&["Empty"]).unwrap();
    writer
        .set_storage_metadata(&["Empty"], 3, 0, 0x01D0_0000_0000_0003)
        .unwrap();
    let mut output = std::io::Cursor::new(Vec::new());
    writer.write_to(&mut output).unwrap();
    output.into_inner()
}

/// `(path, state bits, creation, modification)` of every storage.
fn storages(bytes: &[u8]) -> Vec<(String, u32, u64, u64)> {
    let ole = litchi_cfb::OleFile::open(
        std::io::Cursor::new(bytes),
        litchi_cfb::OleFileLimits::default(),
    )
    .unwrap();
    let mut storages = ole
        .list_directory_entries(&[])
        .unwrap()
        .into_iter()
        .filter(|entry| ole.directory_exists(&[entry.name.as_str()]))
        .map(|entry| {
            (
                entry.name.clone(),
                entry.state_bits,
                entry.creation_time,
                entry.modified_time,
            )
        })
        .collect::<Vec<_>>();
    storages.sort();
    storages
}

#[test]
fn nested_storages_are_republished_with_their_metadata() {
    let mut writer = Builder::new();
    let slide = writer.add_slide().unwrap();
    writer.add_textbox(slide, 10, 10, 200, 40, "Title").unwrap();
    let source = with_nested_storages(&encode(writer));
    let published = replace(&source, 0, "LitchiMarker").to_bytes().unwrap();
    assert_eq!(storages(&published), storages(&source));
    assert_eq!(storages(&published).len(), 2);
    let mut ole = litchi_cfb::OleFile::open(
        std::io::Cursor::new(published.as_slice()),
        litchi_cfb::OleFileLimits::default(),
    )
    .unwrap();
    assert_eq!(
        ole.open_stream(&["MsoDataStore", "Item"]).unwrap(),
        b"<custom-xml/>"
    );
}

/// A dual-format copy of a one-slide deck: its streams in
/// `PP97_DUALSTORAGE`, a root copy standing in for the PowerPoint 95
/// presentation, and a PowerPoint 95 `Header` stream.
fn dual_format_deck() -> Vec<u8> {
    use litchi_cfb::{OleFile, OleFileLimits, OleWriter};
    let mut writer = Builder::new();
    let slide = writer.add_slide().unwrap();
    writer.add_textbox(slide, 10, 10, 200, 40, "Title").unwrap();
    let single = encode(writer);
    let mut ole = OleFile::open(
        std::io::Cursor::new(single.as_slice()),
        OleFileLimits::default(),
    )
    .unwrap();
    let mut dual = OleWriter::new();
    for path in ole.list_streams() {
        let names: Vec<&str> = path.iter().map(String::as_str).collect();
        let data = ole.open_stream(&names).unwrap();
        let mut nested = vec!["PP97_DUALSTORAGE"];
        nested.extend_from_slice(&names);
        dual.create_stream(&nested, &data).unwrap();
        dual.create_stream(&names, &data).unwrap();
    }
    dual.create_stream(&["AppNote"], b"outside the two presentations")
        .unwrap();
    dual.create_stream(&["PP97_DUALSTORAGE", "CustomParts", "Item"], b"modern part")
        .unwrap();
    dual.create_storage(&["PP97_DUALSTORAGE", "EmptyPart"])
        .unwrap();
    dual.create_stream(&["Header"], &[0; 57]).unwrap();
    let mut output = std::io::Cursor::new(Vec::new());
    dual.write_to(&mut output).unwrap();
    output.into_inner()
}

/// Whether `error` or one of its sources is the dual-format refusal.
fn is_dual_format_refusal(error: &(dyn std::error::Error + 'static)) -> bool {
    let mut source = Some(error);
    while let Some(current) = source {
        if matches!(
            current.downcast_ref::<slide_order::Error>(),
            Some(slide_order::Error::Refused(
                slide_order::Refusal::DualFormatSource
            ))
        ) || matches!(
            current.downcast_ref::<litchi_ppt::Error>(),
            Some(litchi_ppt::Error::DualFormat)
        ) {
            return true;
        }
        source = current.source();
    }
    false
}

#[test]
fn a_shape_text_edit_promotes_the_modern_presentation() {
    let package = Package::from_bytes(&dual_format_deck()).unwrap();
    assert_eq!(texts(&package), ["Title"]);
    let mut edit = package.edit().unwrap();
    edit.set_shape_text(target(0), "Title").unwrap();
    assert_eq!(
        edit.commit().unwrap().package().to_bytes().unwrap(),
        package.to_bytes().unwrap()
    );
    let mut edit = package.edit().unwrap();
    edit.set_shape_text(target(0), "LitchiMarker").unwrap();
    let commit = edit.commit().unwrap();
    assert_eq!(
        commit
            .package()
            .presentation()
            .unwrap()
            .tolerance_report()
            .defects()
            .last()
            .unwrap()
            .defect,
        litchi_ppt::leniency::Defect::RemovedPowerPoint95Copy
    );
    let bounds = litchi_core::patch::PatchLimits::new(
        litchi_core::patch::BlobLimits::new(0, 0, 0),
        8192,
        4,
        8,
        4096,
        8192,
    );
    let replayed = package
        .apply_durable(&commit.patch().to_durable(bounds).unwrap())
        .unwrap();
    assert_eq!(texts(replayed.package()), ["LitchiMarker"]);
    assert!(
        replayed
            .package()
            .presentation()
            .unwrap()
            .tolerance_report()
            .defects()
            .iter()
            .any(|d| d.defect == litchi_ppt::Defect::RemovedPowerPoint95Copy)
    );
    let bytes = commit.package().to_bytes().unwrap();
    let mut ole =
        litchi_cfb::OleFile::open(std::io::Cursor::new(&bytes), Default::default()).unwrap();
    assert!(!ole.exists(&["PP97_DUALSTORAGE"]) && !ole.exists(&["Header"]));
    assert!(ole.directory_exists(&["EmptyPart"]));
    assert_eq!(
        ole.open_stream(&["CustomParts", "Item"]).unwrap(),
        b"modern part"
    );
    assert_eq!(
        ole.open_stream(&["AppNote"]).unwrap(),
        b"outside the two presentations"
    );
    let reopened = Package::from_bytes(&bytes).unwrap();
    assert_eq!(texts(&reopened), ["LitchiMarker"]);
    assert_eq!(
        reopened
            .apply(&commit.patch().inverse())
            .unwrap()
            .package()
            .to_bytes()
            .unwrap(),
        package.to_bytes().unwrap()
    );
    let mut edit = package.edit().unwrap();
    let error = edit.set_slide_hidden(Position::new(0), true).unwrap_err();
    assert!(is_dual_format_refusal(&error), "{error}");
    // The embedded-object and equation editors share the same gate.
    let error = package
        .edit_objects()
        .and_then(|objects| objects.objects().map(drop))
        .unwrap_err();
    assert!(is_dual_format_refusal(&error), "{error}");
}

#[test]
fn a_dual_format_presentation_keeps_its_metadata() {
    let source = dual_format_deck();
    let package = Package::from_bytes(&source).unwrap();
    let error = package
        .edit_metadata()
        .and_then(|mut edit| {
            edit.merge_metadata(&litchi_core::Metadata {
                title: Some("LitchiMarker".to_owned()),
                ..litchi_core::Metadata::default()
            })?;
            edit.commit()
        })
        .unwrap_err();
    assert!(is_dual_format_refusal(&error), "{error}");
    assert_eq!(package.to_bytes().unwrap(), source);
}

#[test]
fn a_dual_format_presentation_refuses_splices_and_scoped_edits() {
    let source = dual_format_deck();
    let package = Package::from_bytes(&source).unwrap();
    let error = package.edit_text(target(0)).unwrap_err();
    assert!(is_dual_format_refusal(&error), "{error}");
    let error = package.edit_fonts().unwrap_err();
    assert!(is_dual_format_refusal(&error), "{error}");
    let error = package.edit_slide_sync(Position::new(0)).unwrap_err();
    assert!(is_dual_format_refusal(&error), "{error}");
    assert_eq!(package.to_bytes().unwrap(), source);
}

#[cfg(feature = "equation")]
#[test]
fn a_dual_format_presentation_gains_no_equation() {
    let package = Package::from_bytes(&dual_format_deck()).unwrap();
    let error = package
        .edit_equations()
        .and_then(|mut edit| {
            edit.add(
                Position::new(0),
                576,
                1152,
                24.0,
                litchi_ppt::equation::Source::Latex("x"),
                &litchi_equation::Limits::DEFAULT,
            )?;
            edit.commit()
        })
        .unwrap_err();
    assert!(is_dual_format_refusal(&error), "{error}");
}

/// `source` with storages `AObj` and `Object1`, each holding copies of the
/// presentation's `PowerPoint Document` and `Current User` streams, as an
/// embedded presentation would.
fn with_embedded_presentations(source: &[u8]) -> Vec<u8> {
    use litchi_cfb::{OleFile, OleFileLimits, OleWriter};
    let mut ole = OleFile::open(std::io::Cursor::new(source), OleFileLimits::default()).unwrap();
    let mut writer = OleWriter::new();
    for path in ole.list_streams() {
        let names: Vec<&str> = path.iter().map(String::as_str).collect();
        let data = ole.open_stream(&names).unwrap();
        writer.create_stream(&names, &data).unwrap();
        if names == ["PowerPoint Document"] || names == ["Current User"] {
            for storage in ["AObj", "Object1"] {
                writer.create_stream(&[storage, names[0]], &data).unwrap();
            }
        }
    }
    let mut output = std::io::Cursor::new(Vec::new());
    writer.write_to(&mut output).unwrap();
    output.into_inner()
}

fn stream(bytes: &[u8], path: &[&str]) -> Vec<u8> {
    litchi_cfb::OleFile::open(
        std::io::Cursor::new(bytes),
        litchi_cfb::OleFileLimits::default(),
    )
    .unwrap()
    .open_stream(path)
    .unwrap()
}

#[test]
fn an_embedded_presentation_storage_is_left_untouched() {
    let mut writer = Builder::new();
    let slide = writer.add_slide().unwrap();
    writer.add_textbox(slide, 10, 10, 200, 40, "Title").unwrap();
    writer.add_slide().unwrap();
    let source = with_embedded_presentations(&encode(writer));
    let embedded = |bytes: &[u8]| {
        ["AObj", "Object1"]
            .into_iter()
            .flat_map(|storage| {
                [
                    stream(bytes, &[storage, "PowerPoint Document"]),
                    stream(bytes, &[storage, "Current User"]),
                ]
            })
            .collect::<Vec<_>>()
    };
    let root = |bytes: &[u8]| stream(bytes, &["PowerPoint Document"]);

    // A shape-text edit publishes the root presentation.
    let published = replace(&source, 0, "LitchiMarker").to_bytes().unwrap();
    assert_eq!(embedded(&published), embedded(&source));
    assert_ne!(root(&published), root(&source));

    // So does a slide-visibility edit.
    let package = Package::from_bytes(&source).unwrap();
    let mut edit = package.edit().unwrap();
    edit.set_slide_hidden(Position::new(1), true).unwrap();
    let published = edit.commit().unwrap().package().to_bytes().unwrap();
    assert_eq!(embedded(&published), embedded(&source));
    assert_ne!(root(&published), root(&source));
    let native = slide_order::Snapshot::from_bytes_with_options(
        published,
        litchi_ppt::package::OpenOptions::new(),
    )
    .unwrap();
    assert!(native.slide_hidden(Position::new(1)).unwrap());
    assert!(!native.slide_hidden(Position::new(0)).unwrap());
}

#[test]
fn replacements_keep_leading_and_trailing_whitespace() {
    let mut writer = Builder::new();
    let slide = writer.add_slide().unwrap();
    writer
        .add_textbox(slide, 10, 10, 200, 40, "Plain Latin text")
        .unwrap();
    let source = encode(writer);
    for text in [
        // Through the TextBytesAtom to TextCharsAtom rewrite.
        " First point\rSecond point中",
        // A same-length replacement ending in a paragraph mark.
        "Plain Latin te\r",
        "  spaced  ",
    ] {
        let package = Package::from_bytes(&source).unwrap();
        let mut edit = package.edit().unwrap();
        edit.set_shape_text(target(0), text).unwrap();
        let published =
            Package::from_bytes(&edit.commit().unwrap().package().to_bytes().unwrap()).unwrap();
        assert_eq!(runs(&published, 0).text(), text);
    }
    // A slide-list body placeholder of a PowerPoint 2007 deck.
    let deck = std::fs::read(
        std::path::PathBuf::from(env!("CARGO_MANIFEST_DIR"))
            .join("../../test-data/poi/test-data/slideshow/headers_footers_2007.ppt"),
    )
    .unwrap();
    let text = " First point\r Second point\r Third point中";
    let package = Package::from_bytes(&deck).unwrap();
    let mut edit = package.edit().unwrap();
    edit.set_shape_text(target(1), text).unwrap();
    let published =
        Package::from_bytes(&edit.commit().unwrap().package().to_bytes().unwrap()).unwrap();
    assert_eq!(runs(&published, 1).text(), text);
}

#[test]
fn libreoffice_paragraph_runs_follow_a_length_change() {
    // LibreOffice writes paragraph runs whose masks set the indent fields
    // MS-PPT 2.9.45 keeps for master styles; their bytes are copied.
    let deck = std::fs::read(
        std::path::PathBuf::from(env!("CARGO_MANIFEST_DIR"))
            .join("../../test-data/office-interop/libreoffice-resaved/45543-transition-litchi.ppt"),
    )
    .unwrap();
    for slide in [1, 8] {
        let package = Package::from_bytes(&deck).unwrap();
        // The run reader frames the same runs.
        let presentation = package.presentation().unwrap();
        let read = presentation.slide_at(slide).unwrap().unwrap();
        let id = read.shapes().unwrap()[1].id();
        let body = read.shape_text_runs(id).unwrap().expect("text body");
        assert_eq!(
            body.runs().iter().map(|run| run.length).sum::<usize>(),
            body.text().encode_utf16().count() + 1
        );
        drop(read);
        drop(presentation);
        let shape = Target::new(Position::new(slide), Position::new(1));
        let mut edit = package.edit().unwrap();
        edit.set_shape_text(shape, "A replacement of another length")
            .unwrap();
        let published =
            Package::from_bytes(&edit.commit().unwrap().package().to_bytes().unwrap()).unwrap();
        let presentation = published.presentation().unwrap();
        let read = presentation.slide_at(slide).unwrap().unwrap();
        assert_eq!(
            read.shapes().unwrap()[1].text().unwrap(),
            "A replacement of another length"
        );
    }
}

/// A one-slide text deck without a `Pictures` stream, with the nested
/// storages of [`with_nested_storages`].
#[cfg(feature = "equation")]
fn nested_deck_without_pictures() -> Vec<u8> {
    let mut writer = Builder::new();
    let slide = writer.add_slide().unwrap();
    writer.add_textbox(slide, 10, 10, 200, 40, "Title").unwrap();
    let source = with_nested_storages(&encode(writer));
    let ole = litchi_cfb::OleFile::open(
        std::io::Cursor::new(source.as_slice()),
        litchi_cfb::OleFileLimits::default(),
    )
    .unwrap();
    assert!(!ole.exists(&["Pictures"]));
    source
}

/// Checks that `published` keeps the nested storages of `source` and gained
/// a root `Pictures` stream.
fn assert_pictures_created_beside_nested_storages(source: &[u8], published: &[u8]) {
    assert_eq!(storages(published), storages(source));
    let mut ole = litchi_cfb::OleFile::open(
        std::io::Cursor::new(published),
        litchi_cfb::OleFileLimits::default(),
    )
    .unwrap();
    assert_eq!(
        ole.open_stream(&["MsoDataStore", "Item"]).unwrap(),
        b"<custom-xml/>"
    );
    assert!(!ole.open_stream(&["Pictures"]).unwrap().is_empty());
}

#[cfg(feature = "equation")]
#[test]
fn an_equation_is_added_beside_nested_storages() {
    let source = nested_deck_without_pictures();
    let package = Package::from_bytes(&source).unwrap();
    let mut edit = package.edit_equations().unwrap();
    edit.add(
        Position::new(0),
        576,
        1152,
        24.0,
        litchi_ppt::equation::Source::Latex(r"E=mc^{2}"),
        &litchi_equation::Limits::DEFAULT,
    )
    .unwrap();
    let published = edit.commit().unwrap().package().to_bytes().unwrap();
    assert_pictures_created_beside_nested_storages(&source, &published);
}

#[test]
fn a_slide_with_a_picture_is_transferred_beside_nested_storages() {
    let png = vec![0x89, b'P', b'N', b'G', 0x0d, 0x0a, 0x1a, 0x0a, 1, 2, 3, 4];
    let mut writer = Builder::new();
    let slide = writer.add_slide().unwrap();
    writer
        .add_picture_as(
            slide,
            20,
            30,
            200,
            120,
            png,
            litchi_ppt::writer::PictureKind::Png,
        )
        .unwrap();
    let donor = Package::from_bytes(&encode(writer)).unwrap();
    // A receiver whose removed second slide frees drawing identifiers for
    // the transferred shapes, then given the nested storages.
    let mut writer = Builder::new();
    let live = writer.add_slide().unwrap();
    writer
        .add_textbox(live, 10, 10, 100, 30, "receiver")
        .unwrap();
    let orphan = writer.add_slide().unwrap();
    for offset in [0, 30, 60, 90] {
        writer
            .add_rectangle(orphan, 10 + offset, 20, 20, 20)
            .unwrap();
    }
    let built = Package::from_bytes(&encode(writer)).unwrap();
    let mut remove = built.edit().unwrap();
    remove.remove_slide(Position::new(1)).unwrap();
    let source = with_nested_storages(&remove.commit().unwrap().package().to_bytes().unwrap());
    assert!(
        litchi_cfb::OleFile::open(
            std::io::Cursor::new(source.as_slice()),
            litchi_cfb::OleFileLimits::default()
        )
        .unwrap()
        .open_stream(&["Pictures"])
        .is_err()
    );
    let receiver = Package::from_bytes(&source).unwrap();
    let chain = |error: &dyn std::error::Error| {
        let mut chain = error.to_string();
        let mut cause = error.source();
        while let Some(current) = cause {
            chain.push_str(" <- ");
            chain.push_str(&current.to_string());
            cause = current.source();
        }
        chain
    };
    let plan = receiver
        .plan_transfer_from(&donor, Position::new(0))
        .unwrap_or_else(|error| panic!("{}", chain(&error)));
    let mut edit = receiver.edit().unwrap();
    edit.insert_transfer(Position::new(1), &plan)
        .unwrap_or_else(|error| panic!("{}", chain(&error)));
    let published = edit
        .commit()
        .unwrap_or_else(|error| panic!("{}", chain(&error)))
        .package()
        .to_bytes()
        .unwrap();
    assert_pictures_created_beside_nested_storages(&source, &published);
    assert_eq!(
        Package::from_bytes(&published)
            .unwrap()
            .presentation()
            .unwrap()
            .slides()
            .unwrap()
            .len(),
        2
    );
}
