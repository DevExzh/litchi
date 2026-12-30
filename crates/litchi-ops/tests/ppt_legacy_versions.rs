//! Presentations older than `PowerPoint` 97 through the unified API. A
//! `PowerPoint` 95 or `PowerPoint` 4.0 presentation's text, Markdown,
//! metadata, slide and shape nodes, presentation view and text view are read.
//! Edits identify the read-only release, and an unedited save writes the
//! exact source.

#![cfg(feature = "ppt")]

use litchi_ops::capabilities::Verb;
use litchi_ops::view::Mode;
use litchi_ops::{Code, File, NewNode, OpenOptions, SourceMode, props};

const FIXTURE: &str = "../../test-data/govdocs1/ppt/312138.ppt";
const NOTES_FIXTURE: &str = "../../test-data/govdocs1/ppt/666436.ppt";
/// A `PowerPoint` 4.0 presentation saved on Windows.
const POWERPOINT_4_WINDOWS: &str = "../../test-data/govdocs1/ppt/164517.ppt";
/// A `PowerPoint` 4.0 presentation saved on the Macintosh.
const POWERPOINT_4_MACINTOSH: &str = "../../test-data/govdocs1/ppt/922301.ppt";

fn fixture_path(name: &str) -> std::path::PathBuf {
    std::path::Path::new(env!("CARGO_MANIFEST_DIR")).join(name)
}

/// The byte route and the positional route.
fn owners(name: &str) -> Vec<File> {
    let path = fixture_path(name);
    let bytes = std::fs::read(&path).unwrap();
    vec![
        litchi_ops::open_bytes_with(bytes, &OpenOptions::new().source_mode(SourceMode::Eager))
            .unwrap(),
        litchi_ops::open_with(&path, &OpenOptions::new().source_mode(SourceMode::Auto)).unwrap(),
    ]
}

fn assert_refusal(error: &litchi_ops::Error) {
    assert_release_refusal(error, "PowerPoint 95");
}

fn assert_release_refusal(error: &litchi_ops::Error, release: &str) {
    assert_eq!(error.code(), Code::UnsupportedCapability, "{error}");
    assert!(error.message().contains(release), "{error}");
    assert!(
        error.suggestion().is_some_and(|text| text.contains("PPTX")),
        "{error}"
    );
    assert_eq!(
        error.remedy(),
        Some(litchi_ops::error::Remedy::Convert(
            litchi_core::FileFormat::Pptx
        )),
        "{error}"
    );
}

#[test]
fn the_text_metadata_and_slides_are_read() {
    for file in owners(FIXTURE) {
        assert_eq!(file.format(), Some(litchi_core::FileFormat::Ppt));
        let text = file.text().unwrap();
        assert!(
            text.starts_with("eRA Operations\nStatus of Environment"),
            "{text}"
        );
        assert_eq!(
            file.metadata().unwrap().and_then(|metadata| metadata.title),
            Some("eRA Operations".to_owned())
        );
        file.tolerance_report().unwrap();

        let view = file.presentation().unwrap();
        assert_eq!(view.slide_count().unwrap(), 3);
        let slides = view.slides().unwrap();
        assert_eq!(slides[1].number(), Some(2));
        assert!(
            slides[1]
                .text()
                .unwrap()
                .starts_with("Recent Timeline of Events\n1/1-1/18")
        );
        assert_eq!(slides[1].shape_count(), Some(3));
        assert_eq!(
            view.slide(2).unwrap().unwrap().text().unwrap(),
            slides[2].text().unwrap()
        );

        let rendered = file.view(Mode::Text).unwrap();
        assert!(
            rendered.starts_with("=== /slide[1] ===\neRA Operations\n"),
            "{rendered}"
        );
        assert_refusal(&file.view(Mode::Annotated).unwrap_err());
    }
}

#[cfg(feature = "markdown")]
#[test]
fn markdown_has_one_section_per_slide() {
    use litchi_markdown::ToMarkdown as _;
    for file in owners(FIXTURE) {
        let markdown = file.to_markdown().unwrap();
        assert!(markdown.contains("# Slide 1 eRA Operations"), "{markdown}");
        assert!(
            markdown.contains("# Slide 3 Short\\-term Plan"),
            "{markdown}"
        );
    }
}

#[test]
fn notes_follow_the_slides_in_the_text() {
    for file in owners(NOTES_FIXTURE) {
        let text = file.text().unwrap();
        let notes = text.find("Mailing Address:").expect("notes text");
        let last_slide = text.find("Legal Traceability").expect("slide text");
        assert!(last_slide < notes);
    }
}

#[test]
fn text_shapes_are_navigable_and_edits_remain_read_only() {
    let source = std::fs::read(fixture_path(FIXTURE)).unwrap();
    for file in owners(FIXTURE) {
        let shape = file.get("/slide[1]/shape[1]").unwrap();
        let text = shape.view().text().unwrap().unwrap();
        assert!(!text.is_empty());
        assert_eq!(
            file.query("shape")
                .unwrap()
                .next()
                .unwrap()
                .unwrap()
                .view()
                .text()
                .unwrap()
                .as_deref(),
            Some(text.as_ref())
        );
        assert_refusal(
            &file
                .set(
                    "/slide[1]/shape[1]",
                    props! { litchi_ops::Key::wire("text") => "LitchiMarker" },
                )
                .unwrap_err(),
        );
        assert_refusal(
            &file
                .set(
                    "/metadata",
                    props! { litchi_ops::Key::wire("title") => "LitchiMarker" },
                )
                .unwrap_err(),
        );
        assert_refusal(
            &file
                .add("/", NewNode::new(litchi_ops::ElementKind::Slide))
                .unwrap_err(),
        );
        assert_refusal(&file.remove("/slide[1]").unwrap_err());
        assert_refusal(&file.validate().unwrap_err());
        assert_refusal(&file.dump().unwrap_err());
        assert_refusal(&file.raw_wire("/PowerPoint Document").unwrap_err());
        assert_refusal(
            &file
                .raw_set(
                    "/PowerPoint Document",
                    "/",
                    litchi_ops::raw::Action::Append,
                    Some("<x/>"),
                )
                .unwrap_err(),
        );
        assert_eq!(file.to_bytes().unwrap(), source);
    }
}

#[test]
fn an_unedited_save_writes_the_exact_source() {
    let source = std::fs::read(fixture_path(FIXTURE)).unwrap();
    let directory = tempfile::tempdir().unwrap();
    for (index, file) in owners(FIXTURE).into_iter().enumerate() {
        let target = directory.path().join(format!("copy{index}.ppt"));
        file.save_as(&target).unwrap();
        assert_eq!(std::fs::read(&target).unwrap(), source);
    }
}

#[test]
fn capabilities_report_the_read_only_surface() {
    for file in owners(FIXTURE) {
        let capabilities = file.capabilities();
        assert!(capabilities.verb(Verb::Get).is_supported());
        assert!(capabilities.verb(Verb::Query).is_supported());
        for verb in [Verb::Set, Verb::Add, Verb::Remove] {
            assert_eq!(
                capabilities.verb(verb).code(),
                Some(Code::UnsupportedCapability),
                "{verb:?}"
            );
        }
        assert!(capabilities.verb(Verb::Save).is_supported());
        assert!(capabilities.verb(Verb::View).is_supported());
        assert!(capabilities.view(Mode::Text).is_supported());
        assert!(!capabilities.view(Mode::Annotated).is_supported());
        assert_eq!(capabilities.elements().count(), 8);
        let metadata = capabilities.element_named("metadata").unwrap();
        assert!(metadata.operations().get && metadata.operations().query);
        assert!(!metadata.operations().set);
        assert!(
            metadata
                .properties()
                .all(|field| field.get() && !field.set())
        );
        let title = file.get("/metadata/title").unwrap();
        assert_eq!(
            title
                .get(litchi_ops::keys::metadata::TITLE)
                .unwrap()
                .as_deref(),
            Some("eRA Operations")
        );
        #[cfg(feature = "conversion")]
        assert!(capabilities.verb(Verb::Export).is_supported());
    }
}

#[cfg(all(feature = "conversion", feature = "pptx"))]
#[test]
fn conversion_to_pptx_carries_the_slide_text() {
    for file in owners(FIXTURE) {
        let converted = file.convert_to(litchi_core::FileFormat::Pptx).unwrap();
        assert!(
            converted
                .report
                .findings_in(litchi_convert::Category::CharacterFormatting)
                .next()
                .is_some()
        );
        let pptx = litchi_ops::open_bytes(converted.output).unwrap();
        assert_eq!(pptx.format(), Some(litchi_core::FileFormat::Pptx));
        let slides = pptx.presentation().unwrap().slides().unwrap();
        assert_eq!(slides.len(), 3);
        assert!(slides[2].text().unwrap().contains("Short-term Plan"));
    }
}

#[test]
fn powerpoint_4_text_slides_and_views_are_read_in_both_byte_orders() {
    for (fixture, title, slide_count, body) in [
        (
            POWERPOINT_4_WINDOWS,
            "What Does an End User Want?",
            6,
            "I want to be able to do my work",
        ),
        (
            POWERPOINT_4_MACINTOSH,
            "Tools for Publishing\n3D Scientific Information",
            16,
            "movie players are \u{201c}built into\u{201d} most browsers",
        ),
    ] {
        for file in owners(fixture) {
            assert_eq!(file.format(), Some(litchi_core::FileFormat::Ppt));
            let text = file.text().unwrap();
            assert!(text.contains(body), "{fixture}: {text}");
            let view = file.presentation().unwrap();
            assert_eq!(view.slide_count().unwrap(), slide_count, "{fixture}");
            let slides = view.slides().unwrap();
            let first = slides[0].text().unwrap();
            assert!(
                first.replace(" \n", "\n").starts_with(title),
                "{fixture}: {first}"
            );
            assert!(slides[0].shape_count().is_some_and(|count| count >= 1));
            let rendered = file.view(Mode::Text).unwrap();
            assert!(rendered.starts_with("=== /slide[1] ===\n"), "{rendered}");
            assert_release_refusal(&file.view(Mode::Annotated).unwrap_err(), "PowerPoint 4.0");
            file.tolerance_report().unwrap();
        }
    }
}

#[test]
fn powerpoint_4_edits_are_refused_and_the_source_is_kept() {
    let directory = tempfile::tempdir().unwrap();
    for fixture in [POWERPOINT_4_WINDOWS, POWERPOINT_4_MACINTOSH] {
        let source = std::fs::read(fixture_path(fixture)).unwrap();
        for (index, file) in owners(fixture).into_iter().enumerate() {
            let refuse =
                |error: litchi_ops::Error| assert_release_refusal(&error, "PowerPoint 4.0");
            assert!(
                file.get("/slide[1]/shape[1]")
                    .unwrap()
                    .view()
                    .text()
                    .unwrap()
                    .is_some()
            );
            refuse(
                file.set(
                    "/slide[1]/shape[1]",
                    props! { litchi_ops::Key::wire("text") => "LitchiMarker" },
                )
                .unwrap_err(),
            );
            refuse(
                file.set(
                    "/metadata",
                    props! { litchi_ops::Key::wire("title") => "LitchiMarker" },
                )
                .unwrap_err(),
            );
            refuse(
                file.add("/", NewNode::new(litchi_ops::ElementKind::Slide))
                    .unwrap_err(),
            );
            refuse(file.remove("/slide[1]").unwrap_err());
            refuse(file.validate().unwrap_err());
            refuse(file.dump().unwrap_err());
            assert_eq!(file.to_bytes().unwrap(), source);
            let target = directory.path().join(format!("copy{index}.ppt"));
            file.save_as(&target).unwrap();
            assert_eq!(std::fs::read(&target).unwrap(), source);

            let capabilities = file.capabilities();
            assert!(capabilities.verb(Verb::Get).is_supported());
            for verb in [Verb::Set, Verb::Add, Verb::Remove] {
                assert_eq!(
                    capabilities.verb(verb).code(),
                    Some(Code::UnsupportedCapability),
                    "{verb:?}"
                );
            }
            assert!(capabilities.verb(Verb::Save).is_supported());
            assert!(capabilities.view(Mode::Text).is_supported());
            #[cfg(feature = "conversion")]
            assert!(capabilities.verb(Verb::Export).is_supported());
        }
    }
}

#[cfg(feature = "markdown")]
#[test]
fn powerpoint_4_markdown_has_one_section_per_slide() {
    use litchi_markdown::ToMarkdown as _;
    for file in owners(POWERPOINT_4_WINDOWS) {
        let markdown = file.to_markdown().unwrap();
        assert!(
            markdown.contains("# Slide 1 What Does an End User Want?"),
            "{markdown}"
        );
        assert!(markdown.contains("Slide 6"), "{markdown}");
    }
}

#[cfg(all(feature = "conversion", feature = "pptx"))]
#[test]
fn powerpoint_4_conversion_to_pptx_carries_the_slide_text() {
    for file in owners(POWERPOINT_4_MACINTOSH) {
        let converted = file.convert_to(litchi_core::FileFormat::Pptx).unwrap();
        let pptx = litchi_ops::open_bytes(converted.output).unwrap();
        let slides = pptx.presentation().unwrap().slides().unwrap();
        assert_eq!(slides.len(), 16);
        assert!(slides[15].text().unwrap().contains("Conclusions"));
    }
}

#[test]
fn a_truncated_powerpoint_4_stream_is_a_corrupt_powerpoint_4_presentation() {
    for extra in [None, Some("Current User")] {
        let mut writer = litchi_cfb::OleWriter::new();
        writer
            .create_stream(&["PP40"], &[0xED, 0xDE, 0xAD, 0x0B, 4, 0, 0, 0])
            .unwrap();
        if let Some(name) = extra {
            writer.create_stream(&[name], &[0; 8]).unwrap();
        }
        let mut output = std::io::Cursor::new(Vec::new());
        writer.write_to(&mut output).unwrap();
        let bytes = output.into_inner();
        let directory = tempfile::tempdir().unwrap();
        let path = directory.path().join("old.ppt");
        std::fs::write(&path, &bytes).unwrap();
        for result in [
            litchi_ops::open_bytes(bytes.clone()),
            litchi_ops::open(&path),
        ] {
            let error = result.unwrap_err();
            assert_eq!(error.code(), Code::CorruptFile, "{extra:?}: {error}");
            let mut chain = error.to_string();
            let mut cause = std::error::Error::source(&error);
            while let Some(current) = cause {
                chain.push_str(&current.to_string());
                cause = current.source();
            }
            assert!(chain.contains("PowerPoint 4.0"), "{extra:?}: {chain}");
        }
    }
}

/// Removing the signature of a signed PowerPoint 95 presentation would
/// rewrite it, so its publication is refused as read-only on both open
/// routes; the signed file itself still saves its exact bytes.
#[test]
fn a_signed_powerpoint_95_presentation_refuses_signature_removal() {
    let source = std::fs::read(fixture_path(FIXTURE)).unwrap();
    let mut ole = litchi_cfb::OleFile::open(
        std::io::Cursor::new(source),
        litchi_cfb::OleFileLimits::default(),
    )
    .unwrap();
    let mut writer = litchi_cfb::OleWriter::new();
    for path in ole.list_streams() {
        let names: Vec<&str> = path.iter().map(String::as_str).collect();
        let data = ole.open_stream(&names).unwrap();
        writer.create_stream(&names, &data).unwrap();
    }
    writer.create_stream(&["_xmlsignatures"], &[0; 16]).unwrap();
    let mut signed = std::io::Cursor::new(Vec::new());
    writer.write_to(&mut signed).unwrap();
    let signed = signed.into_inner();
    let directory = tempfile::tempdir().unwrap();
    let path = directory.path().join("signed.ppt");
    std::fs::write(&path, &signed).unwrap();
    let routes = [
        litchi_ops::open_bytes_with(
            signed.clone(),
            &OpenOptions::new().source_mode(SourceMode::Eager),
        )
        .unwrap(),
        litchi_ops::open_with(&path, &OpenOptions::new().source_mode(SourceMode::Auto)).unwrap(),
    ];
    for file in routes {
        let File::Signed(handle) = file else {
            panic!("a signed presentation");
        };
        assert_eq!(handle.file().to_bytes().unwrap(), signed);
        let unsigned = handle.unsign();
        assert_eq!(
            unsigned.capabilities().verb(Verb::Save).code(),
            Some(Code::UnsupportedCapability)
        );
        let error = unsigned.to_bytes().unwrap_err();
        assert_refusal(&error);
        assert!(error.message().contains("signature"), "{error}");
        assert_refusal(&unsigned.write_to(&mut Vec::new()).unwrap_err());
        let target = directory.path().join("unsigned.ppt");
        assert_refusal(&unsigned.save_as(&target).unwrap_err());
        assert!(!target.exists());
    }
    assert_eq!(std::fs::read(&path).unwrap(), signed);
}

#[test]
fn legacy_titles_placeholders_and_formatted_runs_are_queryable() {
    for file in owners(FIXTURE) {
        let slide = file.get("/slide[1]").unwrap();
        let view = serde_json::to_value(slide.view()).unwrap();
        assert_eq!(view["format"]["title"], "eRA Operations");
        let title = file.get("/slide[1]/placeholder[1]").unwrap();
        let view = serde_json::to_value(title.view()).unwrap();
        assert_eq!(view["format"]["placeholderType"], "CenterTitle");
        assert_eq!(
            file.query("placeholder")
                .unwrap()
                .collect::<litchi_ops::Result<Vec<_>>>()
                .unwrap()
                .len(),
            7
        );
        let run = file.get("/slide[1]/shape[1]/paragraph[1]/run[1]").unwrap();
        assert_eq!(
            run.view().text().unwrap().as_deref(),
            Some("eRA Operations")
        );
        let view = serde_json::to_value(run.view()).unwrap();
        assert_eq!(view["format"]["font.latin"], "Times New Roman");
        assert_eq!(
            file.query("run")
                .unwrap()
                .next()
                .unwrap()
                .unwrap()
                .positional_path()
                .to_string(),
            run.positional_path().to_string()
        );
    }
    for file in owners(POWERPOINT_4_MACINTOSH) {
        let run = file.get("/slide[1]/shape[1]/paragraph[1]/run[2]").unwrap();
        assert_eq!(
            run.view().text().unwrap().as_deref(),
            Some("3D Scientific Information")
        );
        let view = serde_json::to_value(run.view()).unwrap();
        assert_eq!(view["format"]["bold"], true);
        assert_eq!(view["format"]["underline"], "single");
    }
}

#[cfg(feature = "markdown")]
#[test]
fn speaker_notes_follow_their_slide_in_markdown() {
    use litchi_markdown::ToMarkdown as _;
    for file in owners(NOTES_FIXTURE) {
        let md = file.to_markdown().unwrap();
        assert!(md.contains("## Speaker notes"));
        assert!(md.contains("Mailing Address"));
    }
}

#[cfg(all(feature = "conversion", feature = "odp"))]
#[test]
fn legacy_text_exports_to_impress() {
    for fixture in [POWERPOINT_4_MACINTOSH, NOTES_FIXTURE] {
        for file in owners(fixture) {
            let converted = file.convert_to(litchi_core::FileFormat::Odp).unwrap();
            let odp = litchi_ops::open_bytes(converted.output).unwrap();
            assert_eq!(
                odp.presentation().unwrap().slide_count().unwrap(),
                file.presentation().unwrap().slide_count().unwrap()
            );
            if fixture == NOTES_FIXTURE {
                assert!(
                    converted
                        .report
                        .converted(litchi_convert::Category::SpeakerNotes)
                        > 0
                );
            } else {
                assert!(odp.text().unwrap().contains("Tools for Publishing"));
            }
        }
    }
}

#[cfg(all(feature = "conversion", feature = "odp"))]
#[test]
fn legacy_export_preserves_modern_and_odp_conversion_refusals() {
    use litchi_convert::{FileFormat, OnLoss, Options, Unsupported, convert};

    // A workspace build may explicitly opt into general Impress conversions.
    // This test covers the narrower feature enabled by the facade.
    if litchi_convert::is_supported(FileFormat::Odp, FileFormat::Pptx) {
        return;
    }
    for loss in [OnLoss::Degrade, OnLoss::Fail] {
        let options = Options::new().on_loss(loss);
        for path in [
            "../../test-data/ole/ppt/graph-freeform.ppt",
            "../../test-data/govdocs1/ppt/758901.ppt",
        ] {
            let bytes = std::fs::read(fixture_path(path)).unwrap();
            assert!(matches!(
                convert(&bytes, FileFormat::Odp, &options),
                Err(litchi_convert::Error::Unsupported {
                    reason: Unsupported::NotAPair,
                    ..
                })
            ));
            for file in owners(path) {
                let error = file.convert_to_with(FileFormat::Odp, &options).unwrap_err();
                assert_eq!(
                    error.to_string(),
                    "unsupported_capability: the format cannot perform the requested operation [Odp]"
                );
            }
        }
        for file in owners("../../test-data/odf/odp/cellspan.odp") {
            for target in [FileFormat::Pptx, FileFormat::Odp] {
                let error = file.convert_to_with(target, &options).unwrap_err();
                assert_eq!(
                    error.to_string(),
                    "unsupported_format: the file format is not supported here"
                );
            }
        }
    }
}

#[cfg(all(feature = "conversion", feature = "odp"))]
#[test]
fn legacy_impress_export_accepts_paths_and_rejects_loss_before_publication() {
    use litchi_convert::{FileFormat, OnLoss, Options, convert, convert_file};
    let dir = tempfile::tempdir().unwrap();
    let source = fixture_path(FIXTURE);
    let bytes = std::fs::read(&source).unwrap();
    let output = dir.path().join("slides.odp");
    let strict = Options::new().on_loss(OnLoss::Fail);
    assert!(matches!(
        convert(&bytes, FileFormat::Odp, &strict),
        Err(litchi_convert::Error::LossRefused { .. })
    ));
    convert_file(&source, &output, &Options::new()).unwrap();
    let published = std::fs::read(&output).unwrap();
    for file in owners(FIXTURE) {
        file.export(&output).unwrap();
        assert!(file.export_with(&output, &strict).is_err());
        assert_eq!(std::fs::read(&output).unwrap(), published);
    }
}

/// Change one aspect of a real legacy document without modifying the fixture.
fn changed_stream(name: &str, stream_name: &str, change: impl FnOnce(&mut [u8])) -> Vec<u8> {
    changed_stream_with_page(name, stream_name, None, change)
}

fn changed_stream_with_page(
    name: &str,
    stream_name: &str,
    code_page: Option<u16>,
    change: impl FnOnce(&mut [u8]),
) -> Vec<u8> {
    use std::io::Cursor;
    let mut ole = litchi_cfb::OleFile::open(
        Cursor::new(std::fs::read(fixture_path(name)).unwrap()),
        litchi_cfb::OleFileLimits::default(),
    )
    .unwrap();
    let mut writer = litchi_cfb::OleWriter::new();
    let mut data = ole.open_stream(&[stream_name]).unwrap();
    change(&mut data);
    writer.create_stream(&[stream_name], &data).unwrap();
    if let Some(page) = code_page {
        let summary = ["\x05SummaryInformation"];
        let mut properties = ole.open_stream(&summary).unwrap();
        // The fixtures store 1252 in the VT_I2 code-page property.
        let offset = properties
            .windows(6)
            .position(|b| b == b"\x02\0\0\0\xe4\x04")
            .unwrap()
            + 4;
        properties[offset..offset + 2].copy_from_slice(&page.to_le_bytes());
        writer.create_stream(&summary, &properties).unwrap();
    }
    if stream_name == "PowerPoint Document" {
        for stream in ["Header", "PersistentStorage Directory", "Current User"] {
            writer
                .create_stream(&[stream], &ole.open_stream(&[stream]).unwrap())
                .unwrap();
        }
    }
    let mut output = Cursor::new(Vec::new());
    writer.write_to(&mut output).unwrap();
    output.into_inner()
}

#[test]
#[cfg(all(feature = "conversion", feature = "odp"))]
fn damaged_text_body_and_paragraph_coverage_refuse_both_exports() {
    use litchi_core::FileFormat;
    for (offset, value) in [(7086, 0_u32), (7332, u32::MAX)] {
        let bytes = changed_stream(
            "../../test-data/govdocs1/ppt/405073.ppt",
            "PowerPoint Document",
            |s| {
                s[offset..offset + 4].copy_from_slice(&value.to_le_bytes());
            },
        );
        assert!(matches!(
            litchi_ppt::powerpoint95::Presentation::from_bytes(&bytes),
            Err(litchi_ppt::Error::Corrupted(_))
        ));
        for target in [FileFormat::Pptx, FileFormat::Odp] {
            assert!(matches!(
                litchi_convert::convert(&bytes, target, &litchi_convert::Options::new()),
                Err(litchi_convert::Error::Read { .. })
            ));
        }
    }
}

#[test]
fn symbol_glyphs_are_read_in_text_and_queries_and_survive_text_exports() {
    let sorts = changed_stream(
        "../../test-data/govdocs1/ppt/405073.ppt",
        "PowerPoint Document",
        |s| {
            s[7276..7278].copy_from_slice(&2_u16.to_le_bytes());
        },
    );
    let wings = changed_stream("../../test-data/govdocs1/ppt/435894.ppt", "PP40", |s| {
        let start = s.windows(12).position(|v| v == b"Arial Black\0").unwrap();
        s[start..start + 10].copy_from_slice(b"Wingdings\0");
    });
    let wingdings95 = changed_stream(
        "../../test-data/govdocs1/ppt/405073.ppt",
        "PowerPoint Document",
        |s| {
            let start = s
                .windows(16)
                .position(|v| v == b"Times New Roman\0")
                .unwrap();
            s[start..start + 10].copy_from_slice(b"Wingdings\0");
        },
    );
    let sorts40 = changed_stream("../../test-data/govdocs1/ppt/435894.ppt", "PP40", |s| {
        let start = s.windows(12).position(|v| v == b"Arial Black\0").unwrap();
        s[start..start + 15].copy_from_slice(b"Monotype Sorts\0");
    });
    let with_face = |face: &[u8]| {
        changed_stream("../../test-data/govdocs1/ppt/435894.ppt", "PP40", |s| {
            let start = s.windows(12).position(|v| v == b"Arial Black\0").unwrap();
            s[start..start + face.len()].copy_from_slice(face);
            s[7401..7408].copy_from_slice(b"A\x27\x60\xe1\xf0\xf1\xff");
        })
    };
    for (bytes, expected) in [
        (with_face(b"Symbol\0"), "Α∍\u{f8e5}〈\u{f8ff}〉ÿ"),
        (with_face(b"SymbolMT\0"), "A'\x60áðñÿ"),
        (sorts, "★❅❁●"),
        (wings, "☼💣🚩"),
        (wingdings95, "☟♏♋●"),
        (sorts40, "✲✭✰"),
    ] {
        let file = litchi_ops::open_bytes(bytes).unwrap();
        assert!(file.text().unwrap().contains(expected));
        assert!(
            file.query("run")
                .unwrap()
                .next()
                .unwrap()
                .unwrap()
                .view()
                .text()
                .unwrap()
                .unwrap()
                .starts_with(expected)
        );
        #[cfg(feature = "markdown")]
        {
            use litchi_markdown::ToMarkdown as _;
            let escaped = litchi_markdown::escape::text(expected);
            assert!(file.to_markdown().unwrap().contains(escaped.as_ref()));
        }
        #[cfg(all(feature = "conversion", feature = "odp"))]
        for target in [litchi_core::FileFormat::Pptx, litchi_core::FileFormat::Odp] {
            let output = file.convert_to(target).unwrap().output;
            assert!(
                litchi_ops::open_bytes(output)
                    .unwrap()
                    .text()
                    .unwrap()
                    .contains(expected)
            );
        }
    }
}

#[cfg(all(feature = "conversion", feature = "odp"))]
#[test]
fn file_conversion_recognizes_impress_only_for_admitted_legacy_sources() {
    use litchi_convert::{Error, FileFormat, Limits, OnLoss, Options, convert_file};

    if litchi_convert::is_supported(FileFormat::Odp, FileFormat::Pptx) {
        return;
    }
    let dir = tempfile::tempdir().unwrap();
    let target = dir.path().join("out.ODP");
    let limited = |n| Options::new().limits(Limits::new().max_input_bytes(n));
    for name in [
        "../../test-data/ole/ppt/graph-freeform.ppt",
        "../../test-data/govdocs1/ppt/758901.ppt",
        "../../test-data/odf/odp/cellspan.odp",
    ] {
        for options in [
            Options::new(),
            Options::new().on_loss(OnLoss::Fail),
            limited(1),
        ] {
            assert!(matches!(
                convert_file(fixture_path(name), &target, &options),
                Err(Error::UnknownTarget { path }) if path == target
            ));
        }
    }
    assert!(!target.exists());
    for name in [FIXTURE, POWERPOINT_4_WINDOWS] {
        let source = fixture_path(name);
        let size = source.metadata().unwrap().len();
        assert!(matches!(
            convert_file(&source, &target, &limited(size - 1)),
            Err(Error::UnknownTarget { .. })
        ));
        convert_file(&source, &target, &limited(size)).unwrap();
    }
}

/// A font face and a sample encoded independently of the document code page.
#[derive(Clone, Copy)]
struct FontSample {
    page: u16,
    charset: u8,
    face: &'static str,
    bytes: &'static [u8],
    text: &'static str,
}

impl FontSample {
    fn install(self, stream: &mut [u8], charset: usize, text: usize, font: usize, index: u16) {
        stream[charset] = self.charset;
        let face = &mut stream[charset + 5..charset + 37];
        face.fill(0);
        face[..self.face.len()].copy_from_slice(self.face.as_bytes());
        stream[text..text + self.bytes.len()].copy_from_slice(self.bytes);
        stream[text + self.bytes.len()] = b' ';
        stream[font..font + 2].copy_from_slice(&index.to_le_bytes());
    }
}

#[test]
fn ordinary_font_charsets_select_the_encoding_of_each_text_box() {
    let latin = FontSample {
        page: 1252,
        charset: 0,
        face: "Arial",
        bytes: b"Caf\xe9",
        text: "Café",
    };
    let japanese = FontSample {
        page: 932,
        charset: 0x80,
        face: "MS Gothic",
        bytes: b"\x82\xa0\x82\xa2",
        text: "あい",
    };
    let chinese = FontSample {
        page: 936,
        charset: 0x86,
        face: "SimSun",
        bytes: b"\xd6\xd0\xb9\xfa",
        text: "中国",
    };
    for body in [
        japanese,
        chinese,
        FontSample {
            page: 949,
            charset: 0x81,
            face: "Gulim",
            bytes: b"\xc7\xd1\xb1\xdb",
            text: "한글",
        },
        FontSample {
            page: 950,
            charset: 0x88,
            face: "MingLiU",
            bytes: b"\xba\x7e\xa6\x72",
            text: "漢字",
        },
        FontSample {
            page: 1251,
            charset: 0xcc,
            face: "Arial Cyr",
            bytes: b"\xcf\xf0\xe8\xe2\xe5\xf2",
            text: "Привет",
        },
        FontSample {
            page: 1250,
            charset: 0xee,
            face: "Arial CE",
            bytes: b"\x8a\x9d\xe1va",
            text: "Šťáva",
        },
    ] {
        let other = if body.page == japanese.page {
            chinese
        } else {
            japanese
        };
        // A Western document, a different multibyte document, and a
        // matching document and font code page.
        for title in [latin, other, body] {
            for (name, stream, slide) in [
                ("../../test-data/govdocs1/ppt/435894.ppt", "PP40", 1),
                (
                    "../../test-data/govdocs1/ppt/405073.ppt",
                    "PowerPoint Document",
                    2,
                ),
            ] {
                let bytes = changed_stream_with_page(name, stream, Some(title.page), |s| {
                    // Patch lfCharSet, the face name, the first text bytes
                    // and the first character run's font index in each box.
                    if stream == "PP40" {
                        title.install(s, 20222, 7401, 7495, 1);
                        body.install(s, 20288, 7621, 7701, 2);
                    } else {
                        title.install(s, 1053, 9053, 9125, 0);
                        body.install(s, 1177, 9661, 9879, 1);
                    }
                });
                assert_font_samples(bytes, slide, title, body);
            }
        }
    }
}

fn assert_font_samples(bytes: Vec<u8>, slide: usize, title: FontSample, body: FontSample) {
    let file = litchi_ops::open_bytes(bytes).unwrap();
    let check = |text: &str| {
        for sample in [title, body] {
            assert!(
                text.contains(sample.text),
                "{} in {}",
                sample.face,
                title.page
            );
        }
    };
    check(&file.text().unwrap());
    for (shape, sample) in [(1, title), (2, body)] {
        let path = format!("/slide[{slide}]/shape[{shape}]/paragraph[1]/run[1]");
        let run = file.get(&path).unwrap();
        let view = serde_json::to_value(run.view()).unwrap();
        assert_eq!(view["format"]["font.latin"], sample.face);
        assert!(
            view["text"].as_str().unwrap().starts_with(sample.text),
            "{path} {view}"
        );
    }
    #[cfg(feature = "markdown")]
    {
        use litchi_markdown::ToMarkdown as _;
        check(&file.to_markdown().unwrap());
    }
    #[cfg(all(feature = "conversion", feature = "odp"))]
    for target in [litchi_core::FileFormat::Pptx, litchi_core::FileFormat::Odp] {
        let output = file.convert_to(target).unwrap().output;
        check(&litchi_ops::open_bytes(output).unwrap().text().unwrap());
    }
}
