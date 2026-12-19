//! Character runs and text hyperlinks through the canonical primary edit.

use litchi_ppt::Package;
use litchi_ppt::hyperlink::{Click, Target};
use litchi_ppt::package::edit::{Position, Target as ShapeTarget};
use litchi_ppt::text_edit::{RunFormat, TextRuns};
use std::path::PathBuf;

fn fixture(path: &str) -> Vec<u8> {
    let path = PathBuf::from(env!("CARGO_MANIFEST_DIR"))
        .join("../../test-data")
        .join(path);
    std::fs::read(path).expect("PPT fixture")
}

fn runs(package: &Package, slide: usize, shape: usize) -> TextRuns {
    let presentation = package.presentation().unwrap();
    let selected = presentation.slide_at(slide).unwrap().unwrap();
    let id = selected.shapes().unwrap()[shape].id();
    selected.shape_text_runs(id).unwrap().expect("text body")
}

fn built() -> Vec<u8> {
    let mut writer = litchi_ppt::writer::Builder::new();
    let slide = writer.add_slide().unwrap();
    writer
        .add_textbox(slide, 10, 10, 400, 60, "Hello brave new world")
        .unwrap();
    writer.add_slide().unwrap();
    let mut output = std::io::Cursor::new(Vec::new());
    litchi_ppt::raw::encode(&mut writer, &mut output).unwrap();
    output.into_inner()
}

#[test]
fn powerpoint_runs_read_with_their_formatting() {
    let deck = Package::from_bytes(&fixture("ole/ppt/SampleShow.ppt")).unwrap();
    let presentation = deck.presentation().unwrap();
    let slide = presentation.slide_at(0).unwrap().unwrap();
    let mut seen_italic = false;
    for shape in slide.shapes().unwrap().iter() {
        let Some(body) = slide.shape_text_runs(shape.id()).unwrap() else {
            continue;
        };
        let units = body.text().encode_utf16().count();
        assert_eq!(
            body.runs().iter().map(|run| run.length).sum::<usize>(),
            units + 1
        );
        seen_italic |= body
            .runs()
            .iter()
            .any(|run| run.format.font_style().is_some_and(|style| style.italic()));
    }
    assert!(seen_italic);
}

#[test]
fn run_format_splits_runs_and_round_trips() {
    let source_bytes = built();
    let source = Package::from_bytes(&source_bytes).unwrap();
    let before = runs(&source, 0, 0);
    let target = ShapeTarget::new(Position::new(0), Position::new(0));
    let format = RunFormat {
        bold: Some(true),
        size: Some(28),
        color: Some([0x1F, 0x4E, 0x79]),
        ..RunFormat::default()
    };
    let mut edit = source.edit().unwrap();
    edit.set_run_format(target, 6, 5, &format).unwrap();
    let commit = edit.commit().unwrap();
    let published = Package::from_bytes(&commit.package().to_bytes().unwrap()).unwrap();
    let after = runs(&published, 0, 0);
    assert_eq!(after.text(), before.text());
    let bold = after
        .runs()
        .iter()
        .find(|run| run.start == 6)
        .expect("split at the range start");
    assert_eq!(bold.length, 5);
    assert!(bold.format.font_style().unwrap().bold());
    assert_eq!(bold.format.font_size(), Some(28));
    let color = bold.format.color().unwrap();
    assert_eq!((color.red, color.green, color.blue), (0x1F, 0x4E, 0x79));
    assert!(
        after
            .runs()
            .iter()
            .filter(|run| run.start != 6)
            .all(|run| run.format.font_style().is_none_or(|style| !style.bold()))
    );
    assert_eq!(
        commit
            .package()
            .apply(&commit.patch().inverse())
            .unwrap()
            .into_package()
            .to_bytes()
            .unwrap(),
        source_bytes
    );

    // Applying the same format again is an exact no-op.
    let mut edit = published.edit().unwrap();
    edit.set_run_format(target, 6, 5, &format).unwrap();
    assert!(edit.commit().unwrap().patch().is_noop());
    // A range past the text is refused.
    let mut edit = source.edit().unwrap();
    assert!(edit.set_run_format(target, 20, 9, &format).is_err());
}

#[test]
fn outline_placeholder_runs_are_formatted_in_the_slide_list() {
    let source = Package::from_bytes(&fixture("ole/ppt/SampleShow.ppt")).unwrap();
    let title = runs(&source, 0, 0);
    let mut edit = source.edit().unwrap();
    edit.set_run_format(
        ShapeTarget::new(Position::new(0), Position::new(0)),
        0,
        3,
        &RunFormat {
            underline: Some(true),
            ..RunFormat::default()
        },
    )
    .unwrap();
    let published =
        Package::from_bytes(&edit.commit().unwrap().package().to_bytes().unwrap()).unwrap();
    let after = runs(&published, 0, 0);
    assert_eq!(after.text(), title.text());
    let first = &after.runs()[0];
    assert_eq!((first.start, first.length), (0, 3));
    assert!(first.format.font_style().unwrap().underline());
}

#[test]
fn text_hyperlinks_add_and_remove() {
    let source_bytes = built();
    let source = Package::from_bytes(&source_bytes).unwrap();
    let target = ShapeTarget::new(Position::new(0), Position::new(0));
    let click = Click {
        target: Target::Url("https://example.com/brave".into()),
        tooltip: None,
    };
    let mut edit = source.edit().unwrap();
    edit.set_text_hyperlink(target, 6, 5, Some(&click)).unwrap();
    let jump = Click {
        target: Target::Slide(Position::new(1)),
        tooltip: Some("Next".into()),
    };
    edit.set_text_hyperlink(target, 12, 3, Some(&jump)).unwrap();
    let commit = edit.commit().unwrap();
    let published = Package::from_bytes(&commit.package().to_bytes().unwrap()).unwrap();
    let body = runs(&published, 0, 0);
    let presentation = published.presentation().unwrap();
    let links = body
        .links()
        .iter()
        .map(|link| {
            (
                link.start,
                link.end,
                presentation.resolve_click(&link.interaction).unwrap(),
            )
        })
        .collect::<Vec<_>>();
    assert_eq!(links, [(6, 11, Some(click.clone())), (12, 15, Some(jump))]);
    // Overlapping another link is refused; removal drops the pair.
    let mut edit = published.edit().unwrap();
    assert!(edit.set_text_hyperlink(target, 8, 6, Some(&click)).is_err());
    let mut edit = published.edit().unwrap();
    edit.set_text_hyperlink(target, 6, 5, None).unwrap();
    let removed = edit.commit().unwrap();
    assert_eq!(runs(removed.package(), 0, 0).links().len(), 1);
}

#[test]
fn outline_text_hyperlinks_are_read() {
    let deck = Package::from_bytes(&fixture("poi/test-data/slideshow/WithLinks.ppt")).unwrap();
    let presentation = deck.presentation().unwrap();
    let mut urls = Vec::new();
    for slide in presentation.slides().unwrap() {
        for shape in slide.shapes().unwrap().iter() {
            if let Some(body) = slide.shape_text_runs(shape.id()).unwrap() {
                for link in body.links() {
                    if let Some(Click {
                        target: Target::Url(url),
                        ..
                    }) = presentation.resolve_click(&link.interaction).unwrap()
                    {
                        urls.push(url);
                    }
                }
            }
        }
    }
    assert!(
        urls.contains(&"http://jakarta.apache.org/poi/".to_owned()),
        "{urls:?}"
    );
}

#[test]
fn formatting_preserves_utf16_boundaries_and_replays_both_record_edits() {
    use litchi_ppt::slide_order::DrawingChange;
    use litchi_ppt::text_edit::{ParagraphFormat, TextStyle};
    use litchi_ppt::text_run::ParagraphAlignment;

    let target = ShapeTarget::new(Position::new(0), Position::new(0));
    let package = Package::from_bytes(&built()).unwrap();
    let mut seed = package.edit().unwrap();
    seed.set_shape_text(target, "A📊\rSecond").unwrap();
    let source = seed.commit().unwrap().into_package();
    let before = source.to_bytes().unwrap();
    let paragraph = TextStyle {
        paragraph: ParagraphFormat {
            alignment: Some(ParagraphAlignment::Right),
            ..Default::default()
        },
        ..Default::default()
    };
    let raised = TextStyle {
        baseline: Some(20),
        ..Default::default()
    };
    let paint = [
        DrawingChange::Name("Revenue".into()),
        DrawingChange::Fill(Some([1, 2, 3])),
    ];
    let mut edit = source.edit().unwrap();
    assert!(edit.set_text_style(target, None, 0..3, &paragraph).is_err());
    assert!(edit.set_text_style(target, None, 2..3, &raised).is_err());
    assert!(
        edit.set_drawing(
            target,
            None,
            &[
                paint[0].clone(),
                DrawingChange::Description("bad\0value".into())
            ]
        )
        .is_err()
    );
    assert!(edit.commit().unwrap().patch().is_noop());

    let mut edit = source.edit().unwrap();
    edit.set_text_style(target, None, 0..4, &paragraph).unwrap();
    edit.set_text_style(target, None, 1..3, &raised).unwrap();
    edit.set_drawing(target, None, &paint).unwrap();
    let commit = edit.commit().unwrap();
    let published = source.apply(commit.patch()).unwrap().into_package();
    let body = runs(&published, 0, 0);
    assert_eq!(body.text(), "A📊\rSecond");
    assert_eq!(
        body.runs()
            .iter()
            .find(|r| r.start == 1)
            .unwrap()
            .format
            .position(),
        Some(20)
    );
    assert_eq!(
        body.paragraph_style_at(0).unwrap().1.text_alignment(),
        Some(ParagraphAlignment::Right)
    );
    assert_ne!(
        body.paragraph_style_at(4).unwrap().1.text_alignment(),
        Some(ParagraphAlignment::Right)
    );
    assert_eq!(
        published
            .apply(&commit.patch().inverse())
            .unwrap()
            .into_package()
            .to_bytes()
            .unwrap(),
        before
    );
}

#[test]
fn placeholder_rename_only_changes_the_local_officeart_name() {
    use litchi_ppt::odraw::prop::Id;
    use litchi_ppt::slide_order::DrawingChange;

    let target = ShapeTarget::new(Position::new(0), Position::new(0));
    for (path, existing) in [
        ("ole/ppt/SampleShow.ppt", Some("The Title")),
        ("poi/test-data/slideshow/basic_test_ppt_file.ppt", None),
    ] {
        let package = Package::from_bytes(&fixture(path)).unwrap();
        let before = package.presentation().unwrap();
        let original = before.slide_at(0).unwrap().unwrap();
        assert_eq!(original.shapes().unwrap()[0].name(), existing);
        let name = "市場 📊";
        let changes = [DrawingChange::Name(name.into())];
        let mut edit = package.edit().unwrap();
        edit.set_drawing(target, None, &changes).unwrap();
        let bytes = edit.commit().unwrap().into_package().to_bytes().unwrap();
        let reopened = Package::from_bytes(&bytes).unwrap();
        let after = reopened.presentation().unwrap();
        let slide = after.slide_at(0).unwrap().unwrap();
        let title = &slide.shapes().unwrap()[0];
        assert_eq!(title.name(), Some(name));
        assert_eq!(title.id(), original.shapes().unwrap()[0].id());
        assert_eq!(
            slide.placeholder_atoms().unwrap(),
            original.placeholder_atoms().unwrap()
        );
        assert_eq!(slide.layout(), original.layout());

        let drawing = slide.officeart_drawing().unwrap().unwrap();
        let props = drawing
            .shapes()
            .iter()
            .find(|s| s.id() == title.id())
            .unwrap()
            .props();
        let data: Vec<_> = name
            .encode_utf16()
            .chain([0])
            .flat_map(u16::to_le_bytes)
            .collect();
        assert_eq!(props.get_binary(Id::GroupName), Some(data.as_slice()));
        assert_eq!(
            props
                .iter()
                .find(|p| p.id() == Id::GroupName)
                .unwrap()
                .raw_opid(),
            if existing.is_some() { 0xc380 } else { 0x8380 }
        );

        let old = before.masters().unwrap();
        let new = after.masters().unwrap();
        assert_eq!(old.main()[0].record(), new.main()[0].record());
        assert_eq!(old.notes().unwrap().record(), new.notes().unwrap().record());
        let notes = slide.speaker_notes().unwrap().unwrap().shapes().unwrap();
        let old_notes = original.speaker_notes().unwrap().unwrap().shapes().unwrap();
        assert!(!notes.is_empty());
        assert!(
            notes
                .iter()
                .map(|s| s.name())
                .eq(old_notes.iter().map(|s| s.name()))
        );
        assert_eq!(
            before.slide_at(1).unwrap().unwrap().record(),
            after.slide_at(1).unwrap().unwrap().record()
        );

        let mut repeat = reopened.edit().unwrap();
        repeat.set_drawing(target, None, &changes).unwrap();
        assert!(repeat.commit().unwrap().patch().is_noop());
    }
}

#[test]
fn placeholder_name_limit_counts_utf16_units_and_refuses_atomically() {
    use litchi_ppt::package::edit::Error as EditError;
    use litchi_ppt::slide_order::{DrawingChange, Error, Refusal};

    let target = ShapeTarget::new(Position::new(0), Position::new(0));
    let source = Package::from_bytes(&fixture("ole/ppt/SampleShow.ppt")).unwrap();
    let mut edit = source.edit().unwrap();
    let name = format!("{}A", "📊".repeat(16383));
    for invalid in ["", "A\tB", &format!("{name}B")] {
        let changes = [
            DrawingChange::Description("Discard".into()),
            DrawingChange::Name(invalid.into()),
        ];
        assert!(matches!(
            edit.set_drawing(target, None, &changes),
            Err(EditError::Native(Error::Refused(
                Refusal::InvalidElementValue { .. }
            )))
        ));
        assert_eq!(edit.operation_count(), 0);
    }
    edit.set_drawing(target, None, &[DrawingChange::Name(name.clone())])
        .unwrap();
    let bytes = edit.commit().unwrap().into_package().to_bytes().unwrap();
    let package = Package::from_bytes(&bytes).unwrap();
    let reader = package.presentation().unwrap();
    let slide = reader.slide_at(0).unwrap().unwrap();
    assert_eq!(slide.shapes().unwrap()[0].name(), Some(name.as_str()));
}
