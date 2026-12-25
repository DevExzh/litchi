//! Byte-exact goldens for the fresh PPT writer's text and drawing paths.
//!
//! The fixtures cover ASCII, Latin-1, CJK and supplementary-plane text, empty
//! and very long text, text interactions, rich text, tables, pictures,
//! comments, transitions, timings, per-slide header/footer records, notes
//! (through `save`), and representative writer shapes.

use litchi_core::validation::EvidenceDigest;
use litchi_ppt::writer::text_format::{Paragraph, TextRun};
use litchi_ppt::writer::{Builder, Hyperlink, SlideComment, SlideTiming, Table};
use litchi_ppt::{
    AdvanceMode, HeaderFooter, HeaderFooterOptions, HeaderFooterScope, Interaction,
    InteractionAction, InteractionJump, InteractionLinkTarget, InteractionTrigger, TextInteraction,
    TextRange, TransitionInfo, TransitionSpeed, TransitionType,
};
use std::io::Cursor;

fn repeat_to(seed: &str, bytes: usize) -> String {
    let mut text = String::with_capacity(bytes + seed.len());
    while text.len() < bytes {
        text.push_str(seed);
    }
    text
}

fn written(mut writer: Builder) -> Vec<u8> {
    let mut output = Cursor::new(Vec::new());
    litchi_ppt::raw::encode(&mut writer, &mut output).unwrap();
    output.into_inner()
}

fn ascii_text_boxes() -> Vec<u8> {
    let mut writer = Builder::new();
    let first = writer.add_slide().unwrap();
    writer.add_textbox(first, 10, 10, 200, 40, "").unwrap();
    writer.add_textbox(first, 10, 60, 200, 40, "a").unwrap();
    writer
        .add_textbox(first, 10, 110, 200, 40, "Plain ASCII text box")
        .unwrap();
    writer
        .add_textbox(
            first,
            10,
            160,
            200,
            40,
            "two\rparagraphs\x0bwith a line break",
        )
        .unwrap();
    let second = writer.add_slide().unwrap();
    writer
        .add_textbox(
            second,
            10,
            10,
            400,
            300,
            &repeat_to("ascii payload ", 40_000),
        )
        .unwrap();
    writer
        .add_textbox(
            second,
            10,
            320,
            400,
            100,
            &repeat_to("beyond 64 KiB ", 70_001),
        )
        .unwrap();
    written(writer)
}

fn unicode_text_boxes() -> Vec<u8> {
    let mut writer = Builder::new();
    let slide = writer.add_slide().unwrap();
    writer
        .add_textbox(slide, 10, 10, 200, 40, "Latin-1: àéîõüçñ ß ÿ")
        .unwrap();
    writer
        .add_textbox(slide, 10, 60, 200, 40, "CJK: 漢字かなカナ한국어")
        .unwrap();
    writer.add_textbox(slide, 10, 110, 200, 40, "😀").unwrap();
    writer
        .add_textbox(
            slide,
            10,
            160,
            200,
            40,
            "\u{80}\u{7ff}\u{800}\u{ffff}\u{10000}\u{10ffff}",
        )
        .unwrap();
    let long = writer.add_slide().unwrap();
    writer
        .add_textbox(
            long,
            10,
            10,
            400,
            300,
            &repeat_to("混合 mixed ✓ 😀 text ", 90_000),
        )
        .unwrap();
    written(writer)
}

fn text_interactions() -> Vec<u8> {
    let mut writer = Builder::new();
    let slide = writer.add_slide().unwrap();
    writer.add_textbox(slide, 10, 10, 240, 40, "A😀BC").unwrap();
    let hyperlink_id = writer.add_hyperlink(Hyperlink::url("https://example.invalid/text"));
    writer
        .set_last_shape_text_hyperlink(slide, TextRange::new(1, 3).unwrap(), hyperlink_id)
        .unwrap();
    let hover = TextInteraction::new(
        TextRange::new(3, 5).unwrap(),
        Interaction::new(
            InteractionTrigger::MouseOver,
            InteractionAction::RunProgram,
            InteractionLinkTarget::OtherFile,
        )
        .with_macro_name("viewer.exe")
        .unwrap(),
    )
    .unwrap();
    writer
        .set_last_shape_text_interaction(slide, hover)
        .unwrap();
    let mut shape_action = Interaction::new(
        InteractionTrigger::Click,
        InteractionAction::Jump,
        InteractionLinkTarget::NextSlide,
    );
    shape_action.jump = InteractionJump::NextSlide;
    writer
        .set_last_shape_interaction(slide, shape_action)
        .unwrap();
    writer
        .add_textbox(slide, 10, 60, 240, 40, "ascii with a link")
        .unwrap();
    let ascii_link = writer.add_hyperlink(Hyperlink::url("https://example.invalid/ascii"));
    writer
        .set_last_shape_text_hyperlink(slide, TextRange::new(0, 5).unwrap(), ascii_link)
        .unwrap();
    writer
        .add_rich_textbox(
            slide,
            10,
            110,
            240,
            60,
            vec![
                Paragraph::with_runs(vec![TextRun::new("Hi😀").bold(), TextRun::new(" plain")]),
                Paragraph::new("there"),
            ],
        )
        .unwrap();
    written(writer)
}

fn fixture_png() -> Vec<u8> {
    std::fs::read(
        std::path::PathBuf::from(env!("CARGO_MANIFEST_DIR"))
            .join("../../test-data/images/png/lena.png"),
    )
    .unwrap()
}

fn footer(text: &str) -> HeaderFooter {
    HeaderFooter {
        scope: HeaderFooterScope::PresentationSlides,
        options: HeaderFooterOptions {
            show_footer: true,
            ..HeaderFooterOptions::default()
        },
        user_date: None,
        header: None,
        footer: Some(text.to_string()),
        placeholder_display: None,
    }
}

fn mixed_slide_children() -> Vec<u8> {
    let mut writer = Builder::new();
    let first = writer.add_slide().unwrap();
    writer.add_rectangle(first, 20, 20, 100, 50).unwrap();
    writer
        .add_textbox(first, 20, 80, 300, 40, "Next to a table 表")
        .unwrap();
    let mut table = Table::new(2, 2).unwrap();
    table.set_cell_text(0, 0, "A1").unwrap();
    table.set_cell_text(0, 1, "漢字").unwrap();
    table.set_cell_text(1, 0, "😀").unwrap();
    table.set_cell_text(1, 1, "").unwrap();
    writer.add_table(first, 40, 200, table).unwrap();
    writer
        .add_picture(first, 400, 20, 120, 120, fixture_png())
        .unwrap();
    writer
        .add_comment(first, SlideComment::new("Alice 😀", "Great slide", 10, 20))
        .unwrap();
    writer
        .set_slide_transition(
            first,
            TransitionInfo::with_type(TransitionType::Dissolve)
                .with_speed(TransitionSpeed::Slow)
                .with_advance_mode(AdvanceMode::Automatic)
                .with_advance_time(3000),
        )
        .unwrap();
    writer
        .set_slide_header_footer(first, footer("Slide footer 页脚"))
        .unwrap();
    let second = writer.add_slide().unwrap();
    writer
        .add_textbox(second, 20, 20, 300, 40, "Timed slide")
        .unwrap();
    writer
        .set_slide_timing(second, SlideTiming::default())
        .unwrap();
    writer.add_slide().unwrap();
    written(writer)
}

#[test]
fn slide_show_and_header_records_precede_the_drawing() {
    use litchi_ppt::RecordType::{HeadersFooters, PPDrawing, SSSlideInfoAtom, SlideAtom};
    let package = litchi_ppt::Package::from_bytes(&mixed_slide_children()).unwrap();
    let presentation = package.presentation().unwrap();
    for (position, prefix) in [
        &[SlideAtom, SSSlideInfoAtom, HeadersFooters, PPDrawing][..],
        &[SlideAtom, SSSlideInfoAtom, PPDrawing],
        &[SlideAtom, PPDrawing],
    ]
    .into_iter()
    .enumerate()
    {
        let slide = presentation.slide_at(position).unwrap().unwrap();
        let kinds = slide.record().children.iter().map(|r| r.record_type);
        assert!(kinds.take(prefix.len()).eq(prefix.iter().copied()));
    }
}

static NEXT_FILE: std::sync::atomic::AtomicUsize = std::sync::atomic::AtomicUsize::new(0);

fn saved_with_notes() -> Vec<u8> {
    let mut writer = Builder::new();
    let first = writer.add_slide().unwrap();
    writer
        .add_textbox(first, 10, 10, 300, 40, "Slide with notes 😀")
        .unwrap();
    writer.set_slide_notes(first, "Speaker notes 漢字").unwrap();
    let second = writer.add_slide().unwrap();
    writer
        .add_textbox(second, 10, 10, 300, 40, &repeat_to("saved ", 5_000))
        .unwrap();
    let path = std::env::temp_dir().join(format!(
        "litchi-ppt-text-golden-{}-{}.ppt",
        std::process::id(),
        NEXT_FILE.fetch_add(1, std::sync::atomic::Ordering::Relaxed)
    ));
    writer.build().unwrap().save(&path).unwrap();
    let bytes = std::fs::read(&path).unwrap();
    std::fs::remove_file(&path).unwrap();
    bytes
}

fn harness_shape(slides: usize, boxes: usize, payload: Option<usize>) -> Vec<u8> {
    let mut writer = Builder::new();
    for slide_number in 0..slides {
        let slide = writer.add_slide().unwrap();
        for box_number in 0..boxes {
            let mut text = format!(
                "litchi-perf-baseline-ppt-v1-{slide_number:03}-{box_number:05}-000 deterministic payload"
            );
            if let Some(length) = payload {
                while text.len() < length {
                    text.push_str("litchi-perf-baseline-payload-heavy-v1 ");
                }
                text.truncate(length);
            }
            let x = 36 + i32::try_from(box_number % 3).unwrap() * 180;
            let y = 36 + i32::try_from(box_number / 3).unwrap() * 90;
            writer.add_textbox(slide, x, y, 144, 54, &text).unwrap();
        }
    }
    written(writer)
}

fn harness_tiny() -> Vec<u8> {
    harness_shape(1, 2, None)
}

fn harness_large() -> Vec<u8> {
    harness_shape(12, 12, None)
}

fn harness_payload_heavy() -> Vec<u8> {
    harness_shape(16, 8, Some(40_000))
}

#[test]
fn fresh_ppt_writer_text_paths_match_the_pinned_goldens() {
    // The digests include the unused directory entries, whose sibling and
    // child IDs fresh output writes as NOSTREAM.
    let fixtures: [(&str, fn() -> Vec<u8>, &str); 9] = [
        (
            "ascii_text_boxes",
            ascii_text_boxes,
            "3b660ce4766cda53f2ae94ec49454b8470666da3160d528d0fdc7e8949ad8973",
        ),
        (
            "unicode_text_boxes",
            unicode_text_boxes,
            "51376ad870727d6ae8019487d4ab8ddce6194cb700f79d83c4b7728f05366b2b",
        ),
        (
            "text_interactions",
            text_interactions,
            "5397d868b95aef16850440de168aef584f41af8e99722687b25524a930ad29b7",
        ),
        (
            "mixed_slide_children",
            mixed_slide_children,
            "50a174dfbd72e10c75c2cd54f076abe461c204bd13eb6e853244ce0c5ef50dda",
        ),
        (
            "saved_with_notes",
            saved_with_notes,
            "e8e74e0874b64ff2da68ff9b6fa4b5df43a9598b8279b20653d251519158c321",
        ),
        (
            "harness_tiny",
            harness_tiny,
            "67941848cbfc3ddc638d65231483e68db14cd8496827ed231723bc4039cee4e5",
        ),
        (
            "harness_large",
            harness_large,
            "3d5e86e49300f52d39f7dfc11ca139c496f31e625b0553bd27eaaf1df146e194",
        ),
        (
            "harness_payload_heavy",
            harness_payload_heavy,
            "5ba816ed0a55fc3ba133e20dfcd406a4147751df024d7d91e5435fa802f7933e",
        ),
        (
            "empty_presentation",
            || written(Builder::new()),
            "c871523c29e2346a0307e57b74786c9dbbd37700184e13e0897675a6688cac21",
        ),
    ];
    let mut mismatches = Vec::new();
    for (name, build, expected) in fixtures {
        let first = build();
        assert_eq!(first, build(), "{name} is not deterministic");
        let actual = EvidenceDigest::of(&first).to_string();
        if actual != expected {
            mismatches.push(format!("{name}: {actual} ({} bytes)", first.len()));
        }
    }
    assert!(
        mismatches.is_empty(),
        "digest mismatches:\n{}",
        mismatches.join("\n")
    );
}

/// Writing the same writer twice gives the same bytes, and a refused write
/// leaves the destination untouched even though slide records are now
/// assembled in place.
#[test]
fn a_writer_written_twice_writes_the_same_bytes_and_a_refusal_writes_nothing() {
    let mut writer = Builder::new();
    let slide = writer.add_slide().unwrap();
    writer
        .add_textbox(slide, 10, 10, 300, 40, &repeat_to("twice ✓ ", 50_000))
        .unwrap();
    let mut first = Cursor::new(Vec::new());
    litchi_ppt::raw::encode(&mut writer, &mut first).unwrap();
    let mut second = Cursor::new(Vec::new());
    litchi_ppt::raw::encode(&mut writer, &mut second).unwrap();
    assert_eq!(first.get_ref(), second.get_ref());

    // A later slide is refused while it is being assembled: its drawing is
    // already in the stream when the over-long comment author is rejected.
    let refused = writer.add_slide().unwrap();
    writer
        .add_textbox(refused, 10, 10, 100, 40, &repeat_to("in place ", 20_000))
        .unwrap();
    writer
        .add_comment(refused, SlideComment::new(&"a".repeat(60), "text", 1, 1))
        .unwrap();
    let mut output = Cursor::new(vec![0xA5; 16]);
    let error = litchi_ppt::raw::encode(&mut writer, &mut output).unwrap_err();
    assert!(error.to_string().contains("comment"), "{error}");
    assert_eq!(output.into_inner(), vec![0xA5; 16]);
}
