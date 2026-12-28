//! Bounded views: `File::view_with`, `File::view_json_with` and
//! `File::view_to_with` with typed `view::Options` on DOCX, XLSX and PPTX.

#![cfg(all(feature = "docx", feature = "xlsx", feature = "pptx"))]
#![allow(clippy::expect_used, clippy::unwrap_used, reason = "test assertions")]

use litchi_core::FileFormat;
use litchi_ops::keys;
use litchi_ops::value::Length;
use litchi_ops::view::{Column, Mode, Options, SheetRange};
use litchi_ops::{Code, ElementKind, File, NewNode, create, props};

fn docx(paragraphs: usize) -> File {
    let mut file = create(FileFormat::Docx).unwrap();
    for index in 1..=paragraphs {
        file = file
            .add(
                "/body",
                NewNode::new(ElementKind::Paragraph)
                    .prop(keys::paragraph::TEXT, format!("paragraph {index}")),
            )
            .unwrap()
            .into_file();
    }
    file
}

fn xlsx() -> File {
    let mut file = create(FileFormat::Xlsx).unwrap();
    for row in 1..=5 {
        for column in ["A", "B", "C"] {
            file = file
                .set(
                    format!("/sheet[1]/{column}{row}").as_str(),
                    props! { keys::cell::VALUE => format!("{column}{row}v") },
                )
                .unwrap();
        }
    }
    file
}

fn lines(text: &str) -> Vec<&str> {
    text.lines().filter(|line| !line.is_empty()).collect()
}

#[test]
fn a_docx_text_view_pages_by_line() {
    let file = docx(5);
    let full = file.view(Mode::Text).unwrap();
    assert_eq!(
        file.view_with(Mode::Text, &Options::default()).unwrap(),
        full
    );
    let all = lines(&full);
    assert!(all.len() >= 5, "{full}");

    let page = Options::builder().start(2).end(3).build().unwrap();
    let paged = file.view_with(Mode::Text, &page).unwrap();
    assert_eq!(lines(&paged), all[1..3], "{paged}");

    let capped = Options::builder().max_lines(2).build().unwrap();
    let shown = file.view_with(Mode::Text, &capped).unwrap();
    assert!(
        shown.starts_with(&format!("{}\n{}", all[0], all[1])),
        "{shown}"
    );
    assert!(!shown.contains(all[2]), "{shown}");

    let mut sink = String::new();
    file.view_to_with(Mode::Text, &page, &mut sink).unwrap();
    assert_eq!(sink, paged);
    let json = serde_json::to_string(&file.view_json_with(Mode::Text, &page).unwrap()).unwrap();
    assert!(
        json.contains("paragraph 2") && !json.contains("paragraph 1\""),
        "{json}"
    );

    // Columns and ranges select worksheet cells.
    let cells = Options::builder()
        .columns([Column::from_letters("A").unwrap()])
        .build()
        .unwrap();
    assert_eq!(
        file.view_with(Mode::Text, &cells).unwrap_err().code(),
        Code::InvalidArgument
    );
}

#[test]
fn an_xlsx_text_view_selects_rows_columns_and_ranges() {
    let file = xlsx();
    let full = file.view(Mode::Text).unwrap();
    assert!(full.contains("A1v") && full.contains("C5v"), "{full}");

    let rows = Options::builder().start(2).end(3).build().unwrap();
    let shown = file.view_with(Mode::Text, &rows).unwrap();
    assert!(shown.contains("A2v") && shown.contains("C3v"), "{shown}");
    assert!(!shown.contains("A1v") && !shown.contains("A4v"), "{shown}");

    let columns = Options::builder()
        .columns([Column::from_letters("B").unwrap()])
        .build()
        .unwrap();
    let shown = file.view_with(Mode::Text, &columns).unwrap();
    assert!(shown.contains("B1v") && shown.contains("B5v"), "{shown}");
    assert!(!shown.contains("A1v") && !shown.contains("C1v"), "{shown}");

    let sheet = full
        .lines()
        .find_map(|line| line.strip_prefix("=== Sheet: "))
        .and_then(|line| line.strip_suffix(" ==="))
        .expect("a sheet header");
    let range = Options::builder()
        .range(SheetRange::parse(&format!("'{sheet}'!B2:C3")).unwrap())
        .build()
        .unwrap();
    let shown = file.view_with(Mode::Text, &range).unwrap();
    assert!(shown.contains("B2v") && shown.contains("C3v"), "{shown}");
    assert!(
        !shown.contains("A2v") && !shown.contains("B1v") && !shown.contains("B4v"),
        "{shown}"
    );

    let capped = Options::builder().max_lines(1).build().unwrap();
    let shown = file.view_with(Mode::Text, &capped).unwrap();
    assert!(shown.contains("A1v") && !shown.contains("A2v"), "{shown}");
}

#[test]
fn a_pptx_text_view_pages_by_slide() {
    let mut file = create(FileFormat::Pptx).unwrap();
    for index in 1..=3 {
        let added = file
            .add(
                "/",
                NewNode::new(ElementKind::Slide).prop(keys::slide::LAYOUT, "Blank"),
            )
            .unwrap();
        let slide = added.path.to_string();
        file = added
            .file
            .add(
                slide.as_str(),
                NewNode::new(ElementKind::Shape)
                    .prop(keys::shape::WIDTH, Length::from_emu(1_828_800))
                    .prop(keys::shape::HEIGHT, Length::from_emu(914_400))
                    .prop(keys::shape::TEXT, format!("slide text {index}")),
            )
            .unwrap()
            .into_file();
    }
    let full = file.view(Mode::Text).unwrap();
    for index in 1..=3 {
        assert!(full.contains(&format!("slide text {index}")), "{full}");
    }
    let second = Options::builder().start(2).end(2).build().unwrap();
    let shown = file.view_with(Mode::Text, &second).unwrap();
    assert!(shown.contains("slide text 2"), "{shown}");
    assert!(
        !shown.contains("slide text 1") && !shown.contains("slide text 3"),
        "{shown}"
    );
    let capped = Options::builder().max_lines(1).build().unwrap();
    let shown = file.view_with(Mode::Text, &capped).unwrap();
    assert!(
        shown.contains("slide text 1") && !shown.contains("slide text 2"),
        "{shown}"
    );
    let range = Options::builder()
        .range(SheetRange::parse("Sheet1!A1").unwrap())
        .build()
        .unwrap();
    assert_eq!(
        file.view_with(Mode::Text, &range).unwrap_err().code(),
        Code::InvalidArgument
    );
}

#[cfg(feature = "rtf")]
#[test]
fn a_legacy_text_renderer_applies_line_bounds() {
    let file = litchi_ops::open_bytes(br"{\rtf1 Hello\par World}".to_vec()).unwrap();
    assert!(file.view_with(Mode::Text, &Options::default()).is_ok());
    let page = Options::builder().start(2).build().unwrap();
    assert_eq!(file.view_with(Mode::Text, &page).unwrap(), "World\n");
}

#[cfg(feature = "rtf")]
#[test]
fn a_sink_error_on_the_last_selected_line_is_not_swallowed() {
    struct Rejecting {
        output: String,
    }

    impl std::fmt::Write for Rejecting {
        fn write_str(&mut self, text: &str) -> std::fmt::Result {
            if text.contains("World") {
                return Err(std::fmt::Error);
            }
            self.output.push_str(text);
            Ok(())
        }
    }

    let file = litchi_ops::open_bytes(br"{\rtf1 Hello\par World}".to_vec()).unwrap();
    let page = Options::builder().start(1).end(2).build().unwrap();
    let mut sink = Rejecting {
        output: String::new(),
    };
    let error = file
        .view_to_with(Mode::Text, &page, &mut sink)
        .expect_err("the final selected line must report a sink error");
    assert_eq!(error.code(), Code::IoError);
    assert!(sink.output.contains("Hello"), "{}", sink.output);
}

#[test]
fn the_issues_view_renders_the_validation_report() {
    use litchi_ops::capabilities::Capabilities;

    let file = docx(3);
    let validation = file.validate().unwrap();
    let text = file.view(Mode::Issues).unwrap();
    let summary = text.lines().next().unwrap();
    assert!(summary.starts_with("Validation: "), "{text}");
    assert!(
        summary.contains(&format!("{} issues", validation.report().issues().len())),
        "{text}"
    );
    assert_eq!(
        text.lines().count(),
        1 + validation.report().issues().len(),
        "{text}"
    );
    let json = serde_json::to_value(file.view_json(Mode::Issues).unwrap()).unwrap();
    assert_eq!(json, serde_json::to_value(&validation).unwrap());
    let page = Options::builder().max_lines(1).build().unwrap();
    assert_eq!(
        file.view_json_with(Mode::Issues, &page).unwrap_err().code(),
        Code::InvalidArgument
    );
    assert!(file.view_with(Mode::Issues, &page).is_ok());
    assert!(
        Capabilities::of(FileFormat::Docx)
            .view(Mode::Issues)
            .is_supported()
    );
    for mode in [Mode::Html, Mode::Svg, Mode::Screenshot, Mode::Pdf] {
        assert_eq!(
            file.view(mode).unwrap_err().code(),
            Code::UnsupportedCapability,
            "{mode:?}"
        );
        assert!(!Capabilities::of(FileFormat::Docx).view(mode).is_supported());
    }
}

#[cfg(feature = "pages")]
#[test]
fn the_issues_view_renders_iwork_validation() {
    use litchi_ops::capabilities::Capabilities;

    for format in [
        FileFormat::Pages,
        #[cfg(feature = "numbers")]
        FileFormat::Numbers,
        #[cfg(feature = "keynote")]
        FileFormat::Keynote,
    ] {
        let file = create(format).unwrap();
        let validation = file.validate().unwrap();
        assert!(validation.is_valid());
        assert!(file.view(Mode::Issues).unwrap().contains("0 issues"));
        assert_eq!(
            serde_json::to_value(file.view_json(Mode::Issues).unwrap()).unwrap(),
            serde_json::to_value(validation).unwrap()
        );
        assert!(Capabilities::of(format).view(Mode::Issues).is_supported());
    }
}

#[test]
fn bounds_a_view_cannot_honour_are_refused() {
    let file = xlsx();
    let page = Options::builder().start(2).build().unwrap();
    for mode in [Mode::Outline, Mode::Stats] {
        assert_eq!(
            file.view_with(mode, &page).unwrap_err().code(),
            Code::InvalidArgument,
            "{mode:?}"
        );
        assert!(file.view_with(mode, &Options::default()).is_ok());
    }
    let missing = Options::builder()
        .range(SheetRange::parse("NoSuchSheet!A1:B2").unwrap())
        .build()
        .unwrap();
    assert_eq!(
        file.view_with(Mode::Text, &missing).unwrap_err().code(),
        Code::NotFound
    );
}

#[cfg(feature = "rtf")]
#[test]
fn the_issues_view_pages_for_every_validating_format() {
    let file = litchi_ops::open_bytes(br"{\rtf1 Hello\par World}".to_vec()).unwrap();
    let page = Options::builder().max_lines(1).build().unwrap();
    let shown = file.view_with(Mode::Issues, &page).unwrap();
    assert!(shown.starts_with("Validation: "), "{shown}");
    assert!(shown.lines().count() <= 2, "{shown}");
}
