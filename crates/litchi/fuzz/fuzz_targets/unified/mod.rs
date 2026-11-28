//! Shared drivers for the unified-API targets: the read surface every format
//! shares, and the read -> edit -> save -> reopen round trip.

use litchi::markdown::ToMarkdown;
use litchi::view::Mode;
use litchi::{Family, File, FileFormat};

/// Inputs above this size are skipped rather than truncated.
pub const MAX_INPUT: usize = 4 << 20;

/// Exercise the format-independent reads, the family view and the textual
/// view modes. Returns the extracted text when it is available.
pub fn read(file: &File) -> Option<String> {
    let text = file.text().ok();
    let _ = file.metadata();
    let _ = file.tolerance_report();
    match file.family() {
        Some(Family::Document) => {
            if let Ok(document) = file.document() {
                let _ = document.paragraph_count();
                let _ = document.paragraphs();
                let _ = document.tables();
                let _ = document.elements();
            }
        },
        Some(Family::Presentation) => {
            if let Ok(presentation) = file.presentation() {
                let _ = presentation.slide_count();
                let _ = presentation.slides();
            }
        },
        Some(Family::Workbook) => {
            if let Ok(workbook) = file.workbook() {
                let _ = workbook.worksheet_names();
                let _ = workbook.worksheet_count();
            }
        },
        _ => {},
    }
    for mode in [Mode::Outline, Mode::Stats, Mode::Annotated, Mode::Issues] {
        let _ = file.view(mode);
    }
    let _ = file.to_markdown();
    text
}

/// Publish `file` and reopen the result. A snapshot that publishes must
/// reopen as the same format.
fn reopen(file: &File, step: &str) -> Option<File> {
    let bytes = file.to_bytes().ok()?;
    match litchi::open_bytes(bytes) {
        Ok(reopened) => {
            assert_eq!(reopened.format(), file.format(), "{step}: format changed on reopen");
            Some(reopened)
        },
        Err(error) => panic!("{step}: published bytes do not reopen: {error}"),
    }
}

/// Round-trip `file` through a no-op save, a metadata edit and a content
/// edit, reopening the published bytes after each one.
pub fn round_trip(file: &File, formats: &[FileFormat]) {
    if !file.format().is_some_and(|format| formats.contains(&format)) {
        return;
    }
    let text = file.text().ok();
    if let Some(reopened) = reopen(file, "no-op save") {
        assert_eq!(reopened.text().ok(), text, "no-op save changed the text");
    }

    let marker = "LitchiFuzzMarker";
    if let Ok(edited) = file.set(
        "/metadata",
        litchi::props! { litchi::Key::wire("title") => marker },
    ) {
        if let Some(reopened) = reopen(&edited, "metadata edit") {
            let _ = reopened.text();
        }
    }

    let edited = match file.family() {
        Some(Family::Document) => file.set(
            "/body/p[1]",
            litchi::props! { litchi::Key::wire("text") => marker },
        ),
        Some(Family::Presentation) => {
            file.set(
                "/slide[1]/shape[1]",
                litchi::props! { litchi::Key::wire("text") => marker },
            )
        },
        Some(Family::Workbook) => file.set(
            "/sheet[1]/A1",
            litchi::props! { litchi::Key::wire("value") => marker },
        ),
        _ => return,
    };
    if let Ok(edited) = edited {
        let _ = edited.text();
        if let Some(reopened) = reopen(&edited, "content edit") {
            let _ = reopened.text();
        }
    }
}
