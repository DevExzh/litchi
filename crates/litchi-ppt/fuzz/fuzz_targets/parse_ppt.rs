#![no_main]

use libfuzzer_sys::fuzz_target;

fuzz_target!(|data: &[u8]| {
    // Drives raw bytes through litchi-ppt's PowerPoint reader: the slide
    // directory, per-slide shapes, text, notes and comments, and publication.
    if data.len() > 4 << 20 {
        return;
    }
    let Ok(package) = litchi_ppt::Package::from_bytes(data) else {
        return;
    };
    let _ = package.metadata();
    let Ok(presentation) = package.presentation() else {
        return;
    };
    let _ = presentation.slide_count();
    let _ = presentation.theme();
    let _ = presentation.outline_text_refs();
    let _ = presentation.collect_tolerance_report();
    if let Ok(slides) = presentation.slides() {
        for slide in slides.iter().take(64) {
            let _ = slide.text();
            let _ = slide.shape_count();
            let _ = slide.shapes();
            let _ = slide.speaker_notes();
            let _ = slide.comments();
            let _ = slide.transition();
            let _ = slide.placeholder_atoms();
        }
    }
});
