#![no_main]

use libfuzzer_sys::fuzz_target;

fuzz_target!(|data: &[u8]| {
    // Drives raw bytes through litchi-pptx's PresentationML reader: package
    // admission, the slide list, masters, layouts, notes and slide text.
    if data.len() > 4 << 20 {
        return;
    }
    let Ok(package) = litchi_pptx::Package::from_reader(std::io::Cursor::new(data)) else {
        return;
    };
    let _ = package.theme();
    let Ok(presentation) = package.presentation() else {
        return;
    };
    let _ = presentation.slide_count();
    let _ = presentation.slide_size();
    let _ = presentation.notes();
    let _ = presentation.hyperlinks();
    let _ = presentation.slide_masters();
    let _ = presentation.slide_layouts();
    let _ = presentation.text();
    let _ = package.to_bytes();
});
