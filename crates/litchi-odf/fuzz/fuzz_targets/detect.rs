#![no_main]

use libfuzzer_sys::fuzz_target;
use litchi_odf::detect::{self, Format, Limits};

// Keep arbitrary packaged and flat OpenDocument input on the detector's
// bounded, non-panicking byte path. Malformed input is expected to return None.
fuzz_target!(|data: &[u8]| {
    if data.len() > 64 * 1024 {
        return;
    }
    let limits = Limits::default();
    let _ = detect::bytes(data, limits);
    let Some(&choice) = data.first() else { return };
    let families = [
        ("text", Format::Odt),
        ("spreadsheet", Format::Ods),
        ("presentation", Format::Odp),
        ("graphics", Format::Odg),
        ("chart", Format::Odc),
        ("formula", Format::Odf),
        ("image", Format::Odi),
    ];
    let (mime, expected) = families[usize::from(choice) % families.len()];
    let xml = format!(
        r#"<office:document xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" office:mimetype="application/vnd.oasis.opendocument.{mime}"/>"#
    );
    assert_eq!(
        detect::bytes(xml.as_bytes(), limits).unwrap(),
        Some(expected)
    );
});
