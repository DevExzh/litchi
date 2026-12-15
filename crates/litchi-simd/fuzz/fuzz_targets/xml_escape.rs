#![no_main]
#![forbid(unsafe_code)]

use libfuzzer_sys::fuzz_target;
use litchi_core::xml::{escape_xml, unescape_xml};

fuzz_target!(|data: &[u8]| {
    let expected = data
        .iter()
        .enumerate()
        .filter_map(|(index, byte)| b"&<>\"'".contains(byte).then_some(index));
    assert!(litchi_simd::xml_escape_positions(data).eq(expected));

    let text = String::from_utf8_lossy(data);
    // Expand ampersands first and decode them last, so replacement
    // characters cannot start another substitution.
    let escaped = text
        .replace('&', "&amp;")
        .replace('<', "&lt;")
        .replace('>', "&gt;")
        .replace('"', "&quot;")
        .replace('\'', "&apos;");
    let decoded = text
        .replace("&lt;", "<")
        .replace("&gt;", ">")
        .replace("&quot;", "\"")
        .replace("&apos;", "'")
        .replace("&amp;", "&");
    assert_eq!(escape_xml(&text), escaped);
    assert_eq!(unescape_xml(&text), decoded);
});
