#![no_main]

mod generated;
use libfuzzer_sys::{arbitrary::Unstructured, fuzz_target};
use litchi::{
    FileFormat,
    rtf::{self, Package},
};

const STYLES: &[&str] = &[
    "\\b ",
    "\\i ",
    "\\ul ",
    "\\strike ",
    "\\fs28 ",
    "\\cf1 ",
    "\\highlight3 ",
    "\\super ",
    "\\sub ",
    "\\uldb ",
    "\\outl ",
    "\\expnd4 ",
];

fuzz_target!(|data: &[u8]| {
    let mut u = Unstructured::new(data);
    let (Ok(depth), Ok(paragraphs)) = (u.int_in_range(1..=32usize), u.int_in_range(1..=48usize))
    else {
        return;
    };
    let mut text = String::from("{\\rtf1\\ansi ");
    for _ in 0..paragraphs {
        let Ok(style) = u.choose(STYLES) else {
            return;
        };
        let length = u.int_in_range(0..=8usize).unwrap_or(0);
        let word: String = u
            .bytes(length)
            .unwrap_or(&[])
            .iter()
            .map(|byte| char::from(b'a' + byte % 26))
            .collect();
        let nested = u.int_in_range(1..=depth).unwrap_or(depth);
        for _ in 0..nested {
            text.push('{');
            text.push_str(style);
        }
        text.push_str("Note");
        text.push_str(&word);
        for _ in 0..nested {
            text.push('}');
        }
        text.push_str("\\par ");
    }
    text.push('}');
    let limits = rtf::SourceLimits::builder()
        .max_events(paragraphs)
        .unwrap()
        .build()
        .unwrap();
    let options = rtf::OpenOptions::new().source_limits(limits);
    assert!(matches!(
        Package::from_bytes_with_options(text.as_bytes(), options),
        Err(rtf::Error::Limit {
            kind: rtf::SourceLimitKind::Events,
            ..
        })
    ));
    assert_eq!(
        Package::from_bytes(text.as_bytes())
            .unwrap()
            .text()
            .matches("Note")
            .count(),
        paragraphs
    );
    generated::round_trip(text.as_bytes(), FileFormat::Rtf, FileFormat::Docx);
});
