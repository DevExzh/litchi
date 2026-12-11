#![no_main]

mod generated;
use libfuzzer_sys::{arbitrary::Unstructured, fuzz_target};
use litchi::{
    FileFormat,
    rtf::{self, Package},
};

fuzz_target!(|data: &[u8]| {
    let mut u = Unstructured::new(data);
    let (Ok(depth), Ok(paragraphs), Ok(style)) = (
        u.int_in_range(1..=8usize),
        u.int_in_range(1..=16usize),
        u.choose(&["\\b ", "\\i ", "\\ul "]),
    ) else {
        return;
    };
    let mut text = String::from("{\\rtf1\\ansi ");
    for _ in 0..paragraphs {
        for _ in 0..depth {
            text.push('{');
            text.push_str(style);
        }
        text.push_str("Note");
        for _ in 0..depth {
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
