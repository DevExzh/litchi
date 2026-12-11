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
    // The root contributes two braces and two header controls. Each styled
    // group contributes two braces and a control, followed by text and par.
    let events = 4 + paragraphs * (3 * depth + 2);
    let open = |max_events| {
        let limits = rtf::SourceLimits::builder()
            .max_events(max_events)
            .unwrap()
            .build()
            .unwrap();
        Package::from_bytes_with_options(
            text.as_bytes(),
            rtf::OpenOptions::new().source_limits(limits),
        )
    };
    assert!(matches!(
        open(events - 1),
        Err(rtf::Error::Limit { kind: rtf::SourceLimitKind::Events, observed, maximum })
            if observed == events && maximum == events - 1
    ));
    assert_eq!(
        open(events).unwrap().text().matches("Note").count(),
        paragraphs
    );
    generated::round_trip(text.as_bytes(), FileFormat::Rtf, FileFormat::Docx);
});
