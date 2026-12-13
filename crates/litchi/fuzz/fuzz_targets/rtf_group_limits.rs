#![no_main]

mod generated;
#[path = "structure/rtf_bound.rs"]
mod rtf_bound;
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
    let (Ok(depth), Ok(paragraphs)) = (u.int_in_range(1..=36usize), u.int_in_range(1..=48usize))
    else {
        return;
    };
    let mut text = String::from("{\\rtf1\\ansi ");
    let mut deepest = 0;
    // The document group contributes two braces and two header controls.
    // Each paragraph contributes two braces and one style control per level,
    // one text event for "Note" and its word, and the paragraph mark.
    let mut events = 4;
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
        deepest = deepest.max(nested);
        events += 3 * nested + 2;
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
    if rtf_bound::too_deep(deepest) {
        assert!(matches!(
            Package::from_bytes(text.as_bytes()),
            Err(rtf::Error::MalformedDocument(_))
        ));
        return;
    }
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
