//! Character formatting can come from multiple physical spans within one
//! addressable run. A property edit must cover precisely the visible range.
use super::{KEYS, OPCODES, PLAIN, RUN};
use litchi_ops::{Key, open_bytes, props};

const PARAGRAPH: &str =
    "This is a fairly simple word document, over two pages, with headers and footers.";

fn fixture() -> Vec<u8> {
    include_bytes!("../../../../test-data/ole/doc/HeaderFooterUnicode.doc").to_vec()
}

// Split the first CHPX in the unused space on its page. The first two
// characters and the rest of the paragraph now have distinct modifiers.
fn split(first: &[u8], rest: &[u8]) -> Vec<u8> {
    let mut bytes = fixture();
    let page = &mut bytes[3584..4096];
    assert_eq!(page[511], 33);
    let start = u32::from_le_bytes(page[..4].try_into().unwrap());
    let slot = usize::from(page[136]) * 2;
    let original = page[slot + 1..slot + 7].to_vec();
    page.copy_within(136..169, 141);
    page.copy_within(4..136, 8);
    page[4..8].copy_from_slice(&(start + 4).to_le_bytes());
    page[511] = 34;
    for (pointer, offset, suffix) in [(140, 180, first), (141, 204, rest)] {
        let group = [original.as_slice(), suffix].concat();
        assert!(group.len() < 24);
        page[pointer] = (offset / 2) as u8;
        page[offset] = group.len() as u8;
        page[offset + 1..][..group.len()].copy_from_slice(&group);
    }
    bytes
}

fn pairs(index: usize) -> Vec<(Vec<u8>, Vec<u8>)> {
    let [lo, hi] = OPCODES[index].to_le_bytes();
    let [a, b] = OPCODES[(index + 1) % 4].to_le_bytes();
    let [on, off, same, invert] = [1, 0, 0x80, 0x81].map(|value| [lo, hi, value]);
    vec![
        (on.to_vec(), invert.to_vec()),
        (off.to_vec(), same.to_vec()),
        (on.to_vec(), [on, [0xff, 0x29, 1]].concat()),
        (invert.to_vec(), [invert, [0xff, 0x29, 1]].concat()),
        (on.to_vec(), [on, [0x47, 0xca, 3], [a, b, 0]].concat()),
        (on.to_vec(), [on, [0x47, 0xca, 3], off].concat()),
        (on.to_vec(), [on, [0x47, 0xca, 0]].concat()),
        (on.to_vec(), [&invert[..], PLAIN, &on].concat()),
        (on.to_vec(), [invert, on].concat()),
        (on.to_vec(), [&on[..], PLAIN, &on].concat()),
        (off.to_vec(), [&on[..], PLAIN, &off].concat()),
        (off.to_vec(), [&on[..], PLAIN].concat()),
        (on.to_vec(), [[0x47, 0xca, 3], on, on].concat()),
    ]
}

fn first_runs(bytes: &[u8]) -> Vec<(String, [bool; 4])> {
    let document = litchi_doc::Package::from_bytes(bytes).unwrap().document();
    document.paragraphs().unwrap()[0]
        .iter_runs()
        .map(|run| {
            let p = run.properties();
            (
                run.text().unwrap().to_owned(),
                [
                    p.is_bold,
                    p.is_italic,
                    p.is_vanish,
                    p.is_double_strikethrough,
                ]
                .map(Option::unwrap_or_default),
            )
        })
        .collect()
}

#[test]
fn split_runs_keep_their_addresses_and_edit_scope() {
    for (i, key) in KEYS.into_iter().enumerate() {
        for (case, (left, right)) in pairs(i).into_iter().enumerate() {
            for (first, rest) in [(&left, &right), (&right, &left)] {
                let bytes = split(first, rest);
                let runs = first_runs(&bytes);
                let separate = matches!(case, 7 | 9..=11);
                let end = if separate { 2 } else { PARAGRAPH.len() };
                assert_eq!(runs.len(), 1 + usize::from(separate), "{i} {case}");
                assert_eq!(runs[0].0, &PARAGRAPH[..end]);
                let file = open_bytes(bytes.clone()).unwrap();
                assert_eq!(
                    file.get(RUN).unwrap().view().text().unwrap().unwrap(),
                    &PARAGRAPH[..end]
                );
                if separate {
                    assert_eq!(runs[1].0, &PARAGRAPH[end..]);
                }
                // A modifier of unknown scope or an unevaluated majority
                // can also affect unassigned properties of the second span.
                if matches!(case, 2..=6 | 12) {
                    for k in [key, KEYS[(i + 1) % 4]] {
                        for value in [false, true] {
                            let refusal = file.set(RUN, props! {Key::wire(k)=>value}).unwrap_err();
                            assert_eq!(
                                refusal.code(),
                                litchi_ops::Code::UnsupportedCapability,
                                "{i} {case} {k}={value}"
                            );
                        }
                    }
                    assert!(file.to_bytes().unwrap() == bytes);
                    continue;
                }
                let uncertain = matches!(case, 0 | 1) || case == 11 && first == &right;
                let current = runs[0].1[i];
                for value in [current, !current] {
                    let prop = props! {Key::wire(key)=>value};
                    let result = file.set(RUN, prop.clone()).unwrap().to_bytes().unwrap();
                    assert_eq!(
                        result == bytes,
                        value == current && !uncertain,
                        "{i} {case} {first:?} {value}"
                    );
                    let output = first_runs(&result);
                    assert_eq!(output[0].1[i], value);
                    let reopened = open_bytes(result.clone()).unwrap();
                    assert!(reopened.set(RUN, prop).unwrap().to_bytes().unwrap() == result);
                }
                let index = (i + 1) % 4;
                let changed = file
                    .set(RUN, props! {Key::wire(KEYS[index])=>true})
                    .unwrap()
                    .to_bytes()
                    .unwrap();
                let edited = first_runs(&changed);
                assert_eq!(
                    edited.iter().map(|(s, _)| s.as_str()).collect::<String>(),
                    PARAGRAPH
                );
                assert_eq!(
                    edited
                        .iter()
                        .filter(|(_, values)| values[index])
                        .map(|(s, _)| s.as_str())
                        .collect::<String>(),
                    &PARAGRAPH[..end],
                    "{i} {case}"
                );
            }
        }
    }
}

#[cfg(feature = "markdown")]
#[test]
fn punctuation_is_escaped_once_per_visible_run() {
    use litchi_ops::markdown::ToMarkdown;
    for prefix in [
        "Th1. example",
        "Th1) comma",
        "Th* text",
        "Th# head",
        "Th[linky]",
        "Th+ text",
        "Th> abc",
        "Th![](x)",
        "Th: 25",
        "Th---",
        "Th~~",
        "T&amp; value",
        "T&#65; txt",
        "T~~test~~",
        "T**123**",
        "T__123__",
        "Th_ gap",
        "Th= am",
        "T.23.1",
        "T29. case",
        "This is original",
        "Th4- item",
        "Th.aaa",
        "Th\t2. test",
        "T\t&a;",
        "Th+ item",
        "Th0. description",
        "T&lt;tag&gt;",
        "T&amp;",
        "Th&#x7C;",
    ] {
        let read = |mut bytes: Vec<u8>| {
            assert_eq!(bytes[2560..2564], *b"T\0h\0");
            for (i, unit) in prefix.encode_utf16().enumerate() {
                bytes[2560 + i * 2..2562 + i * 2].copy_from_slice(&unit.to_le_bytes());
            }
            let file = open_bytes(bytes).unwrap();
            (file.text().unwrap(), file.to_markdown().unwrap())
        };
        for index in [0, 2] {
            for case in [0, 1, 4] {
                let (first, rest) = &pairs(index)[case];
                let mut reference = fixture();
                super::replace_run_group(&mut reference, first);
                assert_eq!(
                    read(split(first, rest)),
                    read(reference),
                    "{index} {case} {prefix:?}"
                );
            }
        }
    }
}

#[test]
fn compression_results_paragraph_preserves_the_second_address() {
    // Recreate the body run lengths of GovDocs1 594807.doc without
    // redistributing its contents. A majority modifier interrupts the
    // 232-character run at offsets 75 and 106 in paragraph seven.
    use litchi_doc::writer::CharacterFormatting;
    let mut builder = litchi_doc::Builder::new();
    let lengths = [
        40, 183, 464, 232, 218, 158, 104, 280, 196, 21, 37, 57, 15, 59, 227, 119,
    ];
    for (i, len) in lengths.into_iter().enumerate() {
        if i > 0 {
            builder.add_paragraph("").unwrap();
        }
        let runs = match i {
            3 => vec![
                (75, 'a', 32, None),
                (31, 'b', 32, Some(true)),
                (126, 'c', 32, None),
                (139, 'd', 28, None),
            ],
            9 => vec![(21, 'e', 32, None), (5, 'f', 28, None)],
            _ => vec![(len, 'z', 32, None)],
        };
        builder
            .add_paragraph_runs(
                runs.into_iter()
                    .map(|(n, ch, size, italic)| {
                        (
                            ch.to_string().repeat(n),
                            CharacterFormatting {
                                font_size: Some(size),
                                italic,
                                ..Default::default()
                            },
                        )
                    })
                    .collect(),
                Default::default(),
            )
            .unwrap();
    }
    let mut cursor = std::io::Cursor::new(Vec::new());
    builder.build().unwrap().write_to(&mut cursor).unwrap();
    let mut bytes = cursor.into_inner();
    let positions = bytes
        .windows(3)
        .enumerate()
        .filter_map(|(i, b)| (b == [0x36, 8, 1]).then_some(i))
        .collect::<Vec<_>>();
    assert_eq!(positions.len(), 1);
    let pos = positions[0];
    bytes[pos..pos + 3].copy_from_slice(&[0x47, 0xca, 0]);
    let doc = litchi_doc::Package::from_bytes(&bytes).unwrap().document();
    let paragraphs = doc.paragraphs().unwrap();
    for (index, len) in lengths.into_iter().enumerate() {
        let sizes = paragraphs[index * 2]
            .iter_runs()
            .map(|run| run.text().unwrap().len())
            .collect::<Vec<_>>();
        let expected = match index {
            3 => vec![232, 139],
            9 => vec![21, 5],
            _ => vec![len],
        };
        assert_eq!(sizes, expected, "paragraph {}", index * 2 + 1);
    }
    let file = open_bytes(bytes).unwrap();
    assert_eq!(
        file.get("/body/p[7]/r[2]")
            .unwrap()
            .view()
            .text()
            .unwrap()
            .unwrap(),
        "d".repeat(139)
    );
}
