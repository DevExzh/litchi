//! Verify the style used for display separately from the operand of a
//! relative toggle. A matching value is safe to skip only if both agree.
use super::{KEYS, OPCODES, PLAIN, RUN, STYLE, replace_run_group, values};
use litchi_core::Position;
use litchi_doc::body_text::TextTarget;
use litchi_doc::formatting::FormatChecks;
use litchi_doc::formatting::{Assignment, RunValue};
use litchi_ops::{Key, open_bytes, props};

const CHILD: &[u8] = &[0x30, 0x4a, 21, 0];
const CHECKS: [FormatChecks; 4] = [
    FormatChecks::BOLD,
    FormatChecks::ITALIC,
    FormatChecks::HIDDEN,
    FormatChecks::DOUBLE_STRIKE,
];

fn toggle(index: usize, value: u8) -> [u8; 3] {
    let [lo, hi] = OPCODES[index].to_le_bytes();
    [lo, hi, value]
}

// Update fixed-length style records in HeaderFooterUnicode.doc. Fill
// unused bytes with unrelated language and shadow assignments.
fn style(bytes: &mut [u8], offset: usize, length: usize, group: &[u8], size: u8) {
    assert_eq!(bytes[offset - 2..offset], [length as u8, 0]);
    let mut data = group.to_vec();
    data.extend([0x43, 0x4a, size, 0]);
    let space = length - data.len();
    let languages = (0..=space / 4)
        .rev()
        .find(|n| (space - 4 * n).is_multiple_of(3))
        .unwrap();
    data.extend([0x6d, 0x48, 9, 4].repeat(languages));
    data.extend([0x39, 8, 0].repeat((space - 4 * languages) / 3));
    bytes[offset..offset + length].copy_from_slice(&data);
}

fn document(paragraph: &[u8], parent: &[u8], child: &[u8], direct: &[u8]) -> Vec<u8> {
    let mut bytes =
        include_bytes!("../../../../test-data/ole/doc/HeaderFooterUnicode.doc").to_vec();
    style(&mut bytes, 11424, 24, paragraph, 22);
    style(&mut bytes, 11824, 34, parent, 24);
    style(&mut bytes, 12226, 20, child, 28);
    // Character style 21 is based on style 15.
    assert_eq!(bytes[12170..12172], [0xa2, 0]);
    bytes[12170] = 0xf2;
    replace_run_group(&mut bytes, &[direct, &[0x43, 0x4a, 32, 0]].concat());
    bytes
}

fn verify(bytes: Vec<u8>, index: usize, ms: bool, office: bool, case: &str) {
    let file = open_bytes(bytes.clone()).unwrap();
    let mut original = values(&file);
    assert_eq!(original[index], ms, "{case} {}", KEYS[index]);
    let mut displayed = original;
    displayed[index] = office;
    for (index, key) in KEYS.into_iter().enumerate() {
        for value in [false, true] {
            let assignment = props! {Key::wire(key) => value};
            let edited = file.set(RUN, assignment.clone());
            if key == "dstrike"
                && value
                && matches!(case, "single" | "replace" | "paragraph-single")
            {
                let error = edited.unwrap_err();
                assert_eq!(error.property_wire(), Some("strike"), "{case}");
                assert!(file.to_bytes().unwrap() == bytes);
                continue;
            }
            let result = edited.unwrap_or_else(|err| panic!("{case} {key}={value} {err}"));
            let output = result.to_bytes().unwrap();
            assert_eq!(
                output == bytes,
                value == original[index]
                    && value == displayed[index]
                    && super::can_skip(&bytes, index, value),
                "{case} {key}={value}"
            );
            let reopened = open_bytes(output.clone()).unwrap();
            super::operands::check_display(&reopened, key, value);
            let old = original[index];
            original[index] = value;
            assert_eq!(values(&reopened), original, "{case} {key}={value}");
            original[index] = old;
            let doc = litchi_doc::Package::from_bytes(&output).unwrap().document();
            let paragraphs = doc.paragraphs().unwrap();
            let run = paragraphs[0].iter_runs().next().unwrap();
            assert!(
                doc.formatting_spans(run)
                    .unwrap()
                    .iter()
                    .all(|span| span.has_toggle_value(CHECKS[index], value)),
                "{case} {key} still ambiguous"
            );
            assert!(reopened.set(RUN, assignment).unwrap().to_bytes().unwrap() == output);
        }
    }
}

#[test]
fn relative_toggles_with_an_omitted_character_style_property() {
    for index in 0..4 {
        for id in [17, 10, 21] {
            let select = [0x30, 0x4a, id, 0];
            for (name, enabled, reset, operand, ms, office) in [
                ("same", true, false, Some(0x80), true, false),
                ("invert", true, false, Some(0x81), false, true),
                ("off", true, false, Some(0), false, false),
                ("on", true, false, Some(1), true, true),
                ("inherited", true, false, None, true, true),
                ("plain", true, true, Some(0x81), false, true),
                ("control", false, false, Some(0x81), true, true),
            ] {
                let mut bytes =
                    include_bytes!("../../../../test-data/ole/doc/HeaderFooterUnicode.doc")
                        .to_vec();
                if enabled {
                    let paragraph = [
                        toggle(index, 1).as_slice(),
                        &[0x43, 0x4a, 22, 0, 0x6d, 0x48, 9, 4, 0x73, 0x48, 9, 4],
                    ]
                    .concat();
                    bytes[11424..11448]
                        .copy_from_slice(&[paragraph.as_slice(), &[0x39, 8, 0].repeat(3)].concat());
                }
                let mut direct = if reset { PLAIN.to_vec() } else { Vec::new() };
                direct.extend(select);
                if let Some(value) = operand {
                    direct.extend(toggle(index, value));
                }
                replace_run_group(&mut bytes, &direct);
                verify(bytes, index, ms, office, &format!("{id} {name}"));
            }
        }
    }
}

#[test]
fn ordered_character_style_switches() {
    for index in 0..4 {
        let invert = toggle(index, 0x81);
        for (paragraph, parent, child) in [(0, 0, 1), (0, 1, 0), (1, 0, 1), (1, 1, 0)] {
            for (name, prefix) in [
                ("only", Vec::new()),
                ("direct", STYLE.to_vec()),
                ("plain", [STYLE, PLAIN].concat()),
                ("early", [STYLE, &invert, PLAIN].concat()),
                ("previous", [STYLE, &invert].concat()),
            ] {
                for operand in [Some(0x80), Some(0x81), None] {
                    let mut direct = [prefix.as_slice(), CHILD].concat();
                    if let Some(value) = operand {
                        direct.extend(toggle(index, value));
                    }
                    let bytes = document(
                        &toggle(index, paragraph),
                        &toggle(index, parent),
                        &toggle(index, child),
                        &direct,
                    );
                    // Both display the final selection unless a toggle uses
                    // the first selected style in the character sequence.
                    let office = if prefix.is_empty() || operand.is_none() {
                        child
                    } else {
                        parent
                    };
                    let flip = operand == Some(0x81);
                    verify(
                        bytes,
                        index,
                        (child != 0) ^ flip,
                        (office != 0) ^ flip,
                        &format!("{name} {paragraph} {parent} {operand:?}"),
                    );
                }
            }
        }
    }
}

#[test]
fn strike_modifiers_share_one_display_slot() {
    let on = toggle(3, 1);
    let off = toggle(3, 0);
    let single = [0x37, 8, 1];
    let clear = [0x37, 8, 0];
    let empty: &[u8] = &[];
    for (name, paragraph, character, direct, ms, office) in [
        ("single", empty, empty, single.to_vec(), false, false),
        ("both", empty, empty, [single, on].concat(), true, true),
        ("clear", empty, empty, [on, clear].concat(), true, false),
        ("enable", empty, empty, [clear, on].concat(), true, true),
        ("replace", empty, empty, [on, single].concat(), true, false),
        ("paragraph-clear", &on, empty, clear.to_vec(), true, false),
        ("paragraph-single", &on, empty, single.to_vec(), true, false),
        ("paragraph-double", &single, empty, on.to_vec(), true, true),
        ("paragraph-off", &single, empty, off.to_vec(), false, false),
        (
            "character",
            empty,
            &on,
            [CHILD, &clear].concat(),
            true,
            false,
        ),
        (
            "relative",
            &on,
            empty,
            [toggle(3, 0x80), clear].concat(),
            true,
            false,
        ),
        (
            "inverted",
            empty,
            empty,
            [toggle(3, 0x81), clear].concat(),
            true,
            false,
        ),
        (
            "style",
            &[on, clear].concat(),
            empty,
            Vec::new(),
            true,
            false,
        ),
        (
            "style-chain",
            empty,
            &[on, clear].concat(),
            CHILD.to_vec(),
            true,
            false,
        ),
    ] {
        verify(
            document(paragraph, character, empty, &direct),
            3,
            ms,
            office,
            name,
        );
    }
}

#[test]
fn native_double_strike_checks_the_last_strike_operand() {
    let bytes = document(&[], &[], &[], &[0x53, 0x2a, 1, 0x37, 8, 0]);
    let target = TextTarget::BodySpan {
        paragraph: Position::new(0),
        start: 0,
        end: 1,
    };
    let edit = |bytes: &[u8]| {
        litchi_doc::Package::from_bytes(bytes)
            .unwrap()
            .edit_with_formatting(
                Default::default(),
                &[Assignment::Run(target, RunValue::DoubleStrike(true))],
            )
            .unwrap()
            .commit()
            .unwrap()
            .into_package()
            .to_bytes()
            .unwrap()
    };
    let fixed = edit(&bytes);
    assert!(fixed != bytes);
    assert!(edit(&fixed) == fixed);
}

#[test]
fn character_style_toggle_baselines_are_independent_of_paragraph_defaults() {
    for index in 0..4 {
        let on = toggle(index, 1);
        let other = toggle((index + 1) % 4, 1);
        let invert = toggle(index, 0x81);
        let same = toggle(index, 0x80);
        let empty: &[u8] = &[];
        for (name, parent, child, operand, ms, office) in [
            ("empty", empty, empty, invert, false, true),
            ("unrelated", &other, empty, invert, false, true),
            ("omitted", &other, empty, same, true, false),
            // The parent's inversion starts with its base character style.
            // The direct inversion then uses the published parent value.
            ("relative parent", &invert, &other, invert, false, false),
            ("inherited parent", &on, &other, same, true, true),
        ] {
            let direct = [CHILD, &operand].concat();
            verify(
                document(&on, parent, child, &direct),
                index,
                ms,
                office,
                name,
            );
        }
    }
}

#[test]
fn a_later_unknown_modifier_blocks_verification() {
    for (index, key) in KEYS.into_iter().enumerate() {
        let modifier = [toggle(index, 1), [0xff, 0x29, 1]].concat();
        let bytes = document(&[], &[], &[], &modifier);
        let file = open_bytes(bytes.clone()).unwrap();
        let assignment = props! { Key::wire(key) => true };
        let error = file.set(RUN, assignment).unwrap_err();
        assert_eq!(error.code(), litchi_ops::Code::UnsupportedCapability);
        assert!(file.to_bytes().unwrap() == bytes);
    }
}

#[test]
fn a_final_style_omitting_the_toggle_keeps_earlier_direct_operands() {
    let header: &[u8] = &[0x30, 0x4a, 17, 0];
    for index in 0..4 {
        let on = toggle(index, 1);
        let same = toggle(index, 0x80);
        for prefix in [
            on.to_vec(),
            [on.as_slice(), STYLE].concat(),
            [STYLE, &on, PLAIN].concat(),
            [&same[..], STYLE].concat(),
        ] {
            let group = [prefix.as_slice(), header].concat();
            verify(
                document(&[], &on, &[], &group),
                index,
                false,
                true,
                "final omission",
            );
        }
    }
}

#[test]
fn a_disputed_subrange_does_not_split_identically_formatted_text() {
    // Split the first physical CHPX run in two. The second has identical
    // formatting followed by a modifier whose effect cannot be established.
    let mut bytes =
        include_bytes!("../../../../test-data/ole/doc/HeaderFooterUnicode.doc").to_vec();
    let page = &mut bytes[3584..4096];
    assert_eq!(page[511], 33);
    let start = u32::from_le_bytes(page[..4].try_into().unwrap());
    let slot = usize::from(page[136]) * 2;
    let mut group = page[slot + 1..slot + 7].to_vec();
    group.extend(toggle(0, 1));
    page.copy_within(136..169, 141);
    page.copy_within(4..136, 8);
    page[4..8].copy_from_slice(&(start + 4).to_le_bytes());
    page[511] = 34;
    for (pointer, offset) in [(140, 180), (141, 200)] {
        page[pointer] = (offset / 2) as u8;
        page[offset] = group.len() as u8;
        page[offset + 1..][..group.len()].copy_from_slice(&group);
        group.extend([0xff, 0x29, 1]);
    }
    let file = open_bytes(bytes.clone()).unwrap();
    let text = |file: &litchi_ops::File| {
        file.get(RUN)
            .unwrap()
            .view()
            .text()
            .unwrap()
            .unwrap()
            .into_owned()
    };
    assert!(text(&file).starts_with("This is a fairly"));
    let assignment = props! { Key::wire("bold") => true };
    let error = file.set(RUN, assignment).unwrap_err();
    assert_eq!(error.code(), litchi_ops::Code::UnsupportedCapability);
    assert!(file.to_bytes().unwrap() == bytes);
}

mod sequences;

#[test]
fn plain_keeps_the_original_highlight_view_and_extends_proofing_queries() {
    // A paragraph style supplies yellow and three language IDs. The
    // inline view of sprmCPlain starts with an empty property record.
    let paragraph = [
        0x0c, 0x2a, 7, 0x73, 0x48, 9, 4, 0x74, 0x48, 9, 4, 0x5f, 0x48, 1, 4, 0x70, 0x68, 0x12,
        0x34, 0x56, 0, 0x39, 8, 0,
    ];
    let mut bytes = document(&[], &[], &[], PLAIN);
    bytes[11424..11448].copy_from_slice(&paragraph);
    let input = open_bytes(bytes.clone()).unwrap();
    let run = input.get(RUN).unwrap();
    for (key, value) in [
        ("highlight", "yellow"),
        ("lang.latin", "en-US"),
        ("lang.ea", "en-US"),
        ("lang.cs", "ar-SA"),
    ] {
        let observed = run
            .view()
            .format()
            .unwrap()
            .find(|p| p.key() == key)
            .map(|p| p.to_string());
        if key == "highlight" {
            // The inline reader clears this property on a plain reset.
            assert_eq!(observed, None);
        } else {
            assert_eq!(observed.as_deref(), Some(value), "{key}");
        }
        let result = input.set(RUN, props! {Key::wire(key)=>value}).unwrap();
        let written = result.to_bytes().unwrap();
        assert!(written != bytes, "{key}");
        let actual = result
            .get(RUN)
            .unwrap()
            .view()
            .format()
            .unwrap()
            .find(|p| p.key() == key)
            .unwrap()
            .to_string();
        assert_eq!(actual, value, "{key}");
        assert!(
            open_bytes(written.clone())
                .unwrap()
                .set(RUN, props! {Key::wire(key)=>value})
                .unwrap()
                .to_bytes()
                .unwrap()
                == written
        );
    }
}

#[test]
fn automatic_color_after_a_style_supersedes_the_earlier_rgb_operand() {
    let red = &[0x70, 0x68, 0xff, 0, 0, 0];
    let direct = [red.as_slice(), CHILD, &[0x42, 0x2a, 0]].concat();
    let bytes = document(&[], &[], &[], &direct);
    let file = open_bytes(bytes.clone()).unwrap();
    let auto = props! {Key::wire("color")=>"auto"};
    let written = file.set(RUN, auto.clone()).unwrap().to_bytes().unwrap();
    assert!(written != bytes);
    let reopened = open_bytes(written.clone()).unwrap();
    assert!(
        !reopened
            .get(RUN)
            .unwrap()
            .view()
            .format()
            .unwrap()
            .any(|v| v.key() == "color")
    );
    assert!(reopened.set(RUN, auto).unwrap().to_bytes().unwrap() == written);
}

#[test]
fn staged_comparison_catches_unrequested_properties_and_neighbour_changes() {
    use litchi_doc::formatting::{CharacterSetting, FormattingRange};
    use litchi_doc::package::{Error, UnsupportedStructure};
    use litchi_doc::{CpRange, Package};

    let input = Package::from_bytes(&document(&[], &[], &[], &[]))
        .unwrap()
        .document();
    let check = |extra: &[u8], end, property| {
        let group = [&[0x35, 8, 1][..], extra].concat();
        let edited = Package::from_bytes(&document(&[], &[], &[], &group))
            .unwrap()
            .document();
        let selection = CpRange::new(0, end).unwrap();
        let request = FormattingRange {
            before: selection,
            after: selection,
            settings: vec![CharacterSetting::Bold(true)],
        };
        let actual = input.verify_character_formatting(&edited, &[request]);
        match property {
            Some(expected) => assert!(
                matches!(&actual,Err(Error::UnsupportedStructure(UnsupportedStructure::CharacterFormatting{property})) if *property==expected),
                "{expected} {actual:?}"
            ),
            None => actual.unwrap(),
        }
    };
    check(&[], 80, None);
    check(&[], 3, Some("bold"));
    for (op, value, key) in [
        (0x0836u16, 1, "italic"),
        (0x0837, 1, "strike"),
        (0x2a53, 1, "dstrike"),
        (0x083a, 1, "smallCaps"),
        (0x083b, 1, "caps"),
        (0x083c, 1, "hidden"),
        (0x2a3e, 3, "underline"),
        (0x2a42, 6, "color"),
        (0x2a0c, 7, "highlight"),
        (0x085c, 1, "bold.cs"),
        (0x085d, 1, "italic.cs"),
    ] {
        let [a, b] = op.to_le_bytes();
        check(&[a, b, value], 80, Some(key));
    }
    for (op, value, key) in [
        (0x4a61u16, 28u16, "size.cs"),
        (0x4a4f, 2, "font"),
        (0x4a50, 2, "font.ea"),
        (0x4a51, 2, "font.other"),
        (0x4a5e, 2, "font.cs"),
        (0x8840, 30, "charSpacing"),
        (0x4845, 1, "position"),
        (0x484b, 22, "kerning"),
        (0x486d, 0x40c, "lang.latin"),
        (0x486e, 0x411, "lang.ea"),
        (0x485f, 0x40d, "lang.cs"),
    ] {
        check(
            &[op.to_le_bytes(), value.to_le_bytes()].concat(),
            80,
            Some(key),
        );
    }
}
