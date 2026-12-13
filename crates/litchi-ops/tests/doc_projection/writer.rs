//! The fixture columns give Writer's imported underline and colour.
//! Language pairs give the requested language and Writer's readback of
//! a canonical direct operand, independently applied to the input CHPX.
//! The last language column records the original Writer value.
use super::fixtures::case;
use litchi_doc::sprm_operations as op;
use litchi_ops::{Code, Key, open_bytes, props};
const RUN: &str = "/body/p[1]/r[1]";

// Each template begins with an uncompressed piece at FC 2048. Read the
// first CHPX directly from the new FKP, independently of the style cascade.
fn first_group(bytes: &[u8]) -> Vec<u8> {
    let mut file = litchi_cfb::OleFile::open(
        std::io::Cursor::new(bytes),
        litchi_cfb::OleFileLimits::default(),
    )
    .unwrap();
    let word = file.open_stream(&["WordDocument"]).unwrap();
    let table = file
        .open_stream(&[if word[11] & 2 != 0 {
            "1Table"
        } else {
            "0Table"
        }])
        .unwrap();
    let read = |b: &[u8], i: usize| u32::from_le_bytes(b[i..i + 4].try_into().unwrap()) as usize;
    let (pos, pages) = (
        read(&word, 154 + 8 * 12),
        (read(&word, 158 + 8 * 12) - 4) / 8,
    );
    let idx = (0..pages)
        .find(|i| read(&table, pos + 4 * (*i + 1)) > 2048)
        .unwrap();
    let page = 512 * read(&table, pos + 4 * (pages + 1 + idx));
    let count = usize::from(word[page + 511]);
    let run = (0..count)
        .find(|i| read(&word, page + 4 * (*i + 1)) > 2048)
        .unwrap();
    let slot = usize::from(word[page + 4 * (count + 1) + run]);
    if slot == 0 {
        return vec![];
    }
    let offset = page + slot * 2;
    word[offset + 1..][..usize::from(word[offset])].to_vec()
}

fn underline_oracle(row: &str, token: &str, kul: u8) {
    let (name, bytes) = case(row);
    let columns: Vec<_> = row.split('\t').collect();
    let (before, color) = (columns[3], columns[4]);
    let file = open_bytes(bytes.clone()).unwrap();
    let props = props! {Key::wire("underline")=>token};
    let result = file.set(RUN, props.clone());
    // These Writer templates have a continuous single or double strike.
    let strike =
        columns[5] == "wrstyles" && matches!(name.rsplit('-').next(), Some("2" | "6" | "9"));
    if strike && token == "words"
        || before == "words" && token != "words" && !name.starts_with("direct-")
    {
        // An explicit continuous KUL, even after a clear, left Writer's
        // inherited word mode enabled. No text should be published.
        let error = result.unwrap_err();
        assert_eq!(error.code(), Code::UnsupportedCapability, "{name} {token}");
        assert!(matches!(
            error.property_wire(),
            Some("underline" | "wordMode")
        ));
        assert!(file.to_bytes().unwrap() == bytes);
        return;
    }
    let out = result
        .unwrap_or_else(|e| panic!("{name} {token}: {e}"))
        .to_bytes()
        .unwrap();
    assert_eq!(before == token, out == bytes, "{name} {token}");
    let mut expected = first_group(&bytes);
    if before != token {
        let original = litchi_doc::sprm::parse_sprms(&expected).unwrap();
        if let Some(index) = original
            .iter()
            .rfind(|s| s.opcode == op::SPRM_C_KUL)
            .map(|s| s.offset)
        {
            expected[index + 2] = kul;
        } else {
            expected.extend_from_slice(&[0x3e, 0x2a, kul]);
            if color != "auto" {
                expected.extend_from_slice(&[0x77, 0x68]);
                expected
                    .extend_from_slice(&u32::from_str_radix(color, 16).unwrap().to_be_bytes()[1..]);
                expected.push(0);
            }
        }
    }
    assert_eq!(first_group(&out), expected, "{name} {token}");
    let reopened = open_bytes(out.clone()).unwrap();
    assert!(
        reopened.set(RUN, props).unwrap().to_bytes().unwrap() == out,
        "{name} {token}"
    );
}

#[test]
fn writer_underline_colours_and_words_only_mode() {
    let mut count = 0;
    for row in include_str!("writer.cases")
        .lines()
        .filter(|r| r.ends_with("\twriter"))
    {
        for (token, kul) in [
            ("single", 1),
            ("wave", 11),
            ("dotted", 4),
            ("double", 3),
            ("words", 2),
            ("none", 0),
        ] {
            underline_oracle(row, token, kul);
            count += 1;
        }
    }
    assert_eq!(count, 90);
}

#[test]
fn writer_underline_with_mixed_script_and_character_styles() {
    let mut count = 0;
    for row in include_str!("writer.cases")
        .lines()
        .filter(|r| r.ends_with("\twrstyles"))
    {
        for (token, kul) in [("single", 1), ("words", 2), ("dotDash", 9)] {
            underline_oracle(row, token, kul);
            count += 1;
        }
    }
    assert_eq!(count, 90);
}

#[test]
fn changing_a_coloured_direct_underline_keeps_its_operand_order() {
    let row = include_str!("writer.cases")
        .lines()
        .find(|r| r.starts_with("direct-1-0-28654\t"))
        .unwrap();
    underline_oracle(row, "double", 3);
}

#[test]
fn char_style_word_mode_cannot_silently_survive_a_continuous_assignment() {
    let row = include_str!("writer.cases")
        .lines()
        .find(|r| r.starts_with("charstyle-1-1--1\t"))
        .unwrap();
    underline_oracle(row, "single", 1);
}

fn language_matrix(rows: &str, attempts: usize) {
    let mut accepted = 0;
    let mut refused = 0;
    for row in rows.lines() {
        let (name, bytes) = case(row);
        let fields: Vec<_> = row.split('\t').collect();
        let (key, expected) = (fields[3], fields[4]);
        let opcode = match key {
            "lang.latin" => 0x486d,
            "lang.ea" => 0x486e,
            "lang.cs" => 0x485f,
            _ => unreachable!(),
        };
        let file = open_bytes(bytes.clone()).unwrap();
        for test in expected.split(',') {
            let (value, writer) = test.split_once('=').unwrap();
            let assignment = props! {Key::wire(key)=>value};
            let result = file.set(RUN, assignment.clone());
            if let Err(e) = result {
                assert_eq!(
                    e.code(),
                    Code::UnsupportedCapability,
                    "{name} {key} {value}"
                );
                assert_eq!(e.property_wire(), Some(key), "{name} {key}");
                assert!(file.to_bytes().unwrap() == bytes);
                refused += 1;
                continue;
            }
            assert_eq!(value, writer, "{name} {key}");
            let out = result.unwrap().to_bytes().unwrap();
            let modifiers = first_group(&out);
            let ops = litchi_doc::sprm::parse_sprms(&modifiers).unwrap();
            let last = ops.iter().rev().find(|s| {
                matches!(s.opcode, 0x4a30 | 0x2a33 | 0x2a32)
                    || match key {
                        "lang.ea" => matches!(s.opcode, 0x486e | 0x4874),
                        "lang.latin" => matches!(s.opcode, 0x486d | 0x4873 | 0x4a41),
                        _ => matches!(s.opcode, 0x485f | 0x4a5f),
                    }
            });
            if let Some(last) = last {
                assert_eq!(last.opcode, opcode, "{name} {key} {value}");
                assert_eq!(
                    last.operand_word(),
                    litchi_doc::formatting::language_id(value),
                    "{name}"
                );
            } else {
                // A purely inherited match needs no new direct operand.
                assert!(out == bytes, "{name} {key}");
            }
            if out == bytes {
                assert_eq!(fields[5], value, "{name} {key}");
            }
            let reopened = open_bytes(out.clone()).unwrap();
            assert!(
                reopened.set(RUN, assignment).unwrap().to_bytes().unwrap() == out,
                "{name} {key} {value}"
            );
            accepted += 1;
        }
    }
    assert_eq!(accepted + refused, attempts);
    assert!(
        accepted * 4 > attempts * 3,
        "only {accepted} of {attempts} accepted"
    );
}

#[test]
fn writer_language_sequences() {
    language_matrix(include_str!("langtrial.cases"), 2475);
}

#[test]
fn writer_east_asian_operand_order() {
    language_matrix(include_str!("mini.cases"), 1350);
}

#[test]
fn a_masked_legacy_east_asian_operand_is_replaced_in_a_combined_assignment() {
    let row = include_str!("mini.cases")
        .lines()
        .find(|r| r.starts_with("mini5110\t"))
        .unwrap();
    let (_, bytes) = case(row);
    let file = open_bytes(bytes).unwrap();
    let change = props! {Key::wire("lang.ea")=>"zh-CN",Key::wire("bold")=>true};
    let out = file.set(RUN, change.clone()).unwrap().to_bytes().unwrap();
    let group = first_group(&out);
    assert!(group.windows(4).any(|w| w == [0x6e, 0x48, 4, 8]));
    assert!(!group.windows(2).any(|w| w == [0x74, 0x48]));
    assert!(
        open_bytes(out.clone())
            .unwrap()
            .set(RUN, change)
            .unwrap()
            .to_bytes()
            .unwrap()
            == out
    );
}

#[test]
fn an_underline_edit_reuses_the_admitted_paragraph_style() {
    let mut bytes =
        include_bytes!("../../../../test-data/ole/doc/HeaderFooterUnicode.doc").to_vec();
    // The last paragraph operand of Normal is a four-byte spacing
    // instruction. Substitute the reserved list override in older files.
    let operand = &mut bytes[11418..11422];
    assert_eq!(operand, [0x14, 0xa4, 0xc8, 0]);
    operand.copy_from_slice(&[0x0b, 0x46, 0xff, 7]);
    let file = open_bytes(bytes).unwrap();
    let request = props! {Key::wire("underline")=>"double"};
    let out = file.set(RUN, request.clone()).unwrap().to_bytes().unwrap();
    assert!(first_group(&out).windows(3).any(|s| s == [0x3e, 0x2a, 3]));
    let reopened = open_bytes(out.clone()).unwrap();
    assert!(reopened.set(RUN, request).unwrap().to_bytes().unwrap() == out);
}

#[test]
fn splitting_a_run_immediately_before_a_contents_field_cannot_reveal_hidden_formatting() {
    // The first CHPX ends at the TOC begin marker and includes the CR.
    // Writer displays the text as visible and automatic in this case.
    // Splitting off the CR exposes the hidden red text on import.
    let mut bytes = include_bytes!("../../../../test-data/ole/doc/hyperlink.doc").to_vec();
    bytes[6872] = 13;
    bytes[7396] = 22;
    bytes[7404..7417]
        .copy_from_slice(&[12, 0x3c, 8, 0x81, 0x42, 0x2a, 6, 0x70, 0x68, 0xff, 0, 0, 0]);
    bytes[3027] = 13;
    for (next, unit) in bytes[6876..6940]
        .chunks_exact_mut(2)
        .zip(format!("{:<32}", " TOC ").encode_utf16())
    {
        next.copy_from_slice(&unit.to_le_bytes());
    }
    let file = open_bytes(bytes.clone()).unwrap();
    let err = file
        .set(RUN, props! {Key::wire("underline")=>"double"})
        .unwrap_err();
    assert_eq!(err.code(), Code::UnsupportedCapability);
    assert!(err.to_string().contains("TOC"), "{err}");
    assert!(file.to_bytes().unwrap() == bytes);
}
