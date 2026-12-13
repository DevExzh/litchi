//! Publication must preserve unassigned formatting on the original range.
use super::fixtures::case;
use litchi_core::Position;
use litchi_doc::body_text::TextTarget;
use litchi_doc::formatting::{Assignment, RunValue};
use litchi_ops::{Code, Key, open_bytes, props};

const RUN: &str = "/body/p[1]/r[1]";

fn first() -> TextTarget {
    TextTarget::BodySpan {
        paragraph: Position::new(0),
        start: 0,
        end: 80,
    }
}

#[test]
fn clearing_double_strike_keeps_an_active_single_strike() {
    for row in include_str!("strike.cases").lines() {
        let (name, bytes) = case(row);
        let file = open_bytes(bytes.clone()).unwrap();
        let enabled = !matches!(
            name,
            "single-strike-1" | "single-strike-5" | "single-strike-11"
        );
        let clear = props! {Key::wire("dstrike")=>false};
        let result = file.set(RUN, clear.clone());
        if let Err(error) = &result {
            assert_eq!(error.code(), Code::UnsupportedCapability);
            assert!(
                name != "single-strike-0",
                "ordinary single strike must survive"
            );
            assert_eq!(bytes, file.to_bytes().unwrap());
            continue;
        }
        let after = result.unwrap().to_bytes().unwrap();
        if enabled {
            // Writer gives the last strike operand authority over both displays.
            let mut source = litchi_cfb::OleFile::open(
                std::io::Cursor::new(&after),
                litchi_cfb::OleFileLimits::default(),
            )
            .unwrap();
            let word = source.open_stream(&["WordDocument"]).unwrap();
            let table = source
                .open_stream(&[if word[11] & 2 == 0 {
                    "0Table"
                } else {
                    "1Table"
                }])
                .unwrap();
            let read = |data: &[u8], off: usize| {
                u32::from_le_bytes(data[off..off + 4].try_into().unwrap()) as usize
            };
            // First CHPX FKP of the fixture, reached through PlcfBteChpx.
            let pair = 154 + 12 * 8;
            let pages = (read(&word, pair + 4) - 4) / 8;
            let page = read(&table, read(&word, pair) + 4 * (pages + 1)) * 512;
            let slot = page + 2 * usize::from(word[page + 4 * (1 + usize::from(word[page + 511]))]);
            let group = &word[slot + 1..][..usize::from(word[slot])];
            let ops = litchi_doc::sprm::parse_sprms(group).unwrap();
            let strike = ops.iter().rposition(|x| x.opcode == 0x0837);
            let double = ops.iter().rposition(|x| x.opcode == 0x2a53);
            assert!(strike.is_some() && strike > double, "{name}");
        }
        let reopened = open_bytes(after.clone()).unwrap();
        assert!(
            reopened.set(RUN, clear).unwrap().to_bytes().unwrap() == after,
            "{name}"
        );
    }
}

#[test]
fn a_double_strike_cannot_silently_replace_single_strike() {
    let (_, bytes) = case(include_str!("strike.cases").lines().next().unwrap());
    let file = open_bytes(bytes.clone()).unwrap();
    let result = file.set(RUN, props! {Key::wire("dstrike")=>true});
    let error = result.unwrap_err();
    assert_eq!(error.code(), Code::UnsupportedCapability);
    assert_eq!(error.property_wire(), Some("strike"));
    assert!(file.to_bytes().unwrap() == bytes);
    let package = litchi_doc::Package::from_bytes(&bytes).unwrap();
    let result = package.edit_with_formatting(
        Default::default(),
        &[Assignment::Run(first(), RunValue::DoubleStrike(true))],
    );
    assert!(result.is_err());
}

fn check_masked(row: &str, key: &str, language: &str) {
    let (name, bytes) = case(row);
    let file = open_bytes(bytes.clone()).unwrap();
    let error = file
        .set(RUN, props! {Key::wire(key)=>language})
        .unwrap_err();
    assert_eq!(error.code(), Code::UnsupportedCapability, "{name}");
    assert_eq!(error.property_wire(), Some(key), "{name}");
    assert!(file.to_bytes().unwrap() == bytes);
    let lid = litchi_doc::formatting::language_id(language).unwrap();
    let value = match key {
        "lang.latin" => RunValue::LatinLanguage(lid),
        "lang.ea" => RunValue::EastAsianLanguage(lid),
        _ => RunValue::ComplexScriptLanguage(lid),
    };
    let package = litchi_doc::Package::from_bytes(&bytes).unwrap();
    assert!(
        package
            .edit_with_formatting(Default::default(), &[Assignment::Run(first(), value)])
            .is_err(),
        "{name}"
    );
}

#[test]
fn style_languages_can_mask_the_implicit_or_preselection_language() {
    for (name, lang) in [
        ("empty-switch-0-0", "en-US"),
        ("empty-switch-3-1", "en-US"),
        ("de-switch-5-1", "en-US"),
        ("mismatch-switch-4-1", "fr-FR"),
    ] {
        let row = include_str!("families.cases")
            .lines()
            .find(|r| r.starts_with(name))
            .unwrap();
        check_masked(row, "lang.latin", lang);
    }
}

#[test]
fn script_style_languages_survive_redundant_post_selection_operands() {
    let mut checked = 0;
    for row in include_str!("script.cases").lines() {
        let name = row.split_once('\t').unwrap().0;
        let (family, pattern) = name.split_once("-script-").unwrap();
        let key = if family == "ea" { "lang.ea" } else { "lang.cs" };
        let language = match (family, pattern) {
            ("ea", "0-0" | "0-2" | "0-4" | "2-0" | "2-2" | "2-4") => "zh-CN",
            ("ea", "0-3" | "0-5") => "ko-KR",
            ("ea", "2-1") => "ja-JP",
            ("cs", "0-0" | "0-2" | "0-4") => "ar-SA",
            ("cs", "0-3" | "0-5" | "1-3" | "1-5") => "hi-IN",
            ("cs", "1-1") => "he-IL",
            _ => continue,
        };
        check_masked(row, key, language);
        let control = name.replace("-script-", "-style-");
        let row = include_str!("operands.cases")
            .lines()
            .find(|r| r.starts_with(&control))
            .unwrap();
        check_masked(row, key, language);
        checked += 1;
    }
    assert_eq!(checked, 17);
}

#[test]
fn native_cell_edit_cannot_discard_single_strike_from_a_table_style() {
    let row = include_str!("tab.cases")
        .lines()
        .find(|s| s.starts_with("tab-11-350801\t"))
        .unwrap();
    let (_, bytes) = case(&row.replace("350801", "370801"));
    let file = open_bytes(bytes.clone()).unwrap();
    let cell = file.get("/body/tbl[1]/tr[1]/tc[1]/p[1]/r[1]").unwrap();
    assert!(
        cell.view()
            .format()
            .unwrap()
            .any(|p| p.key() == "strike" && p.to_string() == "true")
    );
    let package = litchi_doc::Package::from_bytes(&bytes).unwrap();
    let target = package.table_cells().unwrap()[0].target();
    for value in [false, true] {
        let edit = package.edit_with_formatting(
            Default::default(),
            &[Assignment::Run(target, RunValue::DoubleStrike(value))],
        );
        assert!(matches!(
            edit,
            Err(litchi_doc::package::edit::Error::Package(
                litchi_doc::Error::UnsupportedStructure(
                    litchi_doc::package::UnsupportedStructure::CharacterFormatting {
                        property: "strike"
                    }
                )
            ))
        ));
    }
    assert!(package.to_bytes().unwrap() == bytes);
}
