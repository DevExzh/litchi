use super::*;

fn warnings(result: &str) -> String {
    let data = format!(
        r#"{{\rtf1\ansi{{\colortbl;\red18\green52\blue86;}}\pard X{{\field{{\*\fldinst HYPERLINK "old"}}{{\fldrslt {result}}}}}\par}}"#
    );
    let dump = open_bytes(data.into_bytes()).unwrap().dump().unwrap();
    dump.warnings()
        .iter()
        .map(|e| e.message())
        .collect::<Vec<_>>()
        .join(" ")
}

#[test]
fn dump_names_unrepresented_character_properties() {
    for control in [
        r"\strike",
        r"\highlight1",
        r"\super",
        r"\caps",
        r"\v",
        r"\chcbpat1",
        r"\expndtw20",
        r"\shad",
        r"\outl",
        r"\cs15",
        r"\ulc1",
        r"\f99",
        r"\cf99",
        r"\lang1033",
    ] {
        let warning = warnings(&format!(r"{{{control} Lab}}el"));
        let name = control.trim_end_matches(char::is_numeric);
        assert!(warning.contains(name), "{control}: {warning}");
    }
    assert!(warnings(r"{\ulhair Label}").contains("underline"));
    let mixed = warnings(r"{\b\i\fs20 Lab}{\uldb\cf1 el}");
    for key in ["bold", "italic", "size", "underline", "color"] {
        assert!(mixed.contains(key), "{key}: {mixed}");
    }
    for exact in [
        r"{\b\i\cf1\fs26\uldb Label}",
        r"{\strike\strike0 Label}",
        r"{\strike\plain Label}",
        r"{\strike }Label",
    ] {
        assert!(warnings(exact).is_empty(), "{exact}: {}", warnings(exact));
    }
}

#[test]
fn dump_names_each_missing_destination_without_payloads() {
    let warning = warnings(
        r"Label{\pict\pngblip 01}{\*\bkmkstart Mark}{\footnote secret}{\*\annotation text}{\*\objdata 00}{\*\unknown secret}",
    );
    for missing in [
        r"\pict",
        r"\bkmkstart",
        r"\footnote",
        r"\annotation",
        r"\objdata",
        r"\unknown",
    ] {
        assert!(warning.contains(missing), "{missing}: {warning}");
    }
    assert!(!warning.contains("secret"));
}
