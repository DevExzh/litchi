use super::property;
use litchi_ops::{Key, open_bytes, props};

const FIRST: &str = "/body/p[1]/r[1]";

#[test]
fn palette_growth_reserves_undefined_references_in_every_destination() {
    for word in [
        "cf",
        "cb",
        "acf",
        "highlight",
        "chcbpat",
        "chcfpat",
        "ulc",
        "brdrcf",
        "cfpat",
        "cbpat",
        "clcbpat",
        "clcfpat",
        "trcbpat",
        "trcfpat",
        "clcfpatraw",
        "pncf",
    ] {
        let source = format!(
            r"{{\rtf1{{\colortbl;\red12;}}{{\*\private{{\{word}5 text}}}}\pard A {{\cf2 one}}\par}}"
        );
        let result = open_bytes(source.as_bytes())
            .unwrap()
            .set(FIRST, props! {Key::wire("color")=>"#123456"})
            .unwrap();
        let raw = String::from_utf8(result.to_bytes().unwrap()).unwrap();
        assert!(
            raw.contains(r"{\colortbl;\red12;;;;;\red18\green52\blue86;}"),
            "{word}: {raw}"
        );
        assert_eq!(property(&result, "/body/p[1]/r[2]", "color"), "auto");
    }
}

#[test]
fn styles_and_list_bullets_keep_their_original_references() {
    let raw = br"{\rtf1\ansi{\fonttbl{\f0 Arial;}}{\stylesheet{\s1\cf4 Heading;}}{\*\listtable{\list{\listlevel\levelnfc23{\leveltext\'01\u8226 ?;}{\levelnumbers;}\f1\fi-360\li720}\listid1}}\pard\cbpat2\f0 A {\b b}\par}";
    let file = open_bytes(raw).unwrap();
    let edited = file
        .set(
            FIRST,
            props! {Key::wire("font")=>"Foo",Key::wire("fill")=>"#123456"},
        )
        .unwrap();
    let bytes = String::from_utf8(edited.to_bytes().unwrap()).unwrap();
    assert!(bytes.contains(r"{\f2\fnil\uc1 Foo;}"), "{bytes}");
    assert!(
        bytes.contains(r"{\colortbl;;;;;\red18\green52\blue86;}"),
        "{bytes}"
    );
    assert_eq!(property(&edited, "/body/p[1]/r[2]", "font"), "Arial");
    assert!(file.set(FIRST, props! {Key::wire("font")=>""}).is_err());
}

#[test]
fn missing_palette_does_not_recolor_other_runs() {
    let file = open_bytes(br"{\rtf1\ansi\pard\cf1 A {\cf1\b one}\par}").unwrap();
    let commit = file
        .edit(|e| e.set(FIRST, props! {Key::wire("color")=>"#123456"}))
        .unwrap();
    assert_eq!(property(commit.file(), FIRST, "color"), "#123456");
    assert_eq!(property(commit.file(), "/body/p[1]/r[2]", "color"), "auto");
    assert_eq!(
        commit
            .patch()
            .inverse()
            .apply(commit.file())
            .unwrap()
            .to_bytes()
            .unwrap(),
        file.to_bytes().unwrap()
    );
}
