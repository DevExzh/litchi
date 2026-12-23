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
            raw.contains(r"{\colortbl;\red12;\uc1;\uc1;\uc1;\uc1;\red18\green52\blue86;}"),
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
        bytes.contains(r"{\colortbl;\uc1;\uc1;\uc1;\uc1;\red18\green52\blue86;}"),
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

#[test]
fn one_edit_owns_the_whole_resource_batch() {
    use litchi_ops::{BatchItem, BatchMode, Props};
    let bytes = format!(r"{{\rtf1\ansi {}}}", r"\pard X\par ".repeat(80));
    let file = open_bytes(bytes.as_bytes()).unwrap();
    let mut items = Vec::new();
    for n in 1..=80 {
        let mut item = BatchItem::new("set");
        item.path = Some(format!("/body/p[{n}]/r[1]").into());
        item.props = Some(
            Props::new()
                .with(Key::wire("color"), format!("#12{n:02X}34"))
                .with(Key::wire("font"), format!("Face {}", n % 10)),
        );
        items.push(item);
    }
    let result = file.batch(items, BatchMode::Atomic).unwrap();
    assert_eq!(result.diagnostics().commits(), 1);
    let output = result.file().to_bytes().unwrap();
    assert_eq!(
        String::from_utf8_lossy(&output).matches("Face ").count(),
        10
    );
    for n in 1..=80 {
        let path = format!("/body/p[{n}]/r[1]");
        assert_eq!(
            property(result.file(), &path, "color"),
            format!("#12{n:02X}34")
        );
        assert_eq!(
            property(result.file(), &path, "font"),
            format!("Face {}", n % 10)
        );
    }
    assert_eq!(
        result
            .patch()
            .inverse()
            .apply(result.file())
            .unwrap()
            .to_bytes()
            .unwrap(),
        bytes.as_bytes()
    );
}

#[test]
fn a_replanned_target_does_not_publish_speculative_entries() {
    use litchi_ops::BatchMode;
    let file = open_bytes(br"{\rtf1{\colortbl;}A}").unwrap();
    let items = [
        super::item(FIRST, props! {Key::wire("color")=>"auto"}),
        super::item(
            FIRST,
            props! {Key::wire("color")=>"#112233", Key::wire("font")=>"Tango"},
        ),
        super::item(
            FIRST,
            props! {Key::wire("fill")=>"#335577", Key::wire("font")=>"Bravo"},
        ),
    ];
    let changed = file.batch(items, BatchMode::Atomic).unwrap();
    let bytes = String::from_utf8(changed.file().to_bytes().unwrap()).unwrap();
    assert_eq!(bytes.matches("Tango;").count(), 1);
    assert_eq!(bytes.matches("Bravo;").count(), 1);
    assert_eq!(property(changed.file(), FIRST, "font"), "Bravo");
    assert_eq!(property(changed.file(), FIRST, "color"), "#112233");
    assert_eq!(property(changed.file(), FIRST, "fill"), "#335577");
}

#[test]
fn adding_a_fill_preserves_undefined_text_colors_on_writer_files() {
    for (raw, path) in [
        (
            include_bytes!(
                "../../../../test-data/libreoffice-core/sw/qa/extras/rtfexport/data/fdo39001.rtf"
            )
            .as_slice(),
            "/body/p[3]/r[1]",
        ),
        (
            include_bytes!("../../../../test-data/rtf/para-bottom-margin.rtf").as_slice(),
            FIRST,
        ),
    ] {
        let file = open_bytes(raw).unwrap();
        let changed = file
            .set(path, props! {Key::wire("fill")=>"#FF0000"})
            .unwrap();
        let saved = changed.to_bytes().unwrap();
        let reopened = open_bytes(saved.as_slice()).unwrap();
        assert_eq!(property(&reopened, path, "fill"), "#FF0000");
        for node in reopened.query("r").unwrap() {
            let node = node.unwrap();
            let run = node.as_rtf().unwrap().as_run().unwrap();
            assert_eq!(run.format().foreground_color(), None);
        }
        let foreground = file
            .set(path, props! {Key::wire("color")=>"#123456"})
            .unwrap();
        assert_eq!(property(&foreground, path, "color"), "#123456");
    }
}
