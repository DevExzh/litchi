#![cfg(feature = "rtf")]

use litchi_ops::{File, open_bytes, wire_props};

const FIRST: &str = "/section[1]";
const SECOND: &str = "/section[2]";
const TWO: &str = r"{\rtf1\ansi\sectd\pgnstarts4\pgncont\pgnlcrm\linemod3\pard A\par\sect\sectd\rtlsect\pgnucltr\pard B\par}";

fn get(file: &File, path: &str, key: &str) -> String {
    file.get(path)
        .unwrap()
        .view()
        .format()
        .unwrap()
        .find(|p| p.key() == key)
        .unwrap()
        .to_string()
}

#[test]
fn section_aliases_and_restart_round_trip_with_an_exact_inverse() {
    let source = open_bytes(TWO.as_bytes().to_vec()).unwrap();
    let result=source.edit(|edit|{
        edit.set(FIRST,wire_props!{"pageNumberFmt"=>"upperRoman","pageNumStart"=>8,"bidi"=>true,"lineNumbers"=>"page","lineNumberCountBy"=>3,"lineNumberDistance"=>180,"paperSrc.first"=>1,"paperSrc.other"=>2})?;
        Ok(())
    }).unwrap();
    let file = result.file();
    let bytes = file.to_bytes().unwrap();
    let output = std::str::from_utf8(&bytes).unwrap();
    assert!(output.contains(r"\pgnstarts8\pgnrestart"));
    assert!(!output.contains(r"\pgncont"));
    assert!(output.ends_with(r"\pard A\par\sect\sectd\rtlsect\pgnucltr\pard B\par}"));
    for (key, value) in [
        ("pageStart", "8"),
        ("pageNumFmt", "upperRoman"),
        ("direction", "rtl"),
        ("lineNumbers", "restartPage"),
        ("lineNumberCountBy", "3"),
        ("lineNumberDistance", "180"),
        ("paperSrc.first", "1"),
        ("paperSrc.other", "2"),
    ] {
        assert_eq!(get(file, FIRST, key), value);
        assert_eq!(
            bytes,
            file.set(FIRST, wire_props! {key=>value})
                .unwrap()
                .to_bytes()
                .unwrap()
        );
    }
    assert_eq!(get(file, SECOND, "pageNumFmt"), "upperLetter");
    assert_eq!(
        result
            .patch()
            .inverse()
            .apply(file)
            .unwrap()
            .to_bytes()
            .unwrap(),
        TWO.as_bytes()
    );
    assert_eq!(
        file.dump()
            .unwrap()
            .warnings()
            .iter()
            .filter(|w| w.message().contains("section settings"))
            .count(),
        1
    );
}

#[test]
fn selections_compare_each_section_and_reject_duplicates_in_both_orders() {
    use litchi_core::selector::{Path, Scope};
    use litchi_ops::query::Query;
    let source = open_bytes(TWO.as_bytes().to_vec()).unwrap();
    let all = Query::parse("section")
        .unwrap()
        .with_scope(Scope::Path(Box::new(Path::parse("/").unwrap())));
    let file = source.set(all, wire_props! {"pageStart"=>4}).unwrap();
    assert_eq!(get(&file, FIRST, "pageStart"), "4");
    assert_eq!(get(&file, SECOND, "pageStart"), "4");
    assert!(
        String::from_utf8(file.to_bytes().unwrap())
            .unwrap()
            .contains(r"\pgnstarts4\pgnrestart")
    );
    for props in [
        wire_props! {"pageStart"=>4,"pageNumberStart"=>5},
        wire_props! {"pageNumberStart"=>5,"pageStart"=>4},
        wire_props! {"dir"=>"ltr","direction"=>"rtl"},
        wire_props! {"paperSrc.first"=>1,"lineNumberCountBy"=>0},
    ] {
        assert!(source.set(FIRST, props).is_err());
    }
    assert_eq!(source.to_bytes().unwrap(), TWO.as_bytes());
}

#[test]
fn line_numbering_respects_explicit_counts_and_binary_groups() {
    let mut bytes = br"{\rtf1\ansi\sectd\linemod7\pard A{\pict\pngblip\bin4 ".to_vec();
    bytes.extend_from_slice(&[0xff, b'{', b'}', b'\\']);
    bytes.extend_from_slice(br"}B\par}");
    let source = open_bytes(bytes.clone()).unwrap();
    for props in [
        wire_props! {"lineNumberCountBy"=>7,"lineNumbers"=>"section"},
        wire_props! {"lineNumbers"=>"section","lineNumberCountBy"=>7},
    ] {
        let file = source.set(FIRST, props).unwrap();
        assert_eq!(get(&file, FIRST, "lineNumberCountBy"), "7");
        assert_eq!(get(&file, FIRST, "lineNumbers"), "restartSection");
        assert!(
            file.to_bytes()
                .unwrap()
                .ends_with(&bytes[bytes.iter().position(|b| *b == 0xff).unwrap()..])
        );
    }
}

#[test]
fn distinct_sections_share_a_commit() {
    let source = open_bytes(TWO.as_bytes().to_vec()).unwrap();
    let result = source
        .edit(|edit| {
            edit.set(FIRST, wire_props! {"pageStart"=>6})?;
            edit.set(SECOND, wire_props! {"lineNumbers"=>"continuous"})?;
            Ok(())
        })
        .unwrap();
    assert_eq!(result.diagnostics().commits(), 1);
    assert_eq!(get(result.file(), FIRST, "pageStart"), "6");
    assert_eq!(get(result.file(), SECOND, "lineNumberCountBy"), "1");
}

#[test]
fn word_repeats_the_same_section_setup_after_fields() {
    let path = concat!(
        env!("CARGO_MANIFEST_DIR"),
        "/../../test-data/microsoft-office/word/word-layout-extensions.rtf"
    );
    let bytes = std::fs::read(path).unwrap();
    let file = open_bytes(bytes.clone()).unwrap();
    let edited = file
        .set(
            FIRST,
            wire_props! {"pageStart"=>8,"pageNumFmt"=>"lowerRoman"},
        )
        .unwrap();
    let out = edited.to_bytes().unwrap();
    let reset = br"\sectd ";
    let count = bytes.windows(reset.len()).filter(|w| *w == reset).count();
    assert!(count > 1);
    assert_eq!(
        out.windows(br"\pgnstarts8".len())
            .filter(|w| *w == br"\pgnstarts8")
            .count(),
        count
    );
    assert_eq!(get(&edited, FIRST, "pageNumFmt"), "lowerRoman");
    assert_eq!(get(&edited, FIRST, "pageStart"), "8");
}

#[test]
fn stored_numbering_settings_need_their_enabling_controls() {
    let source = open_bytes(
        br"{\rtf1\ansi\sectd\pgnstarts4\pgncont\pard A\par\sect\sectd\lineppage\pard B\par}"
            .to_vec(),
    )
    .unwrap();
    for (path, key) in [
        (FIRST, "pageStart"),
        (SECOND, "pageStart"),
        (SECOND, "lineNumbers"),
    ] {
        assert!(
            !source
                .get(path)
                .unwrap()
                .view()
                .format()
                .unwrap()
                .any(|p| p.key() == key)
        );
    }
    let restarted = source
        .set(SECOND, wire_props! {"pageStart"=>1,"lineNumbers"=>"page"})
        .unwrap();
    assert_eq!(get(&restarted, SECOND, "pageStart"), "1");
    assert_eq!(get(&restarted, SECOND, "lineNumberCountBy"), "1");
    assert_eq!(get(&restarted, SECOND, "lineNumbers"), "restartPage");
    let raw = restarted.to_bytes().unwrap();
    let text = std::str::from_utf8(&raw).unwrap();
    assert!(text.contains(r"\pgnstarts1\pgnrestart"));
    assert!(text.contains(r"\linemod1"));
    assert_eq!(
        raw,
        restarted
            .set(SECOND, wire_props! {"lineNumbers"=>"page","pageStart"=>1})
            .unwrap()
            .to_bytes()
            .unwrap()
    );
    for properties in [
        wire_props! {"lineNumbers"=>"page","lineNumberCountBy"=>3},
        wire_props! {"lineNumberCountBy"=>3,"lineNumbers"=>"page"},
    ] {
        let file = source.set(SECOND, properties).unwrap();
        assert_eq!(get(&file, SECOND, "lineNumberCountBy"), "3");
    }
}

#[test]
fn an_implicit_following_section_cannot_inherit_an_edit() {
    let bytes = br"{\rtf1\ansi\sectd\pard A1\par A2\par\sect\pard B1\par B2\par}";
    let file = open_bytes(bytes.to_vec()).unwrap();
    for (key, value) in [
        ("lineNumbers", "continuous"),
        ("lineNumberCountBy", "4"),
        ("lineNumberDistance", "180"),
        ("pageStart", "1"),
        ("pageNumFmt", "upperRoman"),
        ("direction", "rtl"),
        ("paperSrc.first", "2"),
        ("paperSrc.other", "3"),
    ] {
        let error = file.set(FIRST, wire_props! {key=>value}).unwrap_err();
        assert!(
            error.message().contains(r"Add \sectd after its \sect"),
            "{error}"
        );
        assert_eq!(
            error.code(),
            litchi_ops::Code::UnsupportedCapability,
            "{key}"
        );
    }
    assert_eq!(file.to_bytes().unwrap(), bytes);
}

#[test]
fn a_terminal_section_break_has_no_inheriting_paragraph() {
    for suffix in ["}", "\r\n}", "}\0", " \t\r\n}\0", " \n \0}"] {
        let input = format!(r"{{\rtf1\ansi\sectd\pard A\par\sect{suffix}");
        let file = open_bytes(input.into_bytes()).unwrap();
        let edited = file.set(FIRST, wire_props! {"pageStart"=>1}).unwrap();
        assert_eq!(get(&edited, FIRST, "pageStart"), "1");
        assert!(edited.to_bytes().unwrap().ends_with(suffix.as_bytes()));
    }
    let empty = open_bytes(br"{\rtf1\ansi\sectd\pard A\par\sect\par}".to_vec()).unwrap();
    assert!(empty.set(FIRST, wire_props! {"pageStart"=>1}).is_err());
}
