//! Unified RTF parts: sections, bookmarks, fields, tables of
//! contents, tab stops, text boxes and shapes, read through the DOCX paths
//! and property names, and written by native source splicing.

#![cfg(feature = "rtf")]

use litchi_ops::{Code, File, NewNode, open_bytes, props};

fn fixture() -> Vec<u8> {
    std::fs::read(
        std::path::Path::new(env!("CARGO_MANIFEST_DIR"))
            .join("../../test-data/unified-ops/acceptance-fixtures/parts.rtf"),
    )
    .expect("read fixture")
}

fn parts() -> File {
    open_bytes(fixture()).expect("open RTF")
}

fn reopen(file: &File) -> File {
    open_bytes(file.to_bytes().expect("publish")).expect("reopen")
}

fn prop(file: &File, path: &str, key: &str) -> Option<String> {
    let node = file
        .get(path)
        .unwrap_or_else(|error| panic!("{path}: {error}"));
    node.view()
        .format()
        .expect("format")
        .into_iter()
        .find(|prop| prop.key() == key)
        .map(|prop| prop.to_string())
}

fn text(file: &File, path: &str) -> String {
    file.get(path)
        .unwrap_or_else(|error| panic!("{path}: {error}"))
        .view()
        .text()
        .expect("text")
        .unwrap_or_default()
        .into_owned()
}

fn count(file: &File, query: &str) -> usize {
    file.query(query)
        .unwrap_or_else(|error| panic!("{query}: {error}"))
        .count()
}

/// The source bytes with exactly one replacement.
fn assert_one_splice(before: &File, after: &File, old: &str, new: &str) {
    let before = String::from_utf8(before.to_bytes().unwrap()).unwrap();
    let after = String::from_utf8(after.to_bytes().unwrap()).unwrap();
    assert_eq!(before.matches(old).count(), 1, "{old} occurs once");
    assert_eq!(after, before.replacen(old, new, 1));
}

#[test]
fn parts_read_through_docx_paths() {
    let file = parts();
    assert_eq!(count(&file, "section"), 2);
    assert_eq!(
        prop(&file, "/section[2]", "type").as_deref(),
        Some("continuous")
    );
    assert_eq!(
        prop(&file, "/section[2]", "orientation").as_deref(),
        Some("landscape")
    );
    assert_eq!(prop(&file, "/section[2]", "columns").as_deref(), Some("2"));
    assert_eq!(count(&file, "bookmark"), 2);
    assert_eq!(
        prop(&file, "/bookmark[1]", "name").as_deref(),
        Some("Intro")
    );
    assert_eq!(text(&file, "/bookmark[@name=Second]"), "Second");
    assert_eq!(count(&file, "field"), 3);
    assert_eq!(
        prop(&file, "/field[1]", "fieldType").as_deref(),
        Some("page")
    );
    assert_eq!(count(&file, "toc"), 1);
    assert_eq!(prop(&file, "/toc[1]", "levels").as_deref(), Some("1-3"));
    assert_eq!(
        prop(&file, "/toc[1]", "hyperlinks").as_deref(),
        Some("true")
    );
    assert_eq!(count(&file, "/body/p[1]/tab"), 2);
    assert_eq!(
        prop(&file, "/body/p[1]/tab[2]", "val").as_deref(),
        Some("right")
    );
    assert_eq!(
        prop(&file, "/body/p[1]/tab[2]", "leader").as_deref(),
        Some("dot")
    );
    assert_eq!(text(&file, "/body/textbox[1]"), "Boxed text");
    assert_eq!(
        prop(&file, "/body/shape[1]", "name").as_deref(),
        Some("Box1")
    );
    assert_eq!(
        prop(&file, "/body/shape[1]", "geometry").as_deref(),
        Some("rect")
    );
}

#[test]
fn field_and_toc_sets_rewrite_the_instruction_only() {
    let file = parts();
    let edited = file
        .set(
            "/field[2]",
            props! { litchi_ops::Key::wire("instruction") => "SECTIONPAGES" },
        )
        .unwrap();
    assert_one_splice(&file, &edited, "{ NUMPAGES }", "{ SECTIONPAGES }");
    let edited = reopen(&edited);
    assert_eq!(
        prop(&edited, "/field[2]", "fieldType").as_deref(),
        Some("sectionpages")
    );
    let toc = file
        .set(
            "/toc[1]",
            props! { litchi_ops::Key::wire("levels") => "1-2", litchi_ops::Key::wire("hyperlinks") => false, litchi_ops::Key::wire("pageNumbers") => false },
        )
        .unwrap();
    assert_one_splice(
        &file,
        &toc,
        r#"{ TOC \\o "1-3" \\h \\z }"#,
        r#"{ TOC \\o "1-2" \\z \\n }"#,
    );
    let toc = reopen(&toc);
    assert_eq!(prop(&toc, "/toc[1]", "levels").as_deref(), Some("1-2"));
    assert_eq!(
        prop(&toc, "/toc[1]", "hyperlinks").as_deref(),
        Some("false")
    );
    assert_eq!(
        prop(&toc, "/toc[1]", "pageNumbers").as_deref(),
        Some("false")
    );
    // Read-only keys are refused.
    let error = file
        .set(
            "/field[1]",
            props! { litchi_ops::Key::wire("fieldType") => "date" },
        )
        .unwrap_err();
    assert_eq!(error.code(), Code::UnsupportedCapability);
    let without = file.remove("/field[1]").unwrap();
    assert_eq!(count(&without, "field"), 2);
}

#[test]
fn bookmarks_rename_and_remove() {
    let file = parts();
    let renamed = file
        .set(
            "/bookmark[1]",
            props! { litchi_ops::Key::wire("name") => "Opening" },
        )
        .unwrap();
    assert_one_splice(
        &file,
        &renamed,
        r"{\*\bkmkstart Intro}Intro{\*\bkmkend Intro}",
        r"{\*\bkmkstart Opening}Intro{\*\bkmkend Opening}",
    );
    let renamed = reopen(&renamed);
    assert_eq!(text(&renamed, "/bookmark[@name=Opening]"), "Intro");
    let error = file
        .set(
            "/bookmark[1]",
            props! { litchi_ops::Key::wire("name") => "Second" },
        )
        .unwrap_err();
    assert_eq!(error.code(), Code::DuplicateName, "{error}");
    let removed = reopen(&file.remove("/bookmark[@name=Second]").unwrap());
    assert_eq!(count(&removed, "bookmark"), 1);
    assert_eq!(text(&removed, "/body/p[4]"), text(&file, "/body/p[4]"));
}

#[test]
fn tab_stops_set_add_and_remove() {
    let file = parts();
    let edited = file
        .set(
            "/body/p[1]/tab[2]",
            props! { litchi_ops::Key::wire("val") => "center", litchi_ops::Key::wire("leader") => "none" },
        )
        .unwrap();
    assert_one_splice(&file, &edited, r"\tqr\tldot\tx5760", r"\tqc\tx5760");
    let edited = reopen(&edited);
    assert_eq!(
        prop(&edited, "/body/p[1]/tab[2]", "val").as_deref(),
        Some("center")
    );
    assert_eq!(
        prop(&edited, "/body/p[1]/tab[1]", "pos").as_deref(),
        Some("1440")
    );
    // Setting what a stop holds is an exact no-op.
    let same = file
        .set(
            "/body/p[1]/tab[1]",
            props! { litchi_ops::Key::wire("pos") => 1440, litchi_ops::Key::wire("val") => "left" },
        )
        .unwrap();
    assert_eq!(same.to_bytes().unwrap(), file.to_bytes().unwrap());
    let added = file
        .add(
            "/body/p[1]",
            NewNode::wire("tab")
                .prop(litchi_ops::Key::wire("pos"), 2880)
                .prop(litchi_ops::Key::wire("val"), "decimal"),
        )
        .unwrap();
    assert_eq!(added.path.to_string(), "/body/p[1]/tab[2]");
    let added = reopen(&added.file);
    assert_eq!(count(&added, "/body/p[1]/tab"), 3);
    assert_eq!(
        prop(&added, "/body/p[1]/tab[2]", "val").as_deref(),
        Some("decimal")
    );
    let error = file
        .add(
            "/body/p[1]",
            NewNode::wire("tab").prop(litchi_ops::Key::wire("val"), "left"),
        )
        .unwrap_err();
    assert_eq!(error.code(), Code::MissingProperty);
    let error = file
        .add(
            "/body/p[1]",
            NewNode::wire("tab").prop(litchi_ops::Key::wire("pos"), 1440),
        )
        .unwrap_err();
    assert_eq!(error.code(), Code::InvalidValue);
    let removed = reopen(&file.remove("/body/p[1]/tab[1]").unwrap());
    assert_eq!(count(&removed, "/body/p[1]/tab"), 1);
    assert_eq!(
        prop(&removed, "/body/p[1]/tab[1]", "pos").as_deref(),
        Some("5760")
    );
    let first = reopen(
        &file
            .add(
                "/body/p[2]",
                NewNode::wire("tab").prop(litchi_ops::Key::wire("pos"), 720),
            )
            .unwrap()
            .file,
    );
    assert_eq!(
        prop(&first, "/body/p[2]/tab[1]", "pos").as_deref(),
        Some("720")
    );
    assert_eq!(text(&first, "/body/p[2]"), text(&file, "/body/p[2]"));
}

#[test]
fn section_sets_rewrite_page_setup_controls() {
    let file = parts();
    let edited = file
        .set(
            "/section[2]",
            props! { litchi_ops::Key::wire("orientation") => "portrait", litchi_ops::Key::wire("columns") => 1, litchi_ops::Key::wire("type") => "nextPage" },
        )
        .unwrap();
    let edited = reopen(&edited);
    assert_eq!(
        prop(&edited, "/section[2]", "orientation").as_deref(),
        Some("portrait")
    );
    assert_eq!(
        prop(&edited, "/section[2]", "columns").as_deref(),
        Some("1")
    );
    assert_eq!(
        prop(&edited, "/section[2]", "type").as_deref(),
        Some("nextPage")
    );
    assert_eq!(
        prop(&edited, "/section[1]", "pageWidth"),
        prop(&file, "/section[1]", "pageWidth")
    );
    let margin = file
        .set(
            "/section[1]",
            props! { litchi_ops::Key::wire("marginLeft") => "1.5in" },
        )
        .unwrap();
    assert_one_splice(&file, &margin, r"\marglsxn1440", r"\marglsxn2160");
    let page = file
        .set("/section[1]", litchi_ops::wire_props! {"pageStart"=>3})
        .unwrap();
    assert_eq!(
        prop(&page, "/section[1]", "pageStart").as_deref(),
        Some("3")
    );
}

#[test]
fn read_only_parts_refuse_writes() {
    let file = parts();
    for (path, key) in [("/body/textbox[1]", "width"), ("/body/shape[1]", "width")] {
        let error = file
            .set(path, props! { litchi_ops::Key::wire(key) => "1in" })
            .unwrap_err();
        assert_eq!(error.code(), Code::UnsupportedCapability, "{path}");
        let error = file.remove(path).unwrap_err();
        assert_eq!(error.code(), Code::UnsupportedCapability, "{path}");
    }
    let error = file.remove("/section[1]").unwrap_err();
    assert_eq!(error.code(), Code::UnsupportedCapability);
}

#[test]
fn numbering_and_direction_ignore_embedded_section_breaks() {
    for body in [
        r"{\shp{\*\shpinst{\sp{\sn wzName}{\sv A\sect B}}}}",
        r"{\object\objemb{\*\objdata 00{\field{\*\fldinst PAGE}{\fldrslt A\sect B}}00}{\result Test}}",
    ] {
        let input = format!(
            r"{{\rtf1\ansi\sectd\cols2\pard Begin {body} End\par\sect\sectd\cols4\pard Control\par}}"
        );
        let file = open_bytes(input.as_bytes().to_vec()).unwrap();
        let edited = file
            .set(
                "/section[1]",
                litchi_ops::wire_props! {
                    "pageStart"=>7,"pageNumFmt"=>"lowerRoman","direction"=>"rtl"
                },
            )
            .unwrap();
        assert_eq!(
            prop(&edited, "/section[1]", "pageNumFmt").as_deref(),
            Some("lowerRoman")
        );
        assert_eq!(prop(&edited, "/section[2]", "pageStart"), None);
        assert_eq!(prop(&edited, "/section[2]", "direction"), None);
        assert!(
            String::from_utf8(edited.to_bytes().unwrap())
                .unwrap()
                .contains(body)
        );
        let error = file
            .set(
                "/section[1]",
                litchi_ops::wire_props! {"columns.separator"=>true},
            )
            .unwrap_err();
        assert_eq!(error.code(), Code::UnsupportedProperty);
    }
}

#[test]
fn bookmark_rename_finds_an_escaped_name_by_its_place() {
    let dropdown = r"{\field\fldpriv{\*\fldinst FORMTEXT }{\fldrslt Value}}";
    // The bookmark that the object data hides makes the place ambiguous.
    for (neighbor, name, found) in [
        (r"{\object\objemb{\*\objdata 00{\field{\*\fldinst PAGE}{\fldrslt {\*\bkmkstart Other}Held{\*\bkmkend Other}}}00}{\result Test}}".to_owned(), "Other", false),
        (format!("{dropdown} xx {dropdown}"), "Bookmark Copy 1", true),
        (r"{\field\fldpriv{\*\fldinst FORMTEXT {\*\formfield{\fftype0{\*\ffname }}}}{\fldrslt Value}}".to_owned(), "0", true),
    ] {
        let input = format!(
            r"{{\rtf1\ansi\pard Begin {{\*\bkmkstart T\u97?rget}}Main{{\*\bkmkend T\u97?rget}} Middle {neighbor} End\par}}"
        );
        let file = open_bytes(input.as_bytes().to_vec()).unwrap();
        let result = file.set(
            "/bookmark[1]",
            props! { litchi_ops::Key::wire("name") => name },
        );
        if found {
            let next = result.unwrap();
            let bytes = next.to_bytes().unwrap();
            let expected = input.replace(r"T\u97?rget", name);
            assert_eq!(bytes, expected.as_bytes());
        } else {
            assert_eq!(result.unwrap_err().code(), Code::DuplicateName);
        }
        assert_eq!(file.to_bytes().unwrap(), input.as_bytes());
    }
}

#[test]
fn bookmark_rename_preserves_numbering_notes_and_form_fields_verbatim() {
    for (fragment, name) in [
        (
            r"{\*\pnseclvl1\pndec{\pntxta {\*\bkmkstart Other}Held{\*\bkmkend Other}}}",
            "Fresh",
        ),
        (
            r"{\super\chftn}{\footnote\pard\plain {\super\chftn}{\*\bkmkstart Other}Held{\*\bkmkend Other}\par}",
            "Fresh",
        ),
        (
            r"{\field\fldpriv{\*\fldinst FORMTEXT {\*\formfield{\fftype0{\*\ffname }}}}{\fldrslt Value}}",
            "Bookmark",
        ),
        (
            r"{\field\fldpriv{\*\fldinst FORMDROPDOWN }{\fldrslt Value}} y {\field\fldpriv{\*\fldinst FORMDROPDOWN }{\fldrslt Value}}",
            "Bookmark_Copy_01",
        ),
    ] {
        let input = format!(
            r"{{\rtf1\ansi\pard Begin {{\*\bkmkstart Target}}L {fragment} R{{\*\bkmkend Target}} End\par}}"
        );
        let file = open_bytes(input.as_bytes().to_vec()).unwrap();
        let after = file
            .set(
                "/bookmark[1]",
                props! { litchi_ops::Key::wire("name") => name },
            )
            .unwrap();
        assert_eq!(
            after.to_bytes().unwrap(),
            input.replace("Target", name).as_bytes()
        );
        assert_eq!(
            prop(&reopen(&after), "/bookmark[1]", "name").as_deref(),
            Some(name)
        );
    }
}

#[test]
fn remove_a_leading_tab_without_a_paragraph_reset() {
    let file = open_bytes(br"{\rtf1\ansi\tx720 One\par Two\par}".as_slice()).unwrap();
    let edit = file.edit(|e| e.remove("/body/p[1]/tab[1]")).unwrap();
    let after = reopen(edit.file());
    assert_eq!(count(&after, "/body/p[1]/tab"), 0);
    assert_eq!(count(&after, "/body/p[2]/tab"), 1);
    assert_eq!(text(&after, "/body/p[1]"), "One");
}
