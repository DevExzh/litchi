//! Comments in parts that give namespace prefixes a second meaning.
use super::{
    File,
    marks::{add, check, set},
    open_bytes, prop,
    regressions::document,
};
use litchi_ops::{
    BatchItem, BatchMode, Code, ItemResult,
    batch::{Options, Unsupported},
};

const P: &str = "/body/p[1]";
const C: &str = "/body/p[1]/comment[1]";
const EXT: &str = "urn:org:documentfoundation:names:experimental:office:xmlns:loext:1.0";
const TEXT: &str = "urn:oasis:names:tc:opendocument:xmlns:text:1.0";
const NOTE: &str = r#"<office:annotation office:name="9"><text:p>Old</text:p></office:annotation>"#;
const END: &str = r#"<office:annotation-end office:name="9"/>"#;

pub(super) fn source(body: &str) -> File {
    let xml = String::from_utf8(document("", "").to_bytes().unwrap()).unwrap();
    let xml = xml.replace("<office:text>", &format!("<office:text>{body}"));
    open_bytes(xml.replace("<office:document ", &format!(r#"<office:document xmlns:loext="{EXT}" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:meta="urn:oasis:names:tc:opendocument:xmlns:meta:1.0" xmlns:x="urn:one" "#)).into_bytes()).unwrap()
}

pub(super) fn refused(file: &File, item: BatchItem<'_>, name: &str) {
    let original = file.to_bytes().unwrap();
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let error = match file.batch(std::slice::from_ref(&item), mode) {
            Err(e) => e,
            Ok(commit) => {
                assert_eq!(commit.file().to_bytes().unwrap(), original);
                let ItemResult::Failed(e) = &commit.value()[0] else {
                    panic!("{item:?}")
                };
                e.clone()
            },
        };
        assert_eq!(error.code(), Code::UnsupportedProperty, "{error:?}");
        assert_eq!(error.property_wire(), Some(name));
        assert!(
            error
                .message()
                .contains("namespace prefixes a second meaning"),
            "{error}"
        );
        assert_eq!(file.to_bytes().unwrap(), original);
    }
}

#[test]
fn insertion_inside_a_span_refuses_each_new_field() {
    let file = source(&format!(
        r#"<text:p><text:span xmlns:loext="urn:foreign" xmlns:meta="urn:other" xmlns:dc="urn:foreign">a{NOTE}{END}b</text:span></text:p>"#
    ));
    for (key, value) in [
        ("ParentId", "9"),
        ("done", "true"),
        ("RESOLVED", "true"),
        ("initials", "RS"),
        ("date", "2026-12-01"),
        ("runStart", "0"),
        ("range", "false"),
        ("runEnd", "0"),
        ("endParagraph", "1"),
    ] {
        let props = [("text", "Reply"), (key, value)];
        let mut item = add(P, "comment", &props);
        item.index = Some(0);
        refused(&file, item, key);
    }
    for (key, value) in [
        ("AUTHOR", "Rose"),
        ("resolved", "true"),
        ("done", "false"),
        ("initials", "RS"),
        ("date", "2026-12-01"),
    ] {
        let props = [("text", "Edited"), (key, value)];
        let item = set(C, &props);
        refused(&file, item.clone(), key);
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let opts = Options::new().mode(mode).unsupported(Unsupported::Warn);
            let result = file.batch_with(std::slice::from_ref(&item), &opts).unwrap();
            let ItemResult::Applied(applied) = &result.value()[0] else {
                panic!("{key}")
            };
            assert_eq!(applied.warnings[0].property_wire(), Some(key));
            check(result.file(), C, &[("text", "Edited")]);
        }
    }
}

#[test]
fn paragraph_prefix_combinations_never_publish_an_extended_comment() {
    for mask in 0..32 {
        let mut bindings = String::new();
        for (i, name) in ["loext", "office", "dc", "meta", "text"].iter().enumerate() {
            if mask & (1 << i) != 0 {
                bindings.push_str(&format!(r#" xmlns:{name}="urn:foreign-{name}""#));
            }
        }
        let tag = if mask & 16 == 0 { "text:p" } else { "t:p" };
        let file = source(&format!(
            r#"<{tag} xmlns:t="{TEXT}"{bindings}>a</{tag}><text:p xmlns:office="urn:else">b</text:p>"#
        ));
        refused(
            &file,
            add(
                P,
                "comment",
                &[
                    ("text", "Parent"),
                    ("range", "true"),
                    ("endParagraph", "2"),
                    ("done", "true"),
                ],
            ),
            "range",
        );
    }
}

#[test]
fn unusual_parts_use_the_original_unnamed_comment() {
    for declaration in [
        r#"xmlns:loext="urn:foreign""#,
        r#"xmlns:officeooo="urn:two""#,
        &format!(r#"xmlns:j="{EXT}""#),
    ] {
        let file = source(&format!("<text:p {declaration}>a</text:p>"));
        refused(
            &file,
            add(P, "comment", &[("text", "parent"), ("done", "true")]),
            "done",
        );
        let item = add(P, "comment", &[("text", "Old"), ("author", "Ann")]);
        let updated = file.batch(&[item], BatchMode::Atomic).unwrap().into_file();
        check(&updated, C, &[("text", "Old"), ("author", "Ann")]);
        let xml = String::from_utf8(updated.to_bytes().unwrap()).unwrap();
        assert!(xml.contains("<office:annotation><dc:creator>Ann</dc:creator><text:p>Old</text:p></office:annotation>"));
        assert!(prop(&updated, C, "range").is_none());
        assert!(
            !updated
                .dump()
                .unwrap()
                .items()
                .iter()
                .any(|i| i.kind.as_deref() == Some("comment"))
        );
    }
}

#[test]
fn repeated_bindings_and_foreign_extensions_are_ordinary() {
    let file = source(&format!(
        r#"<text:p xmlns:loext="{EXT}" xmlns:x="urn:one" xmlns:y="urn:other"><!-- xmlns:office="urn:foreign" -->a</text:p>"#
    ));
    let item = add(P, "comment", &[("text", "New"), ("done", "true")]);
    let updated = file.batch(&[item], BatchMode::Atomic).unwrap().into_file();
    check(&updated, C, &[("text", "New"), ("done", "true")]);
}

const OFFICE: &str = "urn:oasis:names:tc:opendocument:xmlns:office:1.0";
const Q: &str = "/body/p[2]";

fn remove(path: &str) -> BatchItem<'_> {
    let mut item = BatchItem::new("remove");
    item.path = Some(path.into());
    item
}

// An unusual document uses the original XML deletion. A paragraph
// removal does not move a surviving marker or remove it as a side effect.
fn removed_body(file: &File, path: &str, remaining: &str) {
    let expected = source(remaining).to_bytes().unwrap();
    let item = remove(path);
    assert_eq!(
        file.apply(&item).unwrap().file().to_bytes().unwrap(),
        expected
    );
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let commit = file.batch([&item], mode).unwrap();
        assert_eq!(commit.file().to_bytes().unwrap(), expected);
    }
}

#[test]
fn legacy_paragraph_removal_is_a_plain_deletion() {
    let note = NOTE.replace("office:name=", r#"x:info="keep" office:name="#);
    let first = format!(r#"<text:p xmlns:x="urn:producer">a{note}b</text:p>"#);
    let second = format!("<text:p>c{END}d</text:p>");
    let file = source(&format!("{first}{second}"));
    removed_body(&file, P, &second);
    removed_body(&file, Q, &first);
}

#[test]
fn legacy_removal_keeps_a_rebound_end_but_reversing_it_is_refused() {
    for alias in ["meta", "dc", "j"] {
        let file = source(&format!(
            r#"<text:p>a{NOTE}b</text:p><text:p xmlns:{alias}="{OFFICE}">c<{alias}:annotation-end {alias}:name="9"/>d</text:p>"#
        ));
        assert!(prop(&file, C, "range").is_none());
        let last = format!(
            r#"<text:p xmlns:{alias}="{OFFICE}">c<{alias}:annotation-end {alias}:name="9"/>d</text:p>"#
        );
        removed_body(&file, P, &last);
        removed_body(&file, C, &format!("<text:p>ab</text:p>{last}"));
        removed_body(&file, Q, &format!("<text:p>a{NOTE}b</text:p>"));
        let mut item = BatchItem::new("move");
        item.path = Some(Q.into());
        item.index = Some(0);
        refused(&file, item, "range");
        let error = file.swap(P, Q).unwrap_err();
        assert_eq!(error.property_wire(), Some("range"));
    }
}

#[test]
fn local_state_must_not_travel_to_the_other_endpoint() {
    let note = NOTE.replace("office:name=", r#"j:resolved="true" office:name="#);
    let file = source(&format!(
        r#"<text:p xmlns:j="{EXT}">a{note}b</text:p><text:p>c{END}d</text:p>"#
    ));
    removed_body(&file, P, &format!("<text:p>c{END}d</text:p>"));
    removed_body(
        &file,
        Q,
        &format!(r#"<text:p xmlns:j="{EXT}">a{note}b</text:p>"#),
    );
    let removed = file.remove(C).unwrap();
    let raw = String::from_utf8(removed.to_bytes().unwrap()).unwrap();
    assert!(!raw.contains("annotation"));
}

#[test]
fn legacy_removals_outside_a_range_or_including_both_ends_still_work() {
    let file = source(&format!(
        r#"<text:p xmlns:officeooo="urn:foreign">a{NOTE}b{END}</text:p><text:p>other</text:p>"#
    ));
    check(&file.remove(P).unwrap(), P, &[("text", "other")]);
    check(&file.remove(Q).unwrap(), C, &[("text", "Old")]);
}

#[test]
fn rebound_start_is_not_paired_by_its_root_spelling() {
    let file = source(&format!(
        r#"<text:p xmlns:office="urn:foreign">{NOTE}</text:p><text:p>c{END}d</text:p>"#
    ));
    for key in ["id", "parentId", "range", "runEnd", "endParagraph"] {
        assert!(prop(&file, C, key).is_none(), "{key}");
    }
}

#[test]
fn original_header_read_and_text_replacement_are_preserved() {
    let header = r#"<dc:creator xml:lang = "en"><![CDATA[Ann]]></dc:creator>"#;
    let file = |extra: &str| {
        source(&format!(
            r#"<text:p xmlns:officeooo="urn:other"><office:annotation>{header}{extra}<text:p>Old</text:p></office:annotation></text:p>"#
        ))
    };
    let initials = file("<meta:creator-initials>AB</meta:creator-initials>");
    check(&initials, C, &[("text", "ABOld"), ("author", "")]);
    let err = initials
        .batch(&[set(C, &[("text", "new")])], BatchMode::Atomic)
        .unwrap_err();
    assert_eq!(err.code(), Code::UnsupportedCapability);
    assert!(err.message().contains("a non-text element"));
    // A legacy text replacement copies the original tag verbatim. The
    // fragment validator rejects its whitespace around the equals sign.
    let error = file("")
        .batch(&[set(C, &[("text", "new")])], BatchMode::Atomic)
        .unwrap_err();
    assert_eq!(error.code(), Code::CorruptFile);
    assert!(error.message().contains("AttributeSeparation"));
    let header = r#"<dc:creator xml:lang="en"><![CDATA[Ann]]></dc:creator>"#;
    let plain = source(&format!(
        r#"<text:p xmlns:officeooo="urn:other"><office:annotation>{header}<text:p>Old</text:p></office:annotation></text:p>"#
    ));
    let changed = plain
        .batch(&[set(C, &[("text", "new")])], BatchMode::Atomic)
        .unwrap()
        .into_file();
    assert!(
        String::from_utf8(changed.to_bytes().unwrap())
            .unwrap()
            .contains(header)
    );
    check(&changed, C, &[("text", "new")]);
}

#[test]
fn inherited_producer_bindings_cannot_escape_their_scope() {
    for (start, end, first, last) in [
        (
            "<text:p xmlns:y=\"urn:outer\"><text:span xmlns:y=\"urn:inner\">",
            "</text:span></text:p>",
            " y:info=\"keep\"",
            "",
        ),
        (
            "<text:p xmlns:y=\"urn:one\">",
            "</text:p>",
            " y:info=\"keep\"",
            "",
        ),
        ("<text:p>", "</text:p>", "", " y:info=\"keep\""),
    ] {
        let note = NOTE.replace("office:name=", &format!("{first} office:name="));
        let close = END.replace("office:name=", &format!("{last} office:name="));
        for dest in ["", r#" xmlns:y="urn:other""#] {
            if !last.is_empty() && dest.is_empty() {
                continue;
            }
            let file = source(&format!(
                "{start}a{note}b{end}<text:p{dest}>c{close}d</text:p>"
            ));
            removed_body(&file, P, &format!("<text:p{dest}>c{close}d</text:p>"));
            removed_body(&file, Q, &format!("{start}a{note}b{end}"));
            refused(
                &file,
                set(C, &[("text", "Updated"), ("Done", "true")]),
                "Done",
            );
        }
    }
}

#[test]
fn local_marker_declarations_and_nested_rebindings_are_unusual() {
    for body in [
        format!(r#"<text:p>{}</text:p>"#,NOTE.replace("office:name=",r#"xmlns:y="urn:one" office:name="#)),
        format!(r#"<text:p>{NOTE}{}</text:p>"#, END.replace("office:name=",r#"xmlns:y="urn:one" office:name="#)),
        format!(r#"<text:p xmlns:y="urn:one"><text:span xmlns:y="urn:two">word</text:span>{}</text:p>"#,NOTE.replace("office:name=",r#"y:flag="yes" office:name="#)),
        r#"<text:p xmlns:y="urn:one"><office:annotation><text:p><y:extra/></text:p></office:annotation></text:p>"#.into(),
    ] {
        let file=source(&body);
        refused(&file,add(P,"comment",&[("text","Reply"),("done","true")]),"done");
    }
}

#[test]
fn new_replies_do_not_make_the_next_edit_unusual() {
    let file = document("", "<text:p>word</text:p>");
    let mut current = file.clone();
    for item in [
        add(P, "comment", &[("text", "hello"), ("done", "true")]),
        add(P, "comment", &[("text", "reply"), ("parentId", "1")]),
        set(C, &[("done", "false")]),
    ] {
        let done = current.batch(&[item], BatchMode::Atomic).unwrap();
        assert_eq!(
            done.patch()
                .inverse()
                .apply(done.file())
                .unwrap()
                .to_bytes()
                .unwrap(),
            current.to_bytes().unwrap()
        );
        current = open_bytes(done.file().to_bytes().unwrap()).unwrap();
    }
    let raw = String::from_utf8(current.to_bytes().unwrap()).unwrap();
    assert!(raw.contains("<office:text xmlns:loext="));
    check(&current, "/body/p[1]/comment[2]", &[("parentId", "1")]);
}

#[test]
fn ordered_range_moves_use_the_original_paragraph_bytes() {
    let a = "<text:p>Intro</text:p>";
    let b = &format!("<text:p>A{NOTE}B</text:p>");
    let c = "<text:p>middle</text:p>";
    let d = &format!("<text:p>C{END}D</text:p>");
    let last = r#"<text:p xmlns:loext="urn:foreign">elsewhere</text:p>"#;
    let original = source(&format!("{a}{b}{c}{d}{last}"));
    for (path, index, order) in [
        (Q, 0, [b.as_str(), a, c, d.as_str()]),
        (Q, 2, [a, c, b, d]),
        ("/body/p[4]", 2, [a, b, d, c]),
    ] {
        let mut item = BatchItem::new("move");
        item.path = Some(path.into());
        item.index = Some(index);
        let expected = source(&format!("{}{last}", order.join("")));
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let commit = original.batch([&item], mode).unwrap();
            assert_eq!(
                commit.file().to_bytes().unwrap(),
                expected.to_bytes().unwrap()
            );
        }
    }
    let mut reversed = BatchItem::new("move");
    reversed.path = Some(Q.into());
    reversed.index = Some(4);
    refused(&original, reversed, "range");
}

#[test]
fn moving_a_fragment_cannot_drop_a_marker_binding() {
    let file = source(&format!(
        r#"<text:p xmlns:y="urn:producer">a{}b</text:p><text:p>c</text:p>"#,
        NOTE.replace("office:name=", r#"y:flag="keep" office:name="#)
    ));
    let mut item = BatchItem::new("move");
    item.path = Some(C.into());
    item.to = Some(Q.into());
    item.index = Some(0);
    refused(&file, item, "range");
}

// These small substitutions are the complete changes made by the original
// CLI on the flat document. Compare the entire output, including the part
// around the edit and the locally declared prefixes.
#[test]
fn unusual_documents_keep_original_commands_and_errors() {
    let point = "<office:annotation><text:p>Old</text:p></office:annotation>";
    let first = format!("<text:p>A{point}</text:p>");
    let second = "<text:p>B</text:p>";
    let mut move_note = BatchItem::new("move");
    move_note.path = Some(C.into());
    move_note.to = Some(Q.into());
    let mut move_p = BatchItem::new("move");
    move_p.path = Some(Q.into());
    move_p.index = Some(0);
    let mut swap = BatchItem::new("swap");
    swap.path = Some(P.into());
    swap.path2 = Some(Q.into());
    let added =
        "<office:annotation><dc:creator>Ed</dc:creator><text:p>C</text:p></office:annotation>";
    let original = format!("{first}{second}");
    let replace = "<office:annotation><text:p>C</text:p></office:annotation>";
    let cases = [
        (
            add(P, "comment", &[("text", "C"), ("author", "Ed")]),
            original.replace(point, &format!("{point}{added}")),
        ),
        (set(C, &[("text", "C")]), original.replace(point, replace)),
        (remove(C), original.replace(point, "")),
        (
            move_note,
            format!("<text:p>A</text:p><text:p>B{point}</text:p>"),
        ),
        (remove(Q), first.clone()),
        (move_p, format!("{second}{first}")),
        (swap, format!("{second}{first}")),
        (set(P, &[("text", "C")]), original.replace(">A<", ">C<")),
        (
            set(C, &[("text", "first\nsecond")]),
            original.replace("Old", "first<text:line-break/>second"),
        ),
    ];
    let controls = "OfficeCLI text controls are not integrated for this command target";
    let errors = [
        (add(P, "comment", &[("text", "first\nsecond")]), controls),
        (add(P, "comment", &[("text", "first\rsecond")]), controls),
        (add(P, "comment", &[("text", "first\u{b}second")]), controls),
        (
            add("/body", "toc", &[("title", "X")]),
            "this ODT document gives namespace prefixes a second meaning",
        ),
        (remove("/toc[1]"), "requested toc was not found at byte 1"),
        (
            set("/toc[1]", &[("title", "X")]),
            "requested toc was not found at byte 1",
        ),
    ];
    for mask in 0..64 {
        let mut suffix = format!(r#"<text:p xmlns:officeooo="urn:local-{mask}""#);
        for (i, key) in ["office", "loext", "dc", "meta", "style", "fo"]
            .iter()
            .enumerate()
        {
            if mask & (1 << i) != 0 {
                suffix.push_str(&format!(r#" xmlns:{key}="urn:other-{key}""#));
            }
        }
        suffix.push_str(">E</text:p>");
        let file = source(&format!("{original}{suffix}"));
        let bytes = file.to_bytes().unwrap();
        let xml = std::str::from_utf8(&bytes).unwrap();
        for (item, changed) in &cases {
            let commit = file.apply(item).unwrap();
            assert!(commit.value().warnings.is_empty());
            assert_eq!(
                commit.file().to_bytes().unwrap(),
                xml.replace(&original, changed).as_bytes(),
                "{mask} {item:?}"
            );
        }
        let append = add("/body", "paragraph", &[("text", "C")]);
        let copy = file.apply(&append).unwrap();
        assert_eq!(
            copy.file().to_bytes().unwrap(),
            xml.replace("</office:text>", "<text:p>C</text:p></office:text>")
                .as_bytes()
        );
        let page = set(Q, &[("pageBreakBefore", "true")]);
        let style = r#"<office:automatic-styles><style:style style:name="litchi_P1" style:family="paragraph"><style:paragraph-properties fo:break-before="page"/></style:style></office:automatic-styles>"#;
        let expected = xml
            .replace("<office:automatic-styles/>", style)
            .replace(second, r#"<text:p text:style-name="litchi_P1">B</text:p>"#);
        assert_eq!(
            file.apply(&page).unwrap().file().to_bytes().unwrap(),
            expected.as_bytes()
        );
        for (item, expected) in &errors {
            let error = file.apply(item).unwrap_err();
            assert_eq!(error.message(), *expected);
            assert_eq!(file.to_bytes().unwrap(), bytes);
        }
    }
}

#[test]
fn unavailable_fields_precede_the_legacy_control_check() {
    let file = source(r#"<text:p xmlns:officeooo="urn:other">a</text:p>"#);
    for values in [
        [("text", "a\rb"), ("DoNE", "true")],
        [("DoNE", "true"), ("text", "a\rb")],
    ] {
        refused(&file, add(P, "comment", &values), "DoNE");
    }
    let ordinary = source("<text:p>test</text:p>");
    for text in ["a\nb", "a\rb", "a\u{b}b"] {
        let result = ordinary
            .apply(add(P, "comment", &[("text", text)]))
            .unwrap();
        check(result.file(), C, &[("text", "a\nb")]);
    }
}

#[test]
fn writer_prefixes_occupied_on_the_root_block_extensions() {
    for prefix in [
        "loext",
        "officeooo",
        "dc",
        "meta",
        "style",
        "fo",
        "office",
        "text",
    ] {
        // Only the basic body namespaces are present in this fixture.
        // Use an alias when the conventional spelling belongs to the producer.
        let raw = document(
            "",
            &format!("<text:p>one{NOTE}</text:p><text:p>two</text:p>"),
        )
        .to_bytes()
        .unwrap();
        let xml = String::from_utf8(raw)
            .unwrap()
            .replace(&format!("xmlns:{prefix}="), "xmlns:alias=")
            .replace(&format!("<{prefix}:"), "<alias:")
            .replace(&format!("</{prefix}:"), "</alias:")
            .replace(&format!(" {prefix}:"), " alias:")
            .replacen(' ', &format!(r#" xmlns:{prefix}="urn:custom" "#), 1)
            .replace(">two", &format!(r#" {prefix}:flag="Keep">two"#));
        let file = open_bytes(xml.into_bytes()).unwrap();
        refused(
            &file,
            add(P, "comment", &[("text", "new"), ("DoNe", "true")]),
            "DoNe",
        );
        refused(&file, set(C, &[("ReSolved", "true")]), "ReSolved");
        refused(&file, add(P, "comment", &[("parentId", "9")]), "parentId");
    }
}

#[test]
fn registered_comment_spellings_share_text_admission() {
    let unusual = source(r#"<text:p xmlns:loext="urn:foreign">one</text:p>"#);
    let ordinary = source("<text:p>one</text:p>");
    for alias in ["comment", "annotation", "AnNoTaTiOn"] {
        let props = [("text", "first\nsecond"), ("DoNe", "true")];
        let command = add(P, alias, &props);
        refused(&unusual, command.clone(), "DoNe");
        let error = unusual.apply(&command).unwrap_err();
        assert_eq!(error.property_wire(), Some("DoNe"));
        let plain = add(P, alias, &props[..1]);
        assert_eq!(
            unusual.apply(&plain).unwrap_err().code(),
            Code::UnsupportedCapability
        );
        let result = ordinary.apply(&command).unwrap();
        check(
            result.file(),
            C,
            &[("text", "first\nsecond"), ("done", "true")],
        );
    }
}

// The root and local declaration spellings have the same expanded names.
fn encoded_office(suffix: &str, nested: bool, force_legacy: bool, producer: bool) -> File {
    let uri = format!("{}{suffix}", OFFICE.strip_suffix('0').unwrap());
    let local = if nested {
        format!(r#" xmlns:office="{uri}""#)
    } else {
        String::new()
    };
    let info = if producer { r#"y:info="keep" "# } else { "" };
    let note = NOTE.replace("office:name=", &format!("{info}office:name="));
    let body = format!(
        r#"<text:p xmlns:y="urn:producer"{local}>a{note}b</text:p><text:p{local}>c{END}d</text:p>"#
    );
    let blank = litchi_ops::create(super::FileFormat::Odt).unwrap();
    super::list_regressions::modify(&blank, |name, mut xml| {
        if name == "content.xml" {
            if !nested {
                xml = xml.replace(OFFICE, &uri);
            }
            if force_legacy {
                xml = xml.replace(
                    "office:version=",
                    r#"xmlns:loext="urn:foreign" office:version="#,
                );
            }
            xml = xml.replace("<office:text>", &format!("<office:text>{body}"));
        }
        Some(xml)
    })
}

#[test]
fn encoded_office_markers_keep_their_classification() {
    for nested in [false, true] {
        for suffix in ["&#48;", "&#x30;", "0"] {
            let file = encoded_office(suffix, nested, false, true);
            refused(&file, set(C, &[("DoNe", "true")]), "DoNe");
            refused(&file, add(Q, "comment", &[("parentId", "9")]), "parentId");
            let before = super::list_regressions::part(&file, "content.xml");
            let (prefix, body) = before.split_once("<office:text>").unwrap();
            let (_, remaining) = body.split_once("b</text:p>").unwrap();
            let expected = format!("{prefix}<office:text>{remaining}");
            for commit in [
                file.apply(remove(P)).unwrap().into_file(),
                file.batch([remove(P)], BatchMode::Atomic)
                    .unwrap()
                    .into_file(),
                file.batch([remove(P)], BatchMode::BestEffort)
                    .unwrap()
                    .into_file(),
            ] {
                assert_eq!(
                    super::list_regressions::part(&commit, "content.xml"),
                    expected
                );
            }
            let ordinary = encoded_office(suffix, nested, false, false);
            let changed = ordinary.apply(set(C, &[("done", "true")])).unwrap();
            check(changed.file(), C, &[("done", "true"), ("range", "true")]);
        }
    }
}

#[test]
fn encoded_range_order_is_checked_even_with_an_unrelated_collision() {
    for nested in [false, true] {
        for suffix in ["&#48;", "&#x30;", "0"] {
            let file = encoded_office(suffix, nested, true, false);
            let mut item = BatchItem::new("move");
            item.path = Some(Q.into());
            item.index = Some(0);
            refused(&file, item, "range");
            assert_eq!(file.swap(P, Q).unwrap_err().property_wire(), Some("range"));
        }
    }
}

#[test]
fn equivalent_namespace_values_allow_safe_comment_moves() {
    for (a, b) in [
        ("urn:one&amp;two", "urn:one&#38;two"),
        ("urn:one&#x26;two", "urn:one&amp;two"),
        ("urn:&lt;&gt;&quot;&apos;", "urn:&#60;&#62;&#34;&#39;"),
        ("urn:one\ttwo", "urn:one two"),
        ("urn:one\r\ntwo", "urn:one two"),
    ] {
        let note = NOTE.replace("office:name=", r#"y:info="keep" office:name="#);
        let file = source(&format!(
            r#"<text:p xmlns:y="{a}">a{note}</text:p><text:p xmlns:y="{b}">b</text:p>"#
        ));
        let mut item = BatchItem::new("move");
        item.path = Some(C.into());
        item.to = Some(Q.into());
        let moved = file.apply(&item).unwrap();
        check(moved.file(), "/body/p[2]/comment[1]", &[("text", "Old")]);
    }
}

#[test]
fn undecodable_namespace_declarations_are_unusual() {
    for bad in ["&missing;", "&#x110000;", "&#0;", "&#xZZ;"] {
        let original =
            String::from_utf8(source("<text:p>text</text:p>").to_bytes().unwrap()).unwrap();
        for tag in ["<office:document", "<text:p"] {
            let xml = original.replacen(tag, &format!(r#"{tag} xmlns:unknown="urn:{bad}""#), 1);
            let tree = litchi_odt::body::Tree::build(&xml, None).unwrap();
            assert!(
                tree.view(&xml, None).has_rebound_prefixes(),
                "{bad} on {tag}"
            );
        }
    }
}
