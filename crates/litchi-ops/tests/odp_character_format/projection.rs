//! The searchable text and its source ranges must agree at every boundary.
use super::{URL, deck, displayed, markup, replace};

fn forms(text: &str) -> [String; 3] {
    [
        text.to_owned(),
        format!("<text:span>{text}</text:span>"),
        format!(r#"<text:a xlink:href="{URL}">{text}</text:a>"#),
    ]
}

#[test]
fn xml_whitespace_and_unicode_spaces_are_distinct() {
    for (raw, gap) in [
        ("&#160;&#xA0;", "\u{a0}\u{a0}"),
        ("&#8239;", "\u{202f}"),
        ("\u{2003}", "\u{2003}"),
        ("&#x3000;", "\u{3000}"),
    ] {
        for body in forms(&format!("Read{raw}docs")) {
            let f = deck(&body);
            let before = format!("Read{gap}docs");
            assert_eq!(displayed(&f), before);
            let next = replace(&f, "docs", "help");
            assert_eq!(displayed(&next), format!("Read{gap}help"));
            assert!(markup(&next).contains(raw));
            assert_eq!(displayed(&replace(&f, &before, "done")), "done");
        }
    }
}

#[test]
fn explicit_control_allows_a_following_literal_space() {
    for (xml, c) in [
        ("<text:s/>", " "),
        ("<text:tab/>", "\t"),
        ("<text:line-break/>", "\n"),
    ] {
        for (first, last) in forms("Read").into_iter().zip(forms(" docs")) {
            let f = deck(&format!("{first}{xml}{last}"));
            assert_eq!(displayed(&f), format!("Read{c} docs"));
            let next = replace(&f, "docs", "help");
            assert_eq!(displayed(&next), format!("Read{c} help"));
            assert!(markup(&next).contains(xml));
        }
    }
}

#[test]
fn impress_whitespace_pairs_between_words() {
    // Rows and columns are literal space, text:s, tab, break and NBSP.
    // Controls between links belong outside the text:a elements.
    let parts = [
        " ",
        "<text:s/>",
        "<text:tab/>",
        "<text:line-break/>",
        "&#160;",
    ];
    let expected = [
        [" ", "  ", " \t", " \n", " \u{a0}"],
        ["  ", "  ", " \t", " \n", " \u{a0}"],
        ["\t ", "\t ", "\t\t", "\t\n", "\t\u{a0}"],
        ["\n ", "\n ", "\n\t", "\n\n", "\n\u{a0}"],
        ["\u{a0} ", "\u{a0} ", "\u{a0}\t", "\u{a0}\n", "\u{a0}\u{a0}"],
    ];
    for (i, x) in parts.iter().enumerate() {
        for (j, y) in parts.iter().enumerate() {
            for text in [
                format!("A{x}{y}B"),
                format!("<text:span>A{x}{y}B</text:span>"),
                format!("<text:span>A{x}</text:span><text:span>{y}B</text:span>"),
                format!(
                    r#"<text:span><text:a xlink:href="{URL}">A</text:a>{x}{y}<text:a xlink:href="{URL}">B</text:a></text:span>"#
                ),
            ] {
                assert_eq!(
                    displayed(&deck(&text)),
                    format!("A{}B", expected[i][j]),
                    "{text}"
                );
            }
        }
    }
}
#[test]
fn opaque_text_never_uses_offsets_from_the_next_run() {
    for (element, shown) in [
        (
            "<text:ruby><text:ruby-base>A</text:ruby-base><text:ruby-text>echo</text:ruby-text></text:ruby>",
            "A",
        ),
        (
            "<text:note><text:note-citation>echo</text:note-citation></text:note>",
            "",
        ),
        (
            "<office:annotation><dc:creator xmlns:dc=\"http://purl.org/dc/elements/1.1/\">echo</dc:creator></office:annotation>",
            "",
        ),
    ] {
        let prefix = format!("<text:span>{element}</text:span>");
        for suffix in forms("Read docs") {
            let f = deck(&format!("{prefix}{suffix}"));
            for old in ["Read", "docs"] {
                let next = replace(&f, old, "Use");
                assert_eq!(
                    displayed(&next),
                    format!("{shown}{}", "Read docs".replace(old, "Use"))
                );
                assert!(markup(&next).contains(&prefix));
            }
        }
    }
}

#[test]
fn replacing_a_word_keeps_the_rest_of_its_source_spelling() {
    let raw = "Read&#x20; \t&#32;do&#99;s &amp; &#x41;\n  again";
    for body in forms(raw) {
        let f = deck(&body);
        for word in ["Read", "docs", "again"] {
            let next = replace(&f, word, "help");
            let before = if word == "docs" { "do&#99;s" } else { word };
            assert!(
                markup(&next).contains(&body.replace(before, "help")),
                "{word}: {}",
                markup(&next)
            );
        }
    }
}

#[test]
fn random_replacements_follow_the_visible_text_model() {
    let prefixes = [
        ("", ""),
        (
            "<text:span><text:ruby><text:ruby-base>漢</text:ruby-base><text:ruby-text>Alpha echo</text:ruby-text></text:ruby></text:span>",
            "漢",
        ),
        (
            "<text:span><text:note><text:note-citation>Alpha</text:note-citation></text:note></text:span>",
            "",
        ),
        ("<text:page-number>9</text:page-number>", "9"),
        (
            "<office:annotation><dc:creator xmlns:dc=\"http://purl.org/dc/elements/1.1/\">Alpha</dc:creator></office:annotation>",
            "",
        ),
    ];
    let gaps = [
        (" ", " "),
        (" \r\n ", " "),
        ("&#32;", " "),
        ("<![CDATA[ ]]>&#32;", " "),
        ("&#32;<![CDATA[ ]]>", " "),
        ("<text:s/> ", "  "),
        ("<text:s text:c='2'/>", "  "),
        ("<text:tab/> ", "\t "),
        ("<text:line-break/> ", "\n "),
        ("&#160;", "\u{a0}"),
        ("\u{202f}", "\u{202f}"),
        ("\u{3000}", "\u{3000}"),
        ("&#8195;", "\u{2003}"),
    ];
    let mut state = 78231u32;
    let mut choose = |n: usize| {
        state = state.wrapping_mul(1664525).wrapping_add(1013904223);
        (state as usize >> 8) % n
    };
    for _ in 0..96 {
        let (prefix, shown) = prefixes[choose(prefixes.len())];
        let (raw, gap) = gaps[choose(gaps.len())];
        let shape = choose(3);
        let left = &forms(["Alpha", "Al<![CDATA[pha]]>", "Al&#112;ha"][choose(3)])[shape];
        let right = &forms(["Beta", "<![CDATA[Bet]]>a", "B&#101;ta"][choose(3)])[shape];
        let body = if gap == " " && choose(2) == 0 {
            let mixed = format!("<![CDATA[Alpha  ]]>{raw}<![CDATA[ Beta]]>");
            format!("{prefix}{}!", forms(&mixed)[shape])
        } else {
            format!("{prefix}{left}{raw}{right}!")
        };
        let mut f = deck(&body);
        let mut text = format!("{shown}Alpha{gap}Beta!");
        assert_eq!(displayed(&f), text, "{body}");
        for (old, values) in [
            ("Alpha", ["Go ", "Go", "Go  now", ""]),
            ("Beta", ["New", " New", "New  word", ""]),
            ("!", ["!", ".", " end", "?"]),
        ] {
            let value = values[choose(values.len())];
            f = replace(&f, old, value);
            text = text.replace(old, value);
            assert_eq!(
                displayed(&f),
                text,
                "{body} {old} -> {value:?} {}",
                markup(&f)
            );
            assert!(markup(&f).contains(prefix));
        }
    }
}

#[test]
fn a_word_edit_does_not_rewrite_a_distant_gap_or_a_field_neighbor() {
    let adjacent = format!(
        r#"<text:a xlink:href="{URL}">first </text:a><text:a xlink:href="{URL}"> last</text:a>"#
    );
    for body in [
        format!("{adjacent} Read"),
        "<text:page-number>7</text:page-number> Read".to_owned(),
        "Read &#x20;<text:page-number>7</text:page-number>".to_owned(),
        "a>Read&#x20; &#32;more".to_owned(),
    ] {
        let next = replace(&deck(&body), "Read", "Show");
        assert!(
            markup(&next).contains(&body.replace("Read", "Show")),
            "{body}: {}",
            markup(&next)
        );
    }
}

#[test]
fn multiple_replacements_preserve_their_original_boundaries() {
    for body in forms("First&#32;between\n  Last") {
        let next = replace(&deck(&body), "between", "");
        assert_eq!(displayed(&next), "First  Last");
        let saved = replace(&next, "Last", "End ");
        assert_eq!(displayed(&saved), "First  End ");
        assert_eq!(displayed(&replace(&saved, "  End ", "!")), "First!");
    }
}

#[test]
fn a_control_with_a_separate_close_owns_its_entire_range() {
    let control = r#"<text:s text:c="2"> </text:s>"#;
    for body in forms(&format!("Read{control}docs")) {
        let f = deck(&body);
        let before = displayed(&f);
        let next = replace(&f, &before, "New");
        assert_eq!(displayed(&next), "New");
        assert!(!markup(&next).contains("</text:s>"));
    }
}
#[test]
fn equal_replacements_keep_references_and_controls_in_place() {
    for body in forms("Read&#x20;d&#111;cs") {
        let f = deck(&body);
        let next = replace(&f, "Read docs", "Read docs");
        assert_eq!(markup(&next), markup(&f));
    }
}

#[test]
fn a_splice_cannot_form_a_cdata_end_in_character_data() {
    for (raw, old, new, escaped) in [
        ("v[i[j]] >= 0", " ", "", "v[i[j]]&gt;=0"),
        ("xxRead>zz", "Read", "]]", "xx]]&gt;zz"),
        ("xx]Read>zz", "Read", "]", "xx]]&gt;zz"),
        ("xx]]Re&#97;d>zz", "Read", "", "xx]]&gt;zz"),
        ("xxRead&gt;zz", "Read", "]]", "xx]]&gt;zz"),
        ("xx]]<text:s/>>zz", " ", "", "xx]]&gt;zz"),
    ] {
        for body in forms(raw) {
            let original = deck(&body);
            let saved = if raw == "v[i[j]] >= 0" {
                original
                    .set(
                        "/",
                        litchi_ops::props! {
                            litchi_ops::Key::wire("find") => old,
                            litchi_ops::Key::wire("replace") => new
                        },
                    )
                    .unwrap()
            } else {
                replace(&original, old, new)
            };
            assert_eq!(displayed(&saved), displayed(&original).replace(old, new));
            assert!(markup(&saved).contains(escaped), "{body}");
        }
    }
}

#[test]
fn cdata_edges_share_the_pending_space_with_adjacent_text() {
    for content in [
        "Read <![CDATA[ docs]]>",
        "Read<![CDATA[ docs]]>",
        "<![CDATA[Read ]]> docs",
        "<![CDATA[Read ]]><![CDATA[ docs]]>",
        "Read&#32;<![CDATA[ docs]]>",
        "Read <![CDATA[  ]]><![CDATA[ docs]]>",
        "Read<![CDATA[]]> docs",
        "Read <![CDATA[]]>docs",
        "Read <![CDATA[]]> docs",
        "Read<![CDATA[]]>&#32;docs",
        "Read<![CDATA[]]><![CDATA[ ]]>docs",
        "<![CDATA[]]>Read docs<![CDATA[]]>",
        "Re<![CDATA[]]>ad docs",
    ] {
        for body in forms(content) {
            let file = deck(&body);
            assert_eq!(displayed(&file), "Read docs");
            for old in ["Read", "docs", "Read docs", "Read ", " docs", "Read  docs"] {
                let changed = if old == "Read  docs" {
                    file.set(
                        "/",
                        litchi_ops::props! {
                            litchi_ops::Key::wire("find") => old,
                            litchi_ops::Key::wire("replace") => "Go"
                        },
                    )
                    .unwrap()
                } else {
                    replace(&file, old, "Go")
                };
                assert_eq!(
                    displayed(&changed),
                    "Read docs".replace(old, "Go"),
                    "{body} {old:?}"
                );
            }
        }
    }
}
