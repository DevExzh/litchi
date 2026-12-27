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
