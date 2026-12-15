//! List restarts, style changes, and the scope of Writer's counters.

use litchi_odt::flat::Document;

fn render(styles: &str, body: &str) -> String {
    let xml = format!(
        r#"<office:document xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0" office:version="1.3" office:mimetype="application/vnd.oasis.opendocument.text"><office:styles>{styles}</office:styles><office:body><office:text>{body}<text:p>End</text:p></office:text></office:body></office:document>"#
    );
    let doc = Document::from_bytes(xml.as_bytes()).unwrap();
    let text = doc.text().unwrap();
    let packaged = doc.to_package().unwrap().document().unwrap();
    let mut bytes = Vec::new();
    packaged
        .write_text_to(&mut bytes, Default::default())
        .unwrap();
    assert_eq!(text.as_bytes(), bytes);
    text.strip_suffix("\nEnd").unwrap().replace('\n', " ")
}

fn level(n: usize, format: &str, attrs: &str) -> String {
    if format == "bullet" {
        return format!(r#"<text:list-level-style-bullet text:level="{n}" text:bullet-char="◆"/>"#);
    }
    format!(
        r#"<text:list-level-style-number text:level="{n}" style:num-format="{format}" style:num-suffix="." text:display-levels="{n}" {attrs}/>"#
    )
}
fn style(name: &str, levels: &str) -> String {
    format!(r#"<text:list-style style:name="{name}">{levels}</text:list-style>"#)
}
fn levels() -> String {
    level(1, "1", "") + &level(2, "a", "") + &level(3, "i", "")
}
fn list(name: &str, attrs: &str, body: &str) -> String {
    let name = if name.is_empty() {
        String::new()
    } else {
        format!(r#"text:style-name="{name}""#)
    };
    format!("<text:list {name} {attrs}>{body}</text:list>")
}
fn item(text: &str, attrs: &str, inner: &str) -> String {
    format!("<text:list-item {attrs}><text:p>{text}</text:p>{inner}</text:list-item>")
}
fn rows(text: &str) -> String {
    text.chars().map(|c| item(&c.to_string(), "", "")).collect()
}
fn heading(text: &str, n: usize, attrs: &str) -> String {
    format!(r#"<text:h text:outline-level="{n}" {attrs}>{text}</text:h>"#)
}
fn outline(levels: &str) -> String {
    format!(
        r#"<text:outline-style style:name="Outline">{}</text:outline-style>"#,
        levels.replace("list-level-style-number", "outline-level-style")
    )
}

#[test]
fn formats_decorations_and_writer_number_ranges() {
    let pair = list("L", "", &rows("AB"));
    for (fmt, expected) in [
        ("1", "(4) A (5) B"),
        ("A", "(D) A (E) B"),
        ("a", "(d) A (e) B"),
        ("I", "(IV) A (V) B"),
        ("i", "(iv) A (v) B"),
        ("", "() A () B"),
        ("01", "(4) A (5) B"),
        ("001", "(4) A (5) B"),
        ("0001", "(4) A (5) B"),
        ("α", "(4) A (5) B"),
        ("А", "(4) A (5) B"),
        ("一", "(4) A (5) B"),
        ("bullet", "• A • B"),
    ] {
        let l = level(1, fmt, r#"text:start-value="4" style:num-prefix="(""#)
            .replace(r#"num-suffix=".""#, r#"num-suffix=")""#);
        assert_eq!(render(&style("L", &l), &pair), expected, "{fmt}");
    }
    for (fmt, start, expected) in [
        ("A", 0, "0. A A. B B. C"),
        ("A", 25, "Y. A Z. B AA. C"),
        ("A", 26, "Z. A AA. B AB. C"),
        ("A", 52, "AZ. A BA. B BB. C"),
        ("A", 702, "ZZ. A AAA. B AAB. C"),
        ("i", 0, "0. A i. B ii. C"),
        ("i", 49, "xlix. A l. B li. C"),
        ("i", 3999, "mmmcmxcix. A mmmm. B mmmmi. C"),
        ("i", 4000, "mmmm. A mmmmi. B mmmmii. C"),
        ("1", 0, "0. A 1. B 2. C"),
        ("1", 11, "11. A 12. B 13. C"),
        ("1", 9999, "9999. A 10000. B 10001. C"),
        ("1", 65534, "32767. A 32768. B 32769. C"),
    ] {
        let l = level(1, fmt, &format!(r#"text:start-value="{start}""#));
        assert_eq!(
            render(&style("L", &l), &list("L", "", &rows("ABC"))),
            expected
        );
    }
    for (fmt, first) in [("1", "1"), ("A", "A"), ("a", "a"), ("I", "I"), ("i", "i")] {
        let body = item("A", r#"text:start-value="0""#, "") + &rows("B");
        assert_eq!(
            render(&style("L", &level(1, fmt, "")), &list("L", "", &body)),
            format!("0. A {first}. B")
        );
    }
    for (sync, expected) in [
        ("false", "aa. A ab. B ac. C"),
        ("true", "aa. A bb. B cc. C"),
    ] {
        let l = level(
            1,
            "a",
            &format!(r#"style:num-letter-sync="{sync}" text:start-value="27""#),
        );
        assert_eq!(
            render(&style("L", &l), &list("L", "", &rows("ABC"))),
            expected
        );
    }
    for (prefix, suffix, expected) in [
        ("", "", "1 A 2 B"),
        ("Chapter ", " -", "Chapter 1 - A Chapter 2 - B"),
        ("§", ".", "§1. A §2. B"),
        ("", "&amp;", "1& A 2& B"),
        ("", " ", "1 A 2 B"),
        ("[", "]", "[1] A [2] B"),
        ("", "*", "1* A 2* B"),
    ] {
        let l = level(1, "1", &format!(r#"style:num-prefix="{prefix}""#))
            .replace(r#"num-suffix=".""#, &format!(r#"num-suffix="{suffix}""#));
        assert_eq!(render(&style("L", &l), &pair), expected);
    }
    let first = item("A", r#"text:start-value="4000""#, "") + &rows("B");
    assert_eq!(
        render(&style("L", &level(1, "I", "")), &list("L", "", &first)),
        "MMMM. A MMMMI. B"
    );
    assert_eq!(
        render(
            &style("L", &level(1, "i", r#"text:start-value="3998""#)),
            &list("L", "", &rows("ABCD"))
        ),
        "mmmcmxcviii. A mmmcmxcix. B mmmm. C mmmmi. D"
    );
    assert_eq!(
        render(
            &style("L", &level(1, "i", "")),
            &list(
                "L",
                "",
                &(rows("A") + &item("B", r#"text:start-value="0""#, "") + &rows("C"))
            )
        ),
        "i. A 0. B i. C"
    );
}

#[test]
fn continuation_is_separate_from_identity_and_style() {
    let styles = style("L", &levels()) + &style("K", &(level(1, "I", "") + &level(2, "A", "")));
    let first = list("L", r#"xml:id="one""#, &rows("AB"));
    let resume = list("L", r#"text:continue-numbering="true""#, &rows("D"));
    let explicit = list("L", r#"text:continue-list="one""#, &rows("E"));
    let other = list("K", r#"xml:id="two""#, &rows("C"));
    let independent = list("L", r#"xml:id="two""#, &rows("C"));
    let third = list("L", r#"text:continue-list="two""#, &rows("F"));
    for (tail, expected) in [
        (resume.clone(), "3. D"),
        (format!("{independent}{resume}"), "1. C 2. D"),
        (format!("{independent}{explicit}"), "1. C 3. E"),
        (format!("{other}{resume}"), "I. C 1. D"),
        (format!("{other}{explicit}"), "I. C 3. E"),
        (
            format!(
                "{other}{}",
                list(
                    "K",
                    r#"text:continue-list="one" text:continue-numbering="false""#,
                    &rows("D")
                )
            ),
            "I. C I. D",
        ),
        (format!("{explicit}{explicit}"), "3. E 4. E"),
        (
            format!(
                "{}{third}",
                list("K", r#"xml:id="two" text:continue-list="one""#, &rows("C"))
            ),
            "III. C 4. F",
        ),
        (format!("{independent}{explicit}{third}"), "1. C 3. E 2. F"),
        (
            format!(r#"<text:section text:name="S">{resume}</text:section>{explicit}"#),
            "3. D 4. E",
        ),
        (
            format!(
                r#"<table:table table:name="T"><table:table-column/><table:table-row><table:table-cell>{resume}</table:table-cell></table:table-row></table:table>{explicit}"#
            ),
            "3. D 4. E",
        ),
        (
            format!(
                "<text:p>Anchor<draw:frame><draw:text-box>{resume}</draw:text-box></draw:frame></text:p>{resume}"
            ),
            "Anchor 1. D 3. D",
        ),
        (
            format!(
                "<text:p>Anchor<draw:frame><draw:text-box>{resume}</draw:text-box></draw:frame></text:p>{explicit}"
            ),
            "Anchor 1. D 3. E",
        ),
        (list("", r#"text:continue-list="one""#, &rows("D")), "• D"),
    ] {
        assert_eq!(
            render(&styles, &format!("{first}{tail}")),
            format!("1. A 2. B {expected}")
        );
    }
    let anon = list("L", "", &rows("A"));
    let promoted = list(
        "L",
        r#"text:continue-numbering="true" xml:id="one""#,
        &rows("B"),
    );
    assert_eq!(
        render(&styles, &format!("{anon}{promoted}{independent}{explicit}")),
        "1. A 2. B 1. C 3. E"
    );
    assert_eq!(render(&styles, &anon.repeat(3)), "1. A 1. A 1. A");
    let resume_both = list(
        "L",
        r#"text:continue-list="one" text:continue-numbering="true""#,
        &rows("C"),
    );
    assert_eq!(
        render(&styles, &format!("{first}{resume_both}{explicit}")),
        "1. A 2. B 3. C 4. E"
    );
    let notes = list("L", r#"text:continue-numbering="true""#, &rows("BC"));
    assert_eq!(
        render(
            &styles,
            &format!(
                r#"{anon}<text:p>Anchor<text:note text:id="n" text:note-class="endnote"><text:note-citation>i</text:note-citation><text:note-body>{notes}</text:note-body></text:note></text:p>{resume}"#
            )
        ),
        "1. A Anchor B 2. C 2. D"
    );
    let latin = style("L", &levels()) + &style("K", &level(1, "a", ""));
    assert_eq!(
        render(&latin, &format!("{first}{other}{resume}")),
        "1. A 2. B a. C 1. D"
    );
    assert_eq!(
        render(&latin, &format!("{first}{other}{explicit}")),
        "1. A 2. B a. C 3. E"
    );
}

#[test]
fn parent_and_sibling_levels_restart_in_the_right_scope() {
    let styles = style("L", &levels()) + &style("K", &(level(1, "I", "") + &level(2, "A", "")));
    let check = |inside: &str, expected: &str| {
        assert_eq!(render(&styles, &list("L", "", inside)), expected)
    };
    let sub = |body: &str| list("", "", body);
    let left = sub(&rows("B"));
    let right = sub(&rows("C"));
    for attrs in ["", r#"text:start-value="4""#] {
        let outer = format!(
            "<text:list-item {attrs}>{}</text:list-item>{}",
            sub(&rows("AB")),
            rows("C")
        );
        check(&outer, "1.a. A 1.b. B 2. C");
    }
    check(
        &item("A", "", &format!("{left}{right}")),
        "1. A 1.a. B 1.a. C",
    );
    let resume = list("", r#"text:continue-numbering="true""#, &rows("C"));
    check(
        &item("A", "", &format!("{left}{resume}")),
        "1. A 1.a. B 1.b. C",
    );
    check(
        &(item("A", "", &left) + &item("D", "", &resume)),
        "1. A 1.a. B 2. D 2.a. C",
    );
    check(
        &(item("A", "", &sub(&(item("B", "", &right) + &rows("D"))))
            + &item("E", "", &sub(&rows("F")))),
        "1. A 1.a. B 1.a.i. C 1.b. D 2. E 2.a. F",
    );
    check(
        &(item("A", "", &list("K", "", &rows("B"))) + &item("C", "", &sub(&rows("D")))),
        "1. A I.A. B 2. C 2.a. D",
    );
    check(
        &(item(
            "A",
            "",
            &sub(&(rows("B") + &item("C", r#"text:start-value="4""#, ""))),
        ) + &item("D", "", &sub(&rows("E")))),
        "1. A 1.a. B 1.d. C 2. D 2.a. E",
    );
    check(
        &format!(
            "<text:list-header><text:p>H</text:p>{left}</text:list-header>{}",
            rows("AC")
        ),
        "H 1.a. B 2. A 3. C",
    );
    check(
        &format!(
            "<text:list-header><text:p>H</text:p></text:list-header>{}{}",
            item("A", "", "<text:p>Z</text:p>"),
            rows("B")
        ),
        "H 1. A Z 2. B",
    );
    check(
        &(item("A", "", "<text:p>B</text:p>") + &rows("C")),
        "1. A B 2. C",
    );
    let base = rows("AB") + &item("C", r#"text:start-value="8""#, "") + &rows("D");
    check(&base, "1. A 2. B 8. C 9. D");
    check(
        &(base + &item("E", r#"text:start-value="2""#, "")),
        "1. A 2. B 8. C 9. D 2. E",
    );
    check(
        &(rows("AB") + &item("C", r#"text:start-value="1""#, "") + &rows("D")),
        "1. A 2. B 1. C 2. D",
    );
    check(
        &format!(
            "<text:list-header><text:p>H</text:p></text:list-header>{}{}",
            item("A", r#"text:start-value="9""#, ""),
            rows("B")
        ),
        "H 9. A 10. B",
    );
    check(
        &(rows("A") + &item("B", r#"text:style-override="K""#, "") + &rows("C")),
        "1. A II. B 3. C",
    );
    let partial =
        style("L", &(level(1, "1", "") + &level(2, "i", ""))) + &style("K", &level(1, "A", ""));
    let body = list(
        "L",
        "",
        &(rows("A") + &item("B", r#"text:style-override="K""#, "") + &rows("C")),
    );
    assert_eq!(render(&partial, &body), "1. A B. B 3. C");
    for (name, expected) in [
        ("K", "1. A 1. B 2. C 2. D"),
        ("Z", "1. A 1.i. B 1.ii. C 2. D"),
    ] {
        let body = list(
            "L",
            "",
            &(item("A", "", &list(name, "", &rows("BC"))) + &rows("D")),
        );
        assert_eq!(render(&partial, &body), expected);
    }
}

#[test]
fn mixed_and_consecutive_levels_respect_empty_components() {
    let body = list(
        "L",
        "",
        &(item(
            "A",
            "",
            &list("", "", &item("B", "", &list("", "", &rows("C")))),
        ) + &rows("D")),
    );
    for (a, b, expected) in [
        ("bullet", "1", "• A .1. B .1.I. C • D"),
        ("1", "bullet", "1. A ◦ B 1..I. C 2. D"),
        ("", "1", ". A 1. B 1.I. C . D"),
        ("1", "", "1. A . B 1.I. C 2. D"),
        ("a", "i", "a. A a.i. B a.i.I. C b. D"),
    ] {
        let declaration = style(
            "L",
            &(level(1, a, "") + &level(2, b, "") + &level(3, "I", "")),
        );
        assert_eq!(render(&declaration, &body), expected);
    }
    let consecutive = style("L", &levels()).replace(
        "style:name",
        r#"text:consecutive-numbering="true" style:name"#,
    );
    assert_eq!(render(&consecutive, &body), "1. A 1.b. B 1.b.iii. C 4. D");
    let empty = level(2, "", "").replace("style:num-suffix=\".\"", "");
    assert_eq!(
        render(
            &style("L", &(level(1, "1", "") + &empty)),
            &list("L", "", &item("A", "", &list("", "", &rows("B"))))
        ),
        "1. A B"
    );
    let pair = list("L", "", &rows("AB"));
    assert_eq!(
        render(
            &style("L", &level(1, "", "").replace("style:num-suffix=\".\"", "")),
            &pair
        ),
        "A B"
    );
    assert_eq!(
        render(
            &style(
                "L",
                &level(1, "1", "").replace("style:num-format=\"1\"", "")
            ),
            &pair
        ),
        "1. A 2. B"
    );
    assert_eq!(render("", &pair), "• A • B");
    let styled = style("L", &level(1, "1", ""))
        + &style("K", &level(1, "A", ""))
        + r#"<style:style style:name="P" style:family="paragraph" style:list-style-name="K"/>"#;
    let inside = rows("AB").replace("<text:p>", r#"<text:p text:style-name="P">"#);
    assert_eq!(render(&styled, &list("L", "", &inside)), "1. A 2. B");
    assert_eq!(render(&styled, &list("", "", &inside)), "• A • B");
}

#[test]
fn outline_restarts_and_header_scope_match_writer() {
    let styles = outline(&levels()) + &style("L", &levels());
    let seq = heading("A", 1, "") + &heading("B", 2, "");
    for (attrs, tail) in [
        ("", "2. C 2.a. D 3. E"),
        (
            r#"text:restart-numbering="true" text:start-value="8""#,
            "8. C 8.a. D 9. E",
        ),
        (r#"text:restart-numbering="true""#, "0. C 0.a. D 1. E"),
        (r#"text:start-value="5""#, "2. C 2.a. D 3. E"),
        (r#"text:is-list-header="true""#, "C 1.b. D 2. E"),
    ] {
        let body =
            seq.clone() + &heading("C", 1, attrs) + &heading("D", 2, "") + &heading("E", 1, "");
        assert_eq!(render(&styles, &body), format!("1. A 1.a. B {tail}"));
    }
    let restart = heading("C", 1, r#"text:restart-numbering="true""#);
    assert_eq!(
        render(
            &styles.replace("text:level=\"1\"", r#"text:level="1" text:start-value="4""#),
            &(seq.clone() + &restart + &heading("D", 1, ""))
        ),
        "4. A 4.a. B 0. C 1. D"
    );
    let nested = heading(
        "C",
        2,
        r#"text:restart-numbering="true" text:start-value="5""#,
    );
    assert_eq!(
        render(
            &styles,
            &(seq.clone() + &nested + &heading("D", 1, "") + &heading("E", 2, ""))
        ),
        "1. A 1.a. B 1.e. C 2. D 2.a. E"
    );
    let gap = styles
        .replace("num-format=\"a\"", "num-format=\"\"")
        .replace("num-suffix=\".\"", "num-suffix=\"\"");
    assert_eq!(render(&gap, &(seq + &heading("C", 3, ""))), "1 A B 1.i C");
    let roman = outline(&level(1, "I", "")) + &style("L", &level(1, "1", ""));
    let body = heading("A", 1, "")
        + &heading(
            "B",
            1,
            r#"text:restart-numbering="true" text:start-value="0""#,
        )
        + &heading("C", 1, "");
    assert_eq!(render(&roman, &body), "I. A 0. B I. C");
    for (headers, expected) in [
        (heading("H", 1, ""), "H"),
        (heading("H", 1, "") + &heading("I", 1, ""), "H I"),
    ] {
        let body = list(
            "L",
            "",
            &format!(
                "<text:list-header>{headers}</text:list-header>{}",
                rows("AB")
            ),
        ) + &heading("C", 1, "");
        assert_eq!(render(&roman, &body), format!("{expected} 1. A 2. B I. C"));
    }
    for level in [1, 2, 4, 6, 7, 8, 9, 10] {
        let body = list(
            "L",
            "",
            &format!(
                "<text:list-item>{}</text:list-item>{}",
                heading("A", level, ""),
                rows("B")
            ),
        ) + &heading("C", 1, "");
        assert_eq!(render(&styles, &body), "1. A 2. B 1. C");
    }
}

#[test]
fn numbered_paragraphs_deep_lists_and_whitespace_in_end_tags() {
    let styles = style("L", &levels());
    let np = |text: &str, n: usize, attrs: &str| {
        format!(
            r#"<text:numbered-paragraph text:list-id="x" text:style-name="L" text:level="{n}" {attrs}><text:p>{text}</text:p></text:numbered-paragraph>"#
        )
    };
    let body = np("A", 1, "")
        + &np("B", 2, "")
        + &np("C", 2, r#"text:start-value="7""#)
        + &np("D", 1, "")
        + &np("E", 2, "");
    assert_eq!(render(&styles, &body), "1. A 1.a. B 1.g. C 2. D 2.a. E");
    assert_eq!(
        render(
            &styles,
            &(np("A", 3, "") + &np("B", 1, "") + &np("C", 3, ""))
        ),
        "1.a.i. A 2. B 2.a.i. C"
    );
    for depth in [9, 10, 11, 14] {
        let styles = style(
            "L",
            &(1..=depth).map(|i| level(i, "1", "")).collect::<String>(),
        );
        let mut body = String::new();
        for n in (1..=depth).rev() {
            body = list(if n == 1 { "L" } else { "" }, "", &item("A", "", &body));
        }
        let expected = (1..=depth)
            .map(|n| format!("{}{}. A", "1.".repeat((n - 1).min(9)), n.max(10) - 9))
            .collect::<Vec<_>>()
            .join(" ");
        assert_eq!(render(&styles, &body), expected);
    }
    for ws in [" ", "\n", "\t"] {
        let variant = styles.replace("</text:list-style>", &format!("</text:list-style{ws}>"))
            + &style("K", &level(1, "I", ""));
        let body = list("L", "", &rows("AB")) + &list("K", "", &rows("C"));
        assert_eq!(render(&variant, &body), "1. A 2. B I. C");
    }
    let wrapped = format!(
        "<text:p>Before<draw:frame><draw:text-box>{}</draw:text-box></draw:frame>After</text:p>",
        list("L", "", &rows("AB"))
    );
    assert_eq!(render(&styles, &wrapped), "BeforeAfter 1. A 2. B");
    let table = format!(
        "<table:table><table:table-row><table:table-cell>{}</table:table-cell></table:table-row></table:table>",
        list("L", "", &rows("AB"))
    );
    assert_eq!(render(&styles, &table), "1. A 2. B");
    let link = r#"<text:a xmlns:xlink="http://www.w3.org/1999/xlink" xlink:href="https://example.com/">A</text:a>"#;
    assert_eq!(render(&styles, &list("L", "", &item(link, "", ""))), "1. A");
    assert_eq!(render(&outline(&levels()), &heading(link, 1, "")), "1. A");
    assert_eq!(
        render(
            &styles,
            &list(
                "L",
                "",
                &item(r#"A<text:s text:c="3"/>B<text:tab/>C"#, "", "")
            )
        ),
        "1. A   B\tC"
    );
}

#[test]
fn missing_references_and_out_of_range_starts_do_not_hide_text() {
    let l = style("L", &levels());
    let cycle = list("L", r#"xml:id="one" text:continue-list="two""#, &rows("A"))
        + &list("L", r#"xml:id="two" text:continue-list="one""#, &rows("B"))
        + &list(
            "L",
            r#"text:continue-list="two" text:continue-numbering="false""#,
            &rows("C"),
        );
    assert_eq!(render(&l, &cycle), "1. A 2. B 1. C");
    let unresolved = list("L", r#"xml:id="one" text:continue-list="one""#, &rows("A"))
        + &list(
            "L",
            r#"xml:id="two" text:continue-numbering="true" text:continue-list="missing""#,
            &rows("B"),
        );
    assert_eq!(render(&l, &unresolved), "1. A 1. B");
    let code = l.clone() + r#"<style:style style:name="Code" style:family="paragraph"/>"#;
    let paragraph = r#"<text:list-item><text:p text:style-name="Code">A</text:p></text:list-item>"#;
    assert_eq!(render(&code, &list("L", "", paragraph)), "1. A");
    for start in [
        "0",
        "2147483647",
        "4294967295",
        "4294967296",
        "18446744073709551615",
        &"9".repeat(128),
    ] {
        let body = list(
            "L",
            "",
            &(item("A", &format!(r#"text:start-value="{start}""#), "") + &rows("B")),
        );
        let text = render(&l, &body);
        assert!(text.contains('A') && text.contains('B') && text.len() < 64);
    }
    let sync = style("L", &level(1, "a", r#"style:num-letter-sync="true""#));
    let body = list(
        "L",
        "",
        &(item("A", r#"text:start-value="4294967294""#, "") + &rows("BC")),
    );
    assert!(render(&sync, &body).len() < 64);
}

#[test]
fn skipped_levels_retain_their_implicit_values() {
    let jump = heading("A", 1, "") + &heading("B", 3, "") + &heading("C", 2, "");
    assert_eq!(render(&outline(&levels()), &jump), "1. A 1.a.i. B 1.b. C");
    let sublist = |s: &str| list("", "", s);
    let wrapper = |s: &str| format!("<text:list-item>{}</text:list-item>", sublist(s));
    let middle = wrapper(&rows("B")) + &rows("C");
    let nested = list("L", "", &item("A", "", &sublist(&middle)));
    assert_eq!(
        render(&style("L", &levels()), &nested),
        "1. A 1.a.i. B 1.b. C"
    );
    for first in [item("A", "", &sublist(&rows("B"))), wrapper(&rows("B"))] {
        let body = list(
            "L",
            "",
            &(first.clone() + &wrapper(&rows("C")) + &rows("D")),
        );
        let expected = if first.contains(">A<") {
            "1. A 1.a. B 1.b. C 2. D"
        } else {
            "1.a. B 1.b. C 2. D"
        };
        assert_eq!(render(&style("L", &levels()), &body), expected);
    }
}

#[test]
fn missing_levels_have_decimal_defaults_only_in_ordinary_lists() {
    let gap = level(1, "1", "") + &level(3, "i", "");
    let body = heading("A", 1, "") + &heading("B", 2, "") + &heading("C", 3, "");
    assert_eq!(render(&outline(&gap), &body), "1. A B 1.i. C");
    assert_eq!(render(&outline(&level(2, "a", "")), &body), "A a. B C");
    let nested = list(
        "L",
        "",
        &item(
            "A",
            "",
            &list("", "", &item("B", "", &list("", "", &rows("C")))),
        ),
    );
    for definitions in [gap, level(3, "i", "")] {
        let style = style("L", &definitions);
        assert_eq!(render(&style, &nested), "1. A 1. B 1.1.i. C");
        let consecutive = style.replace(
            "style:name=",
            r#"text:consecutive-numbering="true" style:name="#,
        );
        assert_eq!(render(&consecutive, &nested), "1. A 2. B 1.2.iii. C");
    }
    assert_eq!(
        render(
            r#"<text:list-style style:name="L"/>"#,
            &list("L", "", &rows("AB"))
        ),
        "1. A 2. B"
    );
    let mut bullets = String::new();
    for _ in 0..11 {
        bullets = list("Missing", "", &item("X", "", &bullets));
    }
    assert_eq!(
        render("", &bullets),
        "• X ◦ X ▪ X • X ◦ X ▪ X • X ◦ X ▪ X • X • X"
    );
}

#[test]
fn opted_out_and_continuation_headings_consume_neither_counter() {
    let styles = style("L", &levels()) + &outline(&level(1, "I", ""));
    let opt_out = heading("A", 1, r#"text:is-list-header="true""#);
    let first = format!("<text:list-item>{opt_out}</text:list-item>");
    let second = item("B", "", &heading("C", 1, ""));
    let body = list("L", "", &(first + &second + &rows("D"))) + &heading("E", 1, "");
    assert_eq!(render(&styles, &body), "A 1. B C 2. D I. E");
}

#[test]
fn note_citation_replaces_only_the_first_marker() {
    for (lead, expected) in [
        ("", "Host A 2. B"),
        ("<text:p>Lead</text:p>", "Host Lead 1. A 2. B"),
    ] {
        let note = format!(
            r#"<text:p>Host<text:note text:id="n" text:note-class="endnote"><text:note-citation>i</text:note-citation><text:note-body>{lead}{}</text:note-body></text:note></text:p>"#,
            list("L", "", &rows("AB"))
        );
        let body = list("L", "", &rows("X"))
            + &note
            + &list("L", r#"text:continue-numbering="true""#, &rows("Y"));
        assert_eq!(
            render(&style("L", &levels()), &body),
            format!("1. X {expected} 1. Y")
        );
    }
}
