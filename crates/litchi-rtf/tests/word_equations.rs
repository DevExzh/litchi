//! Native equations saved by Microsoft Word.
use litchi_rtf::{MathObject, MathStructureKind as Kind, MathZoneKind, Package};

const FORMS: &[u8] = include_bytes!("../../../test-data/equations/word/forms.rtf");
const STORIES: &[u8] = include_bytes!("../../../test-data/equations/word/stories.rtf");

#[test]
fn word_character_sets_wrap_runs_and_arguments() {
    let doc = Package::from_bytes(FORMS).unwrap();
    assert_eq!(doc.to_bytes().unwrap(), FORMS);
    let zones = doc.raw().math_zones();
    assert_eq!(zones.len(), 9);
    assert_eq!(zones[0].kind, MathZoneKind::Inline);
    assert_eq!(zones[0].position, "Inline  ".len());
    let runs = zones[0].content.iter().map(|object| match object {
        MathObject::Run(run) => run.text.as_ref(),
        _ => panic!("expected an inline run"),
    });
    assert_eq!(runs.collect::<String>(), "x+1");
    for (zone, expected) in zones[1..].iter().zip([
        Kind::Fraction,
        Kind::Radical,
        Kind::Nary,
        Kind::Matrix,
        Kind::LimitLower,
        Kind::Delimiter,
        Kind::Accent,
        Kind::EquationArray,
    ]) {
        assert_eq!(zone.kind, MathZoneKind::Display);
        let MathObject::Structure(structure) = &zone.content[0] else {
            panic!("expected {expected:?}")
        };
        assert_eq!(structure.kind, expected);
    }
}

#[test]
fn word_equations_in_other_stories_do_not_enter_the_body() {
    let doc = Package::from_bytes(STORIES).unwrap();
    assert_eq!(doc.to_bytes().unwrap(), STORIES);
    assert_eq!(doc.text().trim(), "Footnote");
    assert_eq!(doc.notes()[0].content.trim(), "Note    end");
}

#[test]
fn unknown_math_keeps_its_source_and_cannot_leak_a_formatting_scope() {
    for group in [
        r"{\mmath{\*\unknown{\mr x}}}",
        r"{\mmath{\mf{\mfPr{\mfoo bar}}{\mnum{\mr 1}}{\mden{\mr 2}}}}",
        r"{\mmath{\*\moMath{\rtlch\uc0{\mr a}{\mnew{\mr b}}}}{\mmathPict{\pict deadbeef}}}",
    ] {
        let source = format!(r"{{\rtf1\uc1 A{group}B{{\mmath{{\mr \u945?}}}}C}}");
        let doc = Package::parse(&source).unwrap();
        assert_eq!(doc.text(), "ABC");
        assert_eq!(doc.raw().opaque_nodes()[0].source(), group.as_bytes());
        assert_eq!(doc.equation_count(), 2);
        assert!(doc.equation(0).is_none());
        let MathObject::Run(run) = &doc.equation(1).unwrap().content[0] else {
            panic!("expected run after unknown equation")
        };
        assert_eq!(run.text, "α");
        assert_eq!(doc.to_bytes().unwrap(), source.as_bytes());
    }
}

#[test]
fn opaque_math_cannot_hide_protection_or_exhausted_limits() {
    let protected = r"{\rtf1{\mmath{\mextension{\*\protstart 1}}}}";
    assert!(Package::parse(protected).is_err());
    let large = "x".repeat(65_537);
    let input = format!(r"{{\rtf1{{\mmath{{\mr {large}}}{{\mextension}}}}}}");
    assert!(matches!(
        Package::parse(&input),
        Err(litchi_rtf::Error::LimitExceeded { .. })
    ));
}

#[test]
fn math_xml_escapes_text_and_scopes_word_run_properties() {
    let doc = Package::parse(
        r"{\rtf1{\colortbl;\red35\green90\blue189;}\fs24{\mmath{\cf1\fs30{\mr x<y&z}}{\mr q}}}",
    )
    .unwrap();
    let xml = doc.equation_omml(0, 1024).unwrap();
    assert!(xml.contains("x&lt;y&amp;z"));
    assert_eq!(xml.matches("235ABD").count(), 1);
    assert!(xml.contains(r#"<w:sz w:val="30"/>"#));
    assert_eq!(xml.matches("<w:sz ").count(), 1);
    assert!(doc.equation_omml(0, xml.len() - 1).is_none());
}

#[test]
fn a_canonical_rewrite_cannot_silently_drop_story_math() {
    for bytes in [
        br"{\rtf1{\header A{\mmath{\mr x}}B}body}".as_slice(),
        br"{\rtf1\trowd\cellx2400\pard\intbl A{\mmath{\mr x}}B\cell\row}",
    ] {
        let doc = Package::from_bytes(bytes).unwrap();
        assert_eq!(doc.equation_count(), 1);
        let err = litchi_rtf::write::Writer::new(Vec::new())
            .write_document(doc.raw())
            .unwrap_err();
        assert!(err.to_string().contains("story equations"));
        assert_eq!(doc.to_bytes().unwrap(), bytes);
    }
}

#[test]
fn matrix_projection_keeps_display_mode_and_column_alignment() {
    let doc = Package::from_bytes(FORMS).unwrap();
    let xml = doc.equation_omml(4, 4096).unwrap();
    assert!(xml.starts_with("<m:oMathPara><m:oMath>"));
    assert!(xml.contains(r#"<m:count m:val="2"/><m:mcJc m:val="center"/>"#));
}

#[test]
fn unexpected_known_controls_keep_the_entire_equation_opaque() {
    for group in [
        r"{\mmath{\*\moMath{\rtlch\par{\mr x}}}}",
        r"{\mmath{\mr x{\field{\fldinst TEST}}}}",
        r"{\mmath{\mf{\mden{\mr y}}}}",
        r"{\mmath{\mr\bin2 ab}}",
        r"{\mmath{\mr\object payload}}",
        r"{\mmath{\mr\unknown123 payload}}",
    ] {
        let source = format!(r"{{\rtf1 A{group}B{{\mmath{{\mr y}}}}C}}");
        let file = Package::parse(&source).unwrap();
        assert_eq!(file.text(), "ABC");
        assert_eq!(file.equation_count(), 2);
        assert!(file.equation(0).is_none());
        assert!(file.equation(1).is_some());
        assert_eq!(file.to_bytes().unwrap(), source.as_bytes());
    }
    assert!(Package::parse(r"{\rtf1{\mmath{\mr\password x}}}").is_err());
}

fn word(name: &str) -> Package {
    let path = std::path::Path::new(env!("CARGO_MANIFEST_DIR"))
        .join("../../test-data/equations/word")
        .join(name);
    Package::open(path).unwrap()
}

#[test]
fn zero_is_a_run_even_when_word_omits_the_math_run_group() {
    let doc = word("zero.rtf");
    let xml = doc.equation_omml(2, 4096).unwrap();
    assert!(xml.contains("<m:sup>") && xml.contains("<m:t>0</m:t>"));
}

#[test]
fn characters_without_a_math_run_group_are_runs() {
    for (source, expected) in [
        (",", ","),
        (".", "."),
        (r"\{", "{"),
        (r"\}", "}"),
        (r"\\", "\\"),
        ("00", "00"),
        (r"\bullet ", "\u{2022}"),
        (r"\endash ", "\u{2013}"),
        (r"\emdash ", "\u{2014}"),
        (r"\rquote ", "\u{2019}"),
        (r"\~", "\u{a0}"),
        (r"\'2c", ","),
        (r"\u8226 ?", "\u{2022}"),
        (r"\u8226 \'95,", "\u{2022},"),
    ] {
        let file = format!(
            r"{{\rtf1\ansi\uc1 A{{\mmath{{\*\moMath{{\mr x}}{{\rtlch\fs24 \ltrch\i\f0\insrsid42 {source}}}{{\mr y}}}}}}B}}"
        );
        let doc = Package::parse(&file).unwrap();
        assert_eq!(doc.text(), "AB", "{source}");
        let zone = doc.equation(0).unwrap_or_else(|| panic!("{source}"));
        let runs = zone.content.iter().map(|object| match object {
            MathObject::Run(run) => run.text.as_ref(),
            _ => panic!("expected a run for {source}"),
        });
        assert_eq!(runs.collect::<Vec<_>>(), ["x", expected, "y"], "{source}");
    }
    // Spaces and line ends between formatting controls are not content.
    let doc = Package::parse("{\\rtf1{\\mmath{\\mr x}{\\rtlch\\i \r\n}}}").unwrap();
    assert_eq!(doc.equation(0).unwrap().content.len(), 1);
    // A deleted comma leaves the current equation.
    let doc = Package::parse(r"{\rtf1{\mmath{\mr x}{\deleted\i ,}{\mr y}}}").unwrap();
    assert_eq!(doc.equation(0).unwrap().content.len(), 2);
}

#[test]
fn word_display_justification_and_line_breaks() {
    let xml = word("left.rtf").equation_omml(0, 4096).unwrap();
    assert!(xml.contains(r#"<m:jc m:val="left"/>"#));
    let file = word("break.rtf");
    assert_eq!(file.equation_count(), 1);
    let xml = file.equation_omml(0, 4096).unwrap();
    assert_eq!(xml.matches("<m:e>").count(), 2, "{xml}");
    assert!(xml.contains("<m:eqArr>") && xml.contains("<m:t>c</m:t>"));

    // An inline break separates runs inside a single oMath container.
    let inline = Package::parse(concat!(
        r"{\rtf1 A{\mmath{\*\moMath{\mr a=b}{\rtlch\insrsid42\line ",
        "\r\n",
        r"}{\mr =c}}}B}"
    ))
    .unwrap();
    let xml = inline.equation_omml(0, 4096).unwrap();
    assert!(!xml.contains("oMathPara"));
    assert_eq!(xml.matches("<m:e>").count(), 2, "{xml}");
    assert!(xml.contains("<m:t>a=b</m:t>") && xml.contains("<m:t>=c</m:t>"));
}

#[test]
fn word_character_formats_wrap_math_without_changing_the_text() {
    for style in [
        r"\highlight7",
        r"\chshdng0\chcfpat0\chcbpat19",
        r"\uldb",
        r"\cs15",
        r"\v",
        r"\expnd8\expndtw40",
        r"\chbrdr\brdrs\brdrw10",
        r"\kerning32",
        r"\up6",
    ] {
        let source = format!(r"{{\rtf1{{\mmath{{\*\moMath{{\i\f34{style}{{\mr x}}}}}}}}}}");
        let file = Package::parse(&source).unwrap();
        assert!(
            file.equation_omml(0, 4096)
                .is_some_and(|xml| xml.contains("<m:t>x</m:t>")),
            "{style}"
        );
        assert_eq!(file.to_bytes().unwrap(), source.as_bytes());
    }
}

#[test]
fn word_tracked_math_shows_insertions_and_omits_deletions() {
    let file = word("tracked.rtf");
    assert_eq!(file.equation_count(), 3);
    assert!(
        file.equation_omml(0, 4096)
            .unwrap()
            .contains("<m:t>new</m:t>")
    );
    let xml = file.equation_omml(1, 4096).unwrap();
    assert!(xml.contains("<m:t>b</m:t>") && !xml.contains("<m:t>c</m:t>"));
    assert!(file.equation_omml(2, 4096).unwrap().contains("<m:f>"));
    for owner in [r"\header", r"\footnote", ""] {
        let source = format!(r"{{\rtf1 A{{{owner}{{\deleted{{\mmath{{\mr old}}}}}}}}B}}");
        let doc = Package::parse(&source).unwrap();
        assert_eq!(doc.equation_count(), 0, "{source}");
        assert_eq!(doc.to_bytes().unwrap(), source.as_bytes());
    }
}

#[test]
fn word_comments_can_contain_or_span_math() {
    for (name, expected) in [("comment.rtf", "c"), ("comment-range.rtf", "q")] {
        let file = word(name);
        assert_eq!(file.raw().annotations().len(), 1);
        assert!(
            file.equation_omml(0, 4096)
                .unwrap()
                .contains(&format!("<m:t>{expected}</m:t>"))
        );
        assert!(
            !file.raw().annotations()[0]
                .text
                .contains(&format!(" {expected} "))
        );
    }
}

#[test]
fn math_uses_the_selected_font_character_set() {
    let file = word("cyrillic.rtf");
    let xml = file.equation_omml(0, 4096).unwrap();
    assert!(xml.contains("скорость+") && xml.contains("Ωψ"), "{xml}");
    let file = Package::parse(concat!(
        r"{\rtf1\ansi\ansicpg1252{\fonttbl{\f0\fcharset0 Arial;}{\f1\fcharset204 Arial;}{\f2\fcharset162 Arial;}}",
        r"{\mmath{\f1{\mr \'f1\f2\'fd}{\mr \'f1}}{\mr \'f1}}\'f1}",
    )).unwrap();
    let xml = file.equation_omml(0, 4096).unwrap();
    assert!(
        xml.contains(">сı<") && xml.contains(">с<") && xml.contains(">ñ<"),
        "{xml}"
    );
    assert_eq!(file.text(), "ñ");
}

#[test]
fn word_math_preserves_alphabets_and_relative_size() {
    let file = word("letters.rtf");
    for (index, property) in [
        (0, r#"<m:sty m:val="b"/>"#),
        (1, r#"<m:scr m:val="double-struck"/>"#),
        (2, r#"<m:scr m:val="fraktur"/>"#),
        (6, r#"<m:scr m:val="script"/>"#),
        (7, r#"<m:scr m:val="sans-serif"/>"#),
        (8, r#"<m:scr m:val="monospace"/>"#),
        (9, r#"<m:sty m:val="bi"/>"#),
    ] {
        let xml = file.equation_omml(index, 4096).unwrap();
        assert!(xml.contains(property), "{xml}");
    }
    let xml = file.equation_omml(4, 4096).unwrap();
    assert_eq!(xml.matches("<w:sz ").count(), 2);
}

#[test]
fn math_in_field_results_is_separate_from_the_label() {
    for code in ["REF mark", r#"HYPERLINK "https://example.org""#] {
        let source = format!(
            r"{{\rtf1 A{{\field{{\*\fldinst {code}}}{{\fldrslt lead {{\mmath{{\*\moMath{{\mr q}}}}}} trail}}}}B}}"
        );
        let file = Package::parse(&source).unwrap();
        assert_eq!(file.equation_count(), 1);
        assert_eq!(file.fields()[0].result, "lead  trail");
        assert!(
            file.equation_omml(0, 4096)
                .unwrap()
                .contains("<m:t>q</m:t>")
        );
        assert_eq!(file.to_bytes().unwrap(), source.as_bytes());
    }
}

#[test]
fn deleted_field_math_stays_in_the_file_only() {
    let source = r"{\rtf1{\field{\*\fldinst REF mark}{\fldrslt A{\deleted{\mmath{\mr gone}}}{\*\moMath{\mr yes}}B}}}";
    let file = Package::parse(source).unwrap();
    assert_eq!(file.equation_count(), 1);
    assert!(file.equation_omml(0, 4096).unwrap().contains(">yes<"));
    assert_eq!(file.fields()[0].result, "AB");
    assert_eq!(file.to_bytes().unwrap(), source.as_bytes());
}

#[test]
fn deletions_are_scoped_in_opaque_math_comments_and_text_boxes() {
    for story in [
        r"{\deleted{\mmath{\unknown gone}}}",
        r"\chatn{\*\annotation X{\deleted{\mmath{\mr gone}}}Y}",
        r"{\shp{\*\shpinst{\sp{\sn shapeType}{\sv 202}}{\shptxt X{\deleted{\mmath{\mr gone}}}Y\par}}}",
    ] {
        let source = format!(r"{{\rtf1 A{story}B{{\mmath{{\mr here}}}}}}");
        let file = Package::parse(&source).unwrap();
        assert_eq!(file.equation_count(), 1, "{source}");
        assert!(file.equation_omml(0, 4096).unwrap().contains(">here<"));
        assert_eq!(file.to_bytes().unwrap(), source.as_bytes());
    }
}

#[test]
fn unknown_suffix_cannot_make_a_deleted_run_current() {
    for (body, count) in [
        (r"{\deleted{\mr gone}}\extension1", 0),
        (r"{\mr here}{\deleted{\mr gone}}\extension1", 1),
        (r"{\deleted{\mr gone}}\extension1{\mr here}", 1),
    ] {
        let input = format!(r"{{\rtf1 A{{\mmath{body}}}B}}");
        let file = Package::parse(&input).unwrap();
        assert_eq!(file.equation_count(), count, "{input}");
        assert!(file.equation(0).is_none());
        assert_eq!(file.text(), "AB");
        assert_eq!(file.to_bytes().unwrap(), input.as_bytes());
    }
}

#[test]
fn word_run_modifiers_and_range_marks_keep_the_formula_readable() {
    let input = concat!(
        r"{\rtf1{\mmath{\*\moMath ",
        r"{\super\caps\scaps\outl\shad\embo\accdot\webhidden\twoinone0",
        r"{\mr\mlit a{\*\bkmkstart mark}b}{\*\bkmkend mark}}",
        r"{\mr\mbrk0 +}{\mr\maln =9}{\b\i 0}{\b ,}",
        r"{\meqArr{\meqArrPr{\mmaxDist on}}{\me{\mr x}}{\me{\mr (1)}}}}}}"
    );
    let doc = Package::parse(input).unwrap();
    let xml = doc.equation_omml(0, 4096).unwrap();
    for part in [
        "<m:lit",
        ">ab<",
        "<m:brk/>",
        "<m:aln",
        ">+<",
        ">=9<",
        r#"<m:sty m:val="bi"/>"#,
        r#"<m:sty m:val="b"/>"#,
        r#"<m:maxDist m:val="on"/>"#,
    ] {
        assert!(xml.contains(part), "{part} in {xml}");
    }
    assert_eq!(doc.to_bytes().unwrap(), input.as_bytes());
}

#[test]
fn word_wide_spaces_and_join_controls() {
    for (control, expected) in [
        (r"{\mr\mscr-1\msty-1 \u8194?}", '\u{2002}'),
        (r"{\mr\mscr-1\msty-1 \u8195?}", '\u{2003}'),
        (r"{\i\zwbo}", '\u{200c}'),
        (r"{\mr\zwnbo}", '\u{200d}'),
    ] {
        let input = format!(r"{{\rtf1{{\mmath{{\*\moMath{control}}}}}}}");
        let doc = Package::parse(&input).unwrap();
        assert!(
            doc.equation_omml(0, 1024).unwrap().contains(expected),
            "{control}"
        );
    }
}

#[test]
fn excess_loose_text_affects_only_its_own_equation() {
    for content in [
        format!(r"{{\i {}}}", "0".repeat(65537)),
        r"{\i ,}".repeat(1025),
    ] {
        let input = format!(r"{{\rtf1 A{{\mmath{content}}}B{{\mmath{{\mr z}}}}C}}");
        let doc = Package::parse(&input).unwrap();
        assert_eq!(doc.text(), "ABC");
        assert!(doc.equation(0).is_none());
        assert!(doc.equation_omml(1, 1024).unwrap().contains(">z<"));
        assert_eq!(doc.to_bytes().unwrap(), input.as_bytes());
    }
}
