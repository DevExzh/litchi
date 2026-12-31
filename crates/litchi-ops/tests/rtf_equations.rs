#![cfg(feature = "rtf")]

use litchi_core::FileFormat;
use litchi_ops::{BatchMode, File, create, open_bytes};

const FORMS: &[u8] = include_bytes!("../../../test-data/equations/word/forms.rtf");

fn property(file: &File, path: &str, name: &str) -> String {
    file.get(path)
        .unwrap()
        .view()
        .format()
        .unwrap()
        .find(|p| p.key() == name)
        .unwrap_or_else(|| panic!("missing {name} at {path}"))
        .to_string()
}

#[test]
#[cfg(all(feature = "docx", feature = "equation"))]
fn word_equations_have_the_same_latex_in_both_formats() {
    let docx =
        open_bytes(include_bytes!("../../../test-data/equations/word/forms.docx").as_slice())
            .unwrap();
    let rtf = open_bytes(FORMS).unwrap();
    let paths = |file: &File| {
        file.query("equation")
            .unwrap()
            .map(|node| node.unwrap().path().to_string())
            .collect::<Vec<_>>()
    };
    let paths_docx = paths(&docx);
    assert_eq!(paths_docx.len(), 9);
    let paths_rtf = paths(&rtf);
    assert_eq!(paths_rtf.len(), 9);
    for (left, right) in paths_docx.iter().zip(&paths_rtf) {
        for key in ["mode", "latex"] {
            assert_eq!(
                property(&docx, left, key),
                property(&rtf, right, key),
                "{right} {key}"
            );
        }
    }
}

#[test]
fn unreadable_math_has_a_position_and_the_next_equation_is_readable() {
    let source = br"{\rtf1 A{\mmath{\munknown{\mr x}}}B{\mmath{\mr y}}C}";
    let file = open_bytes(source.as_slice()).unwrap();
    assert_eq!(file.text().unwrap(), "ABC");
    assert!(property(&file, "/equation[1]", "error").contains("math"));
    assert_eq!(property(&file, "/equation[2]", "mode"), "inline");
    assert_eq!(file.to_bytes().unwrap(), source);
}

#[test]
fn dump_warns_once_and_keeps_replayable_text() {
    let file = open_bytes(FORMS).unwrap();
    let dump = file.dump().unwrap();
    assert_eq!(
        dump.warnings()
            .iter()
            .filter(|w| w.to_string().contains("equations"))
            .count(),
        1
    );
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let copy = create(FileFormat::Rtf)
            .unwrap()
            .batch(dump.items(), mode)
            .unwrap();
        let text = copy.file().text().unwrap();
        assert!(text.contains("Inline") && text.contains("Finish"));
    }
}

#[test]
fn editing_metadata_retains_the_whole_math_destination_and_undo_is_exact() {
    let items = litchi_ops::batch::from_bytes(
        br#"[{"command":"set","path":"/","props":{"title":"Algebra"}}]"#,
        &litchi_ops::batch::SourceLimits::default(),
    )
    .unwrap();
    for bytes in [
        FORMS,
        include_bytes!("../../../test-data/equations/word/stories.rtf").as_slice(),
        br"{\rtf1 A{\mmath{\munknown{\mr x}}}B}",
    ] {
        let file = open_bytes(bytes).unwrap();
        let offset = bytes
            .windows(8)
            .position(|part| part == br"{\mmath{")
            .unwrap();
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let commit = file.batch(&items, mode).unwrap();
            assert_eq!(property(commit.file(), "/", "title"), "Algebra");
            assert!(
                commit
                    .file()
                    .to_bytes()
                    .unwrap()
                    .ends_with(&bytes[offset..])
            );
            let restored = commit.patch().inverse().apply(commit.file()).unwrap();
            assert_eq!(restored.to_bytes().unwrap(), bytes);
        }
    }
}

#[test]
#[cfg(feature = "markdown-equations")]
fn word_story_equations_are_in_source_order_without_the_text_box_preview() {
    let file =
        open_bytes(include_bytes!("../../../test-data/equations/word/stories.rtf").as_slice())
            .unwrap();
    // Word repeats the header after the text box.
    let expected = ["{h}", r"\frac", "{f}", r"\sqrt", "{h}"];
    assert_eq!(file.query("equation").unwrap().count(), expected.len());
    for (index, part) in expected.iter().enumerate() {
        let path = format!("/equation[{}]", index + 1);
        assert!(property(&file, &path, "latex").contains(part), "{path}");
    }
}

#[test]
fn equation_warnings_report_the_count_and_first_place() {
    let file = open_bytes(br"{\rtf1 First\par A{\mmath{\mr x}}B{\mmath{\munknown y}}C}".as_slice())
        .unwrap();
    let dump = file.dump().unwrap();
    assert!(
        dump.warnings().iter().any(|error| {
            let warning = error.to_string();
            warning.contains("2 native RTF equations") && warning.contains("/body/p[2]")
        }),
        "{:?}",
        dump.warnings()
    );
    #[cfg(feature = "markdown")]
    {
        let (output, warnings) = file
            .export_markdown_with_warnings(&Default::default(), &Default::default())
            .unwrap();
        #[cfg(feature = "markdown-equations")]
        {
            assert!(output.text.contains(r"A\(x\)BC"), "{}", output.text);
            assert!(
                warnings
                    .iter()
                    .any(|e| e.to_string().contains("1 native RTF equation")
                        && e.to_string().contains("/equation[2]"))
            );
        }
        #[cfg(not(feature = "markdown-equations"))]
        {
            assert!(output.text.contains("ABC"));
            assert!(
                warnings
                    .iter()
                    .any(|e| e.to_string().contains("2 native RTF equations"))
            );
        }
    }
}

#[test]
#[cfg(feature = "markdown")]
fn field_math_is_counted_once_and_never_flattened_into_the_label() {
    let file = open_bytes(br#"{\rtf1 A{\field{\*\fldinst HYPERLINK "https://example.org"}{\fldrslt lead {\mmath{\mr h^2}} trail}}B}"#.as_slice()).unwrap();
    assert_eq!(file.query("equation").unwrap().count(), 1);
    let (out, warnings) = file
        .export_markdown_with_warnings(&Default::default(), &Default::default())
        .unwrap();
    assert!(!out.text.contains("h^2"), "{}", out.text);
    assert!(
        warnings
            .iter()
            .any(|e| e.to_string().contains("field result")),
        "{warnings:?}"
    );
}

#[test]
fn math_losses_name_the_enclosing_story_even_for_an_opaque_first_equation() {
    for (owner, context) in [
        (r"\header", "header"),
        (r"\footer", "footer"),
        (r"\footnote", "note"),
        (r"\field{\*\fldinst REF mark}{\fldrslt", "field result"),
    ] {
        let extra = if owner.starts_with(r"\field") {
            "}"
        } else {
            ""
        };
        let input = format!(
            r"{{\rtf1 A{{{owner} B{{\mmath{{\unknown q}}}}C{extra}}}D{{\mmath{{\mr y}}}}E}}"
        );
        let file = open_bytes(input.as_bytes()).unwrap();
        let dump = file.dump().unwrap();
        assert!(
            dump.warnings()
                .iter()
                .any(|w| w.to_string().contains("2 native RTF equations")
                    && w.to_string().contains(context)),
            "{input}"
        );
    }
}

#[cfg(all(feature = "markdown", feature = "markdown-equations"))]
#[test]
fn markdown_keeps_inline_and_display_math_in_body_order() {
    let (out, warnings) = open_bytes(FORMS)
        .unwrap()
        .export_markdown_with_warnings(&Default::default(), &Default::default())
        .unwrap();
    assert!(warnings.is_empty(), "{warnings:?}");
    assert_eq!(out.text.matches(r"\[").count(), 8, "{}", out.text);
    assert!(
        out.text.starts_with(r"Inline  \(") && out.text.contains(r"\)  end"),
        "{}",
        out.text
    );
    assert!(out.text.contains(r"\frac") && out.text.contains(r"\sqrt"));
}

#[test]
fn text_replacement_and_run_moves_leave_equations_between_slots() {
    use litchi_ops::{Placement, wire_props};
    for eq in [
        r"{\mmath{\mr x}}",
        r"{\moMath{\mr x}}",
        r"{\*\moMathPara{\mr x}}",
        r"{\mmath{\*\moMath{\mr x}}{\mmathPict{\pict\pngblip 00}}}",
    ] {
        let input = format!(r"{{\rtf1\ansi\pard Left{eq}Right\par {{\b One}}{eq}Two\par}}");
        let source = open_bytes(input.as_bytes()).unwrap();
        let changed = source
            .set("/body/p[1]", wire_props! {"text"=>"abcdEF"})
            .unwrap();
        let xml = String::from_utf8(changed.to_bytes().unwrap()).unwrap();
        assert_eq!(xml.matches(eq).count(), 2, "{xml}");
        let native = litchi_rtf::Package::from_bytes(xml.as_bytes()).unwrap();
        assert_eq!(native.equation(0).unwrap().position, 4);
        assert!(native.text().starts_with("abcdEF"));

        let first = "/body/p[2]/r[1]";
        let moved = source
            .move_to(first, Placement::after("/body/p[1]/r[1]").unwrap())
            .unwrap();
        let xml = String::from_utf8(moved.to_bytes().unwrap()).unwrap();
        assert_eq!(xml.matches(eq).count(), 2);
        assert!(xml.split_once(eq).unwrap().0.contains("One"), "{xml}");
        let swapped = source.swap(first, "/body/p[1]/r[2]").unwrap();
        let xml = String::from_utf8(swapped.to_bytes().unwrap()).unwrap();
        assert!(
            xml.split_once(eq)
                .unwrap()
                .1
                .split_once(eq)
                .unwrap()
                .0
                .contains("One"),
            "{xml}"
        );
    }
}

#[test]
fn paragraph_move_carries_math_and_undo_restores_the_source() {
    let source = br"{\rtf1\ansi\pard Left{\mmath{\mr q}}Right\par\pard Next\par}";
    let file = open_bytes(source.as_slice()).unwrap();
    let edit = file
        .edit(|e| e.move_to("/body/p[1]", litchi_ops::Placement::End))
        .unwrap();
    let raw = String::from_utf8(edit.file().to_bytes().unwrap()).unwrap();
    assert!(
        raw.split_once(r"{\mmath{\mr q}}")
            .unwrap()
            .0
            .contains("Next"),
        "{raw}"
    );
    assert_eq!(
        edit.patch()
            .inverse()
            .apply(edit.file())
            .unwrap()
            .to_bytes()
            .unwrap(),
        source
    );
}

#[test]
fn a_nested_equation_is_not_a_corrupt_outer_cell() {
    use litchi_ops::{Code, wire_props};
    let input = concat!(
        r"{\rtf1\ansi Start\par\trowd\cellx5000\pard\intbl\itap1 Outer\par",
        r"{\pard\intbl\itap2 Inner{\mmath{\mr x}}\nestcell}{\*\nesttableprops\itap2\trowd\cellx800\nestrow}",
        r"{\nonesttables\par}\pard\intbl\itap1 Last\cell\row\pard Finish\par}",
    );
    let file = open_bytes(input.as_bytes()).unwrap();
    let err = file
        .set("/body/tbl[1]/tr[1]/tc[1]", wire_props! {"TeXt"=>"a"})
        .unwrap_err();
    assert_eq!(err.code(), Code::UnsupportedProperty, "{err}");
    assert_eq!(err.property_wire(), Some("TeXt"));
    assert!(err.to_string().contains("equation"), "{err}");
    assert_eq!(file.to_bytes().unwrap(), input.as_bytes());

    use litchi_ops::batch::{Options, Unsupported};
    use litchi_ops::{BatchItem, ItemResult, Key};
    let mut cmd = BatchItem::new("set");
    cmd.path = Some("/body/tbl[1]/tr[1]/tc[1]".into());
    cmd.props = Some([(Key::wire("TeXt"), "a")].into_iter().collect());
    let warn = Options::new().unsupported(Unsupported::Warn);
    let single = file.apply_with(&cmd, &warn).unwrap();
    assert_eq!(single.value().warnings[0].property_wire(), Some("TeXt"));
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let result = file.batch_with([&cmd], &warn.mode(mode)).unwrap();
        let ItemResult::Applied(ok) = &result.value()[0] else {
            panic!("expected a warning")
        };
        assert_eq!(ok.warnings[0].property_wire(), Some("TeXt"));
        assert_eq!(result.file().to_bytes().unwrap(), input.as_bytes());
    }
}

#[cfg(all(feature = "markdown", feature = "markdown-equations"))]
#[test]
fn markdown_orders_math_with_fields_and_notes_at_the_same_offset() {
    let source = br"{\rtf1 A{\mmath{\mr x}}{\field{\*\fldinst REF mark}{\fldrslt z}}{\mmath{\mr y}}{\footnote abc}{\mmath{\mr w}}B}";
    let (output, warnings) = open_bytes(source.as_slice())
        .unwrap()
        .export_markdown_with_warnings(&Default::default(), &Default::default())
        .unwrap();
    assert!(warnings.is_empty());
    assert!(
        output.text.starts_with(r"A\(x\)z\(y\)[^fn-1]\(w\)B"),
        "{}",
        output.text
    );
}

#[test]
#[cfg(feature = "equation")]
fn only_current_equations_are_visible_inside_reviewed_stories() {
    let pair = r"{\deleted Old{\mmath{\mr x}}}{\mmath{\mr y}}";
    for story in [
        "A@B",
        r"{\header A@B\par}Body",
        r"{\footer A@B\par}Body",
        r"A{\footnote @}B",
        r"A{\shp{\*\shpinst{\sp{\sn shapeType}{\sv 202}}{\shptxt @}}}B",
        r"A{\deleted{\*\atnid A}{\*\atnauthor Ada}\chatn{\*\annotation {\mmath{\mr x}}}}B@",
        r"A{\*\atnid A}{\*\atnauthor Ada}\chatn{\*\annotation @}B",
        r#"A{\field{\*\fldinst HYPERLINK "https://example.org"}{\fldrslt @}}B"#,
        r"A{\field{\*\fldinst {\deleted QUOTE value}}{\fldrslt {\mmath{\mr x}}}}B@",
    ] {
        let input = format!(r"{{\rtf1\ansi {}}}", story.replace('@', pair));
        let file = open_bytes(input.as_bytes()).unwrap();
        let mut equations = file.query("equation").unwrap();
        let current = equations
            .next()
            .unwrap_or_else(|| panic!("no equation in {story}"))
            .unwrap();
        assert!(equations.next().is_none(), "{story}");
        assert_eq!(
            property(&file, &current.path().to_string(), "latex"),
            "y",
            "{story}"
        );
        assert_eq!(file.to_bytes().unwrap(), input.as_bytes());
    }
}

#[test]
#[cfg(feature = "equation")]
fn deletion_inside_a_math_run_keeps_only_the_remaining_letters() {
    let input = br"{\rtf1 A{\mmath{\moMath{\mr{\deleted x}{\revised\deleted w}}}}B{\mmath{\moMath{\mr a{\deleted x}b}}}C{\mmath{\moMath{\mr c\deleted d}}}D}";
    let file = open_bytes(input.as_slice()).unwrap();
    assert_eq!(file.query("equation").unwrap().count(), 2);
    assert_eq!(property(&file, "/equation[1]", "latex"), "ab");
    assert_eq!(property(&file, "/equation[2]", "latex"), "c");
    assert_eq!(file.to_bytes().unwrap(), input);
}
