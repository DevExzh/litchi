//! Paragraph patches preserve direct formatting and unrelated source state.
use super::{P, get, value};
use litchi_ops::{Key, NewNode, PropValue, open_bytes, props};

fn document(body: &str) -> Vec<u8> {
    format!(r"{{\rtf1\ansi{{\colortbl;\red255;\blue255;\green255;}}{{\stylesheet{{\s0 Normal;}}{{\s1\qc\b\cf1\fs32\sbasedon0 Head;}}{{\s2\i\li720\sbasedon1 Kid;}}}}{body}}}").into_bytes()
}

#[test]
fn style_keeps_direct_properties_and_numbering_in_either_order() {
    let f=open_bytes(document(r"\pard\plain\s0\cf2\fs20\qr\ls1\ilvl0\cbpat2\fi-360\li600\brdrb\brdrs\brdrw10\tx360 Own\par\pard\plain Next\par")).unwrap();
    let next = f.set(P, props! {Key::wire("style")=>"Kid"}).unwrap();
    for key in [
        "align",
        "indent",
        "firstLineIndent",
        "numId",
        "numLevel",
        "border.bottom",
        "tabs",
        "fill",
    ] {
        assert_eq!(value(&f, P, key), value(&next, P, key), "{key}");
    }
    for (key, want) in [
        ("color", "#0000FF"),
        ("size", "10pt"),
        ("bold", "true"),
        ("italic", "true"),
    ] {
        assert_eq!(value(&next, "/body/p[1]/r[1]", key), want);
    }
    let f = open_bytes(document(r"\pard A\par Next\par")).unwrap();
    let style = || props! {Key::wire("style")=>"Head"};
    let fill = || props! {Key::wire("fill")=>"001122"};
    for changed in [
        f.set(P, fill()).unwrap().set(P, style()).unwrap(),
        f.set(P, style()).unwrap().set(P, fill()).unwrap(),
        f.set(
            P,
            props! {Key::wire("style")=>"Head",Key::wire("fill")=>"001122"},
        )
        .unwrap(),
    ] {
        assert_eq!(value(&changed, P, "fill"), "#001122");
        assert_eq!(value(&changed, P, "style"), "Head");
    }
}

#[test]
fn every_run_has_its_own_overrides() {
    let f = open_bytes(document(
        r"\pard\plain{\cf2\fs20 Own} rest\par\pard\plain\s1\qc\b\cf2\fs32 Blue\par",
    ))
    .unwrap();
    let f = f.set(P, props! {Key::wire("style")=>"Kid"}).unwrap();
    for (r, color, size) in [
        ("/body/p[1]/r[1]", "#0000FF", "10pt"),
        ("/body/p[1]/r[2]", "#FF0000", "16pt"),
    ] {
        assert_eq!(value(&f, r, "color"), color);
        assert_eq!(value(&f, r, "size"), size);
        assert_eq!(value(&f, r, "bold"), "true");
        assert_eq!(value(&f, r, "italic"), "true");
    }
    let f = f
        .set("/body/p[2]", props! {Key::wire("style")=>"0"})
        .unwrap();
    assert_eq!(value(&f, "/body/p[2]/r[1]", "color"), "#0000FF");
    assert_eq!(value(&f, "/body/p[2]/r[1]", "bold"), "false");
}

#[test]
fn nested_stories_and_character_groups_do_not_terminate_the_body_scan() {
    for body in [
        r"\pard\plain {\b Bold} text\par plain\par",
        r"\pard\plain Text{\footnote\pard\plain Note\par} more\par\pard next\par",
        r"\pard\plain {\shp{\*\shpinst\shpleft0\shptop0\shpright100\shpbottom100{\sp{\sn shapeType}{\sv 202}}{\shptxt\pard\plain tb\par}}}A\par\pard B\par",
    ] {
        let f = open_bytes(document(body)).unwrap();
        let changed = f.set(P, props! {Key::wire("fill")=>"123456"}).unwrap();
        assert_eq!(value(&changed, P, "fill"), "#123456");
        assert_eq!(get(&changed, "/body/p[2]", "fill"), None);
        assert_eq!(f.text().unwrap(), changed.text().unwrap());
    }
}

#[test]
fn no_group_can_capture_a_section_boundary() {
    for body in [
        r"A\par B\sect\sectd\sbknone\cols2 C\par D\par",
        r"A\par\sect\sectd\sbknone\cols2 C\par D\par",
    ] {
        let f = open_bytes(document(body)).unwrap();
        let result = f.set("/body/p[2]", props! {Key::wire("fill")=>"123456"});
        match result {
            Err(e) => assert!(
                e.to_string().contains("sect") || e.message().contains("sect"),
                "{e:?}"
            ),
            Ok(next) => {
                let bytes = next.to_bytes().unwrap();
                let source = std::str::from_utf8(&bytes).unwrap();
                let (before, _) = source.split_once(r"\sect\sectd\sbknone\cols2").unwrap();
                assert_eq!(before.matches('{').count() - before.matches('}').count(), 1);
            },
        }
    }
}

#[test]
fn local_controls_leave_unrelated_words_in_effect() {
    for word in [
        r"\qd",
        r"\qk10",
        r"\qt",
        r"\hyphpar0",
        r"\rtlpar",
        r"\spv",
        r"\collapsed",
        r"\level3",
        r"\subdocument3",
    ] {
        for (key, v) in [
            ("fill", "123456"),
            ("border.top", "single"),
            ("tabs", "180,720:center"),
            ("lineSpacing", "1.5x"),
        ] {
            let src = format!(r"{{\rtf1\pard{word} X\par Next\par}}");
            let file = open_bytes(src.as_bytes()).unwrap();
            let bytes = file
                .set(P, props! {Key::wire(key)=>v})
                .unwrap()
                .to_bytes()
                .unwrap();
            let raw = std::str::from_utf8(&bytes).unwrap();
            assert!(
                raw.contains(word) && !raw.contains(r"\ql") && raw.matches(r"\pard").count() == 1,
                "{key} {raw}"
            );
        }
    }
    let f = open_bytes(document(r"\pard\qd\tx720 X\par B\par")).unwrap();
    assert!(
        f.set(P, props! {Key::wire("tabs")=>PropValue::Null})
            .is_err()
    );
}

#[test]
fn a_style_with_unsupported_properties_is_refused() {
    for word in [
        r"\outl",
        r"\highlight1",
        r"\ulc1",
        r"\charscalex80",
        r"\ls1",
    ] {
        let f = open_bytes(
            format!(
                r"{{\rtf1{{\colortbl;\red255;}}{{\stylesheet{{\s2{word} Title;}}}}\pard X\par}}"
            )
            .into_bytes(),
        )
        .unwrap();
        assert!(
            f.set(P, props! {Key::wire("style")=>"Title"}).is_err(),
            "{word}"
        );
        assert!(
            f.add(
                "/body",
                NewNode::wire("p").prop(Key::wire("style"), "Title")
            )
            .is_err(),
            "{word}"
        );
    }
}

#[test]
fn aliases_conflict_and_the_compound_values_follow_word_units() {
    let file = open_bytes(document(r"\pard A\par")).unwrap();
    let f = file
        .set(
            P,
            props! {
                Key::wire("styleName")=>"Kid",
                Key::wire("pBdr.top")=>"thin;1pt;FF0000",
                Key::wire("shd")=>"pct37;0000FF;FF0000",
                Key::wire("tabs")=>"720:right,360:center"
            },
        )
        .unwrap();
    assert_eq!(value(&f, P, "style"), "Kid");
    assert_eq!(value(&f, P, "border.top"), "single;8;FF0000;0");
    assert_eq!(value(&f, P, "shd"), "pct37;0000FF;FF0000");
    assert_eq!(value(&f, "/body/p[1]/tab[1]", "pos"), "360");
    assert!(String::from_utf8_lossy(&f.to_bytes().unwrap()).contains(r"\shading3750"));
    let f = f
        .set(
            P,
            props! {Key::wire("shading")=>"010203",Key::wire("styleId")=>"1"},
        )
        .unwrap();
    assert_eq!(value(&f, P, "fill"), "#010203");
    assert_eq!(value(&f, P, "style"), "Head");
    for properties in [
        props! {Key::wire("styleName")=>"Kid",Key::wire("style")=>"Head"},
        props! {Key::wire("fill")=>"123456",Key::wire("shading")=>"123456"},
        props! {Key::wire("pBdr.top")=>"thin",Key::wire("border.top")=>"double"},
    ] {
        assert!(file.set(P, properties).is_err());
    }
}

#[test]
fn dump_warns_once_for_unreplayable_properties() {
    for word in [
        r"\s1",
        r"\bgdkhoriz\cbpat1",
        r"\shading2520",
        r"\brdrt\brdrs\brdrsh",
        r"\brdrt\brdrs\brdrw100",
        r"\tx-300",
        r"\sl-300\slmult1",
    ] {
        let f = open_bytes(document(&format!(r"\pard{word} X\par\pard{word} Y\par"))).unwrap();
        let dump = f.dump().unwrap();
        assert_eq!(dump.warnings().len(), 1, "{word} {:?}", dump.warnings());
        let rebuilt = litchi_ops::create(litchi_core::FileFormat::Rtf)
            .unwrap()
            .batch(dump.items(), litchi_ops::BatchMode::Atomic)
            .unwrap()
            .into_file();
        assert_eq!(f.text().unwrap(), rebuilt.text().unwrap(), "{word}");
    }
    let f = open_bytes(document(r"\pard\s16 A\par")).unwrap();
    assert_eq!(get(&f, P, "style"), None);
    assert_eq!(f.get(P).unwrap().view().style().unwrap(), None);
}

#[test]
fn undo_restores_the_source_exactly_and_redo_restores_the_style_splices() {
    let input = document(r"\pard\plain\fs20\qr A\par B\par\pard C\par");
    let source = open_bytes(input.as_slice()).unwrap();
    let commit = source
        .edit(|edit| {
            edit.set(P, props! {Key::wire("style")=>"Kid"})?;
            edit.set(
                "/body/p[2]",
                props! {Key::wire("fill")=>"123456",Key::wire("tabs")=>"720:right:dot"},
            )?;
            edit.set(
                "/body/p[3]",
                props! {Key::wire("direction")=>"rtl",Key::wire("border.top")=>"single;4;ABCDEF;1"},
            )?;
            Ok(())
        })
        .unwrap();
    let restored = commit.patch().inverse().apply(commit.file()).unwrap();
    assert_eq!(restored.to_bytes().unwrap(), input);
    let redone = commit.patch().apply(&restored).unwrap();
    assert_eq!(
        redone.to_bytes().unwrap(),
        commit.file().to_bytes().unwrap()
    );
}

#[test]
fn the_mark_can_be_in_its_own_run_or_in_a_group_that_continues() {
    for body in [
        r"\pard\plain {\i A}{\b\par }B\par",
        r"\pard\plain {\b A\par B\par}C\par",
        r"\pard{\i A}{\footnote\pard F\par}{\b\par}\pard B\par",
    ] {
        let f = open_bytes(document(body)).unwrap();
        let next = f.set(P, props! {Key::wire("fill")=>"123456"}).unwrap();
        assert_eq!(value(&next, P, "fill"), "#123456", "{body}");
        assert!(get(&next, "/body/p[2]", "fill").is_none(), "{body}");
        assert_eq!(f.text().unwrap(), next.text().unwrap());
    }
}

#[test]
fn a_reset_does_not_drop_inherited_controls() {
    for body in [
        r"\qd\tx720 A\par B\par",
        r"\pard\hyphpar0\tx720 A\par B\par",
    ] {
        let f = open_bytes(document(body)).unwrap();
        assert!(
            f.set("/body/p[2]", props! {Key::wire("tabs")=>PropValue::Null})
                .is_err(),
            "{body}"
        );
    }
}

#[test]
fn inherited_unsupported_properties_are_named() {
    for (word, kind) in [
        (r"\ulc1", "ulc"),
        (r"\charscalex80", "charscalex"),
        (r"\ls1", "ls"),
        (r"\shad", "shadow"),
    ] {
        let bytes = format!(
            r"{{\rtf1{{\colortbl;\red255;}}{{\stylesheet{{\s1{word} Title;}}{{\s2\sbasedon1 Child;}}}}\pard X\par}}"
        );
        let f = open_bytes(bytes.into_bytes()).unwrap();
        let err = f.set(P, props! {Key::wire("style")=>"Child"}).unwrap_err();
        assert!(err.message().contains(kind), "{word} {err}");
    }
}

#[test]
fn manual_line_height_survives_a_style_with_proportional_spacing() {
    let f =
        open_bytes(br"{\rtf1{\stylesheet{\s1\sl360\slmult1 Head;}}\pard\sl-300 Own\par}".to_vec())
            .unwrap();
    let next = f.set(P, props! {Key::wire("style")=>"Head"}).unwrap();
    assert_eq!(value(&next, P, "lineSpacing"), "15pt");
    assert_eq!(value(&next, P, "lineRule"), "exact");
}

#[test]
fn a_list_label_precedes_the_numbered_paragraph_controls() {
    let f = open_bytes(document(
        r"{\listtext\pard\plain 1.\tab}\pard\fi-360\li720\ls1{\fs12 A\par}\pard B\par",
    ))
    .unwrap();
    let edited = f.set(P, props! {Key::wire("fill")=>"123456"}).unwrap();
    assert_eq!(value(&edited, P, "fill"), "#123456");
    assert_eq!(value(&edited, P, "numId"), value(&f, P, "numId"));
    assert_eq!(f.text().unwrap(), edited.text().unwrap());
}

#[test]
fn nested_inheritance_and_unsorted_stops_survive_edits() {
    let f = open_bytes(document(
        r"{\pard\hyphpar0\tx720\tx360 A\par B\par}\pard C\par",
    ))
    .unwrap();
    assert!(
        f.set("/body/p[2]", props! {Key::wire("tabs")=>PropValue::Null})
            .is_err()
    );
    let same = f.set(P, props! {Key::wire("tabs")=>"720,360"}).unwrap();
    assert_eq!(same.to_bytes().unwrap(), f.to_bytes().unwrap());
}

#[test]
fn word_paragraph_defaults_are_materialized_and_runs_are_checked_individually() {
    let style = r"\wrapdefault\aspalpha\aspnum\faauto\adjustright\contextualspace\itap0";
    let document = |extra: &str, text: &str| {
        format!(r"{{\rtf1{{\stylesheet{{\s1\qc{style}{extra} Heading;}}{{\s2\sbasedon1 Child;}}}}\pard {text}\par second\par}}").into_bytes()
    };
    let f = open_bytes(document("", "first")).unwrap();
    let next = f.set(P, props! {Key::wire("style")=>"Child"}).unwrap();
    assert_eq!(value(&next, P, "align"), "center");
    let b = next.to_bytes().unwrap();
    let body = std::str::from_utf8(&b)
        .unwrap()
        .split_once("Child;}}")
        .unwrap()
        .1;
    for key in [
        r"\aspalpha",
        r"\aspnum",
        r"\adjustright",
        r"\contextualspace",
    ] {
        assert!(body.contains(key), "{body}");
    }
    let defaults = r"\rtlch\fcs1\af0\afs24\alang1025\ltrch\fcs0\lang1033\kerning2\cgrid";
    let f = open_bytes(document(defaults, &format!("{defaults} first"))).unwrap();
    let next = f.set(P, props! {Key::wire("style")=>"Child"}).unwrap();
    assert_eq!(value(&next, P, "style"), "Child");
    let f = open_bytes(document(
        defaults,
        &format!(r"{defaults} first{{\lang1036 second}}"),
    ))
    .unwrap();
    let next = f.set(P, props! {Key::wire("style")=>"Child"}).unwrap();
    assert_eq!(value(&next, "/body/p[1]/r[2]", "lang.latin"), "fr-FR");
}

#[test]
fn word_quote_style_sets_paired_emphasis_without_overwriting_script_fonts() {
    let bytes = include_bytes!("../../../../test-data/microsoft-office/word/word-rtf-minimal.rtf");
    let file = open_bytes(bytes.as_slice()).unwrap();
    let next = file.set(P, props! {Key::wire("style")=>"Quote"}).unwrap();
    assert_eq!(value(&next, P, "style"), "Quote");
    assert_eq!(value(&next, "/body/p[1]/r[1]", "italic"), "true");
    let output = next.to_bytes().unwrap();
    assert!(output.windows(4).any(|part| part == br"\ai1"));
    assert_eq!(
        next.set(P, props! {Key::wire("style")=>"Quote"})
            .unwrap()
            .to_bytes()
            .unwrap(),
        output
    );
    let heading = file.set(P, props! {Key::wire("style")=>"1"}).unwrap();
    let run = "/body/p[1]/r[1]";
    assert_eq!(value(&heading, run, "font.latin"), "Aptos Display");
    assert_eq!(value(&heading, run, "size.cs"), "20pt");
    assert_eq!(value(&heading, run, "font.eaTheme"), "majorEastAsia");
    assert_eq!(value(&heading, run, "font.csTheme"), "majorBidi");
}

#[test]
fn explicit_zero_logical_indents_do_not_override_a_new_style() {
    let f=open_bytes(br"{\rtf1{\stylesheet{\s1\li720\lin720\ri360\rin360 Inset;}}\pard\li0\lin0\ri0\rin0 A\par B\par}".to_vec()).unwrap();
    let next = f.set(P, props! {Key::wire("style")=>"Inset"}).unwrap();
    let bytes = next.to_bytes().unwrap();
    let body = std::str::from_utf8(&bytes)
        .unwrap()
        .split_once("Inset;}}")
        .unwrap()
        .1;
    assert!(
        body.contains(r"\lin720") && body.contains(r"\rin360"),
        "{body}"
    );
    assert_eq!(value(&next, "/body/p[2]", "indent"), "0pt");
}
