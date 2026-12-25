//! Script-specific controls in Word styles and ordinary text.
use super::{P, get, replay, value};
use litchi_ops::{Key, NewNode, open_bytes, props};

const R: &str = "/body/p[1]/r[1]";
const INPUT: &[u8]=br"{\rtf1\ansi{\fonttbl{\f0 Arial;}{\f1 Times;}{\f2 Mincho;}{\f3 Amiri;}}{\stylesheet{\s0 Normal;}{\s1\rtlch\fcs1\af3\afs34\ab\ai0\alang1025\ltrch\fcs0\kerning18\lang1033\langfe1041\loch\f1\hich\af1\dbch\af2 Head;}{\s2\sbasedon1\afs20 Sub;}}\pard A\par B\par}";

#[test]
fn word_slots_are_inherited_and_the_active_font_follows_the_run() {
    let f = open_bytes(INPUT).unwrap();
    let next = f.set(P, props! {Key::wire("style")=>"Sub"}).unwrap();
    for (k, v) in [
        ("font.latin", "Times"),
        ("font.ea", "Mincho"),
        ("font.cs", "Amiri"),
        ("size.cs", "10pt"),
        ("bold.cs", "true"),
        ("italic.cs", "false"),
        ("kern", "18"),
        ("lang.latin", "en-US"),
        ("lang.ea", "ja-JP"),
        ("lang.cs", "ar-SA"),
    ] {
        assert_eq!(value(&f, "/styles/Sub", k), v, "{k}");
        assert_eq!(value(&next, R, k), v, "{k}");
        assert_eq!(get(&next, "/body/p[2]/r[1]", k), None, "{k}");
        assert_eq!(
            next.set(R, props! {Key::wire(k)=>v})
                .unwrap()
                .to_bytes()
                .unwrap(),
            next.to_bytes().unwrap(),
            "{k}"
        );
    }
    replay(&next);
}

#[test]
fn edit_each_script_in_a_group_and_keep_text_and_unknown_controls_exact() {
    let src = br"{\rtf1\ansi\ansicpg1252{\*\keepme raw}{\b Caf\'e9\u26085?} outside\par}";
    let f = open_bytes(src.as_slice()).unwrap();
    let fields = || props! {Key::wire("font.latin")=>"Times",Key::wire("font.ea")=>"Mincho",Key::wire("font.cs")=>"Amiri", Key::wire("bold.cs")=>true,Key::wire("italic.cs")=>true,Key::wire("size.cs")=>"13pt",Key::wire("lang.cs")=>"ar-SA",Key::wire("lang.ea")=>"ja-JP",Key::wire("lang.latin")=>"fr-FR",Key::wire("kern")=>24};
    let commit = f
        .edit(|edit| {
            edit.set(R, fields())?;
            Ok(())
        })
        .unwrap();
    let next = commit.file();
    assert_eq!(next.text().unwrap(), f.text().unwrap());
    let bytes = next.to_bytes().unwrap();
    let wire = std::str::from_utf8(&bytes).unwrap();
    for s in [
        r"{\*\keepme raw}",
        r"Caf\'e9",
        r"\u26085?",
        r"\rtlch",
        r"\fcs1",
        r"\dbch",
        r"\loch",
    ] {
        assert!(wire.contains(s), "{wire}");
    }
    assert_eq!(get(next, "/body/p[1]/r[2]", "lang.cs"), None);
    assert_eq!(next.set(R, fields()).unwrap().to_bytes().unwrap(), bytes);
    assert_eq!(
        commit
            .patch()
            .inverse()
            .apply(next)
            .unwrap()
            .to_bytes()
            .unwrap(),
        src
    );
    replay(next);
}

#[test]
fn local_style_edits_and_initial_overrides_in_both_orders() {
    let f = open_bytes(INPUT).unwrap();
    let f=f.set("/styles/Head",props!{Key::wire("font.cs")=>"Times",Key::wire("kern")=>0,Key::wire("italic.cs")=>true}).unwrap();
    assert_eq!(value(&f, "/styles/Sub", "kern"), "0");
    assert_eq!(get(&f, R, "font.cs"), None);
    for node in [
        NewNode::wire("p")
            .prop(Key::wire("style"), "Head")
            .prop(Key::wire("bold.cs"), false),
        NewNode::wire("p")
            .prop(Key::wire("bold.cs"), false)
            .prop(Key::wire("style"), "Head"),
    ] {
        let next = f
            .add("/body", node.prop(Key::wire("text"), "New"))
            .unwrap()
            .file;
        let r = "/body/p[3]/r[1]";
        assert_eq!(value(&next, r, "bold.cs"), "false");
        assert_eq!(value(&next, r, "italic.cs"), "true");
        assert_eq!(value(&next, r, "font.cs"), "Times");
    }
}

#[test]
fn apply_an_existing_list_override_and_its_inherited_level() {
    let src=br"{\rtf1{\stylesheet{\s1\ls1 L;}{\s2\sbasedon1\ilvl0 Child;}}{\*\listtable{\list\listtemplateid1{\listlevel\levelnfc0\levelstartat3{\leveltext\'02\'00.;}{\levelnumbers\'01;}}\listid7}}{\*\listoverridetable{\listoverride\listid7\listoverridecount0\ls1}}\pard A\par B\par}";
    let f = open_bytes(src.as_slice())
        .unwrap()
        .set(P, props! {Key::wire("style")=>"Child"})
        .unwrap();
    assert_eq!(value(&f, P, "numId"), "1");
    assert_eq!(value(&f, P, "numLevel"), "0");
    assert_eq!(get(&f, "/body/p[2]", "numId"), None);
}

#[test]
fn heading_preserves_an_explicit_font_even_when_it_matches_the_normal_theme_name() {
    let bytes =
        include_bytes!("../../../../test-data/microsoft-office/word/word-embedded-fonts.rtf");
    let f = open_bytes(bytes.as_slice()).unwrap();
    let next = f.set(P, props! {Key::wire("style")=>"heading 1"}).unwrap();
    assert_eq!(value(&next, R, "font.latin"), "Aptos");
    assert_eq!(value(&next, R, "size"), "20pt");
    assert_eq!(f.text().unwrap(), next.text().unwrap());
}

#[test]
fn theme_roles_select_existing_slots_and_dump_concrete_fonts() {
    let src = br"{\rtf1{\fonttbl{\f0 Plain;}{\flomajor\f1 Head;}{\fdbminor\f2 East;}}\pard A\par}";
    let f = open_bytes(src.as_slice()).unwrap();
    let props = || props! {Key::wire("font.asciiTheme")=>"majorAscii",Key::wire("font.eaTheme")=>"minorEastAsia"};
    let next = f.set(R, props()).unwrap();
    assert_eq!(value(&next, R, "font.ascii"), "Head");
    assert_eq!(value(&next, R, "font.ea"), "East");
    assert_eq!(value(&next, R, "font.eaTheme"), "minorEastAsia");
    assert_eq!(
        next.set(R, props()).unwrap().to_bytes().unwrap(),
        next.to_bytes().unwrap()
    );
    let dump = next.dump().unwrap();
    assert_eq!(dump.warnings().len(), 1);
    let file = litchi_ops::create(litchi_core::FileFormat::Rtf)
        .unwrap()
        .batch(dump.items(), litchi_ops::BatchMode::Atomic)
        .unwrap()
        .into_file();
    assert_eq!(value(&file, R, "font.ascii"), "Head");
    assert_eq!(value(&file, R, "font.ea"), "East");
}

#[test]
fn set_a_script_font_after_applying_a_style() {
    let file = open_bytes(INPUT)
        .unwrap()
        .set(P, props! {Key::wire("style")=>"Head"})
        .unwrap();
    let changed = file.set(R, props! {Key::wire("font.ea")=>"Arial"}).unwrap();
    assert_eq!(value(&changed, R, "font.ea"), "Arial");
    assert_eq!(value(&changed, R, "font.latin"), "Times");
    assert_eq!(value(&changed, P, "style"), "Head");
    assert_eq!(get(&changed, "/body/p[2]/r[1]", "font.ea"), None);
}

#[test]
fn equal_inherited_properties_and_zero_kerning_keep_the_source() {
    let f = open_bytes(INPUT).unwrap();
    let same = f
        .set(
            "/styles/Sub",
            props! {Key::wire("size.cs")=>"10pt",Key::wire("kern")=>18,Key::wire("bold.cs")=>true},
        )
        .unwrap();
    assert_eq!(same.to_bytes().unwrap(), INPUT);
    let f = open_bytes(br"{\rtf1\pard\kerning24\lang1033\langnp1036 A\par}".as_slice()).unwrap();
    let fixed = f
        .set(
            R,
            props! {Key::wire("lang.latin")=>"en-US",Key::wire("kern")=>0},
        )
        .unwrap();
    let bytes = fixed.to_bytes().unwrap();
    assert_eq!(value(&fixed, R, "kern"), "0");
    assert!(
        std::str::from_utf8(&bytes)
            .unwrap()
            .contains(r"\langnp1033")
    );
    assert_eq!(
        fixed
            .set(
                R,
                props! {Key::wire("kern")=>0,Key::wire("lang.latin")=>"en-US"}
            )
            .unwrap()
            .to_bytes()
            .unwrap(),
        bytes
    );
}

#[test]
fn switching_to_normal_resets_the_previous_composite_and_kerning() {
    let f = open_bytes(INPUT).unwrap();
    let head = f.set(P, props! {Key::wire("style")=>"Head"}).unwrap();
    let normal = head.set(P, props! {Key::wire("style")=>"Normal"}).unwrap();
    assert_eq!(value(&normal, R, "font.latin"), "Arial");
    assert_eq!(value(&normal, R, "kern"), "0");
    assert_eq!(value(&normal, R, "bold.cs"), "false");
    assert_eq!(value(&normal, R, "size.cs"), "12pt");
}

#[test]
fn replay_event_budget_keeps_the_primary_font_and_text() {
    let body = "a".repeat(litchi_rtf::read::SourceLimits::DEFAULT_MAX_EVENTS - 54);
    let src = format!(
        r"{{\rtf1{{\fonttbl{{\f0 Arial;}}}}\pard\afs32\lang1033\kerning14\hich\af0\loch\f0 {body}\par}}"
    );
    let f = open_bytes(src.into_bytes()).unwrap();
    let dump = f.dump().unwrap();
    assert_eq!(dump.warnings().len(), 1);
    let run = dump.items().last().unwrap().props.as_ref().unwrap();
    assert!(run.get(Key::wire("kern")).is_none());
    assert_eq!(run.get(Key::wire("font")).unwrap().as_text(), Some("Arial"));
    assert_eq!(
        run.get(Key::wire("text")).unwrap().as_text(),
        Some(body.as_str())
    );
}

#[test]
fn change_the_selected_east_asian_font_without_reencoding_shift_jis() {
    let input=br"{\rtf1\ansi\ansicpg932{\fonttbl{\f0\fcharset0 Arial;}{\f1\fcharset128 Mincho;}{\f2\fcharset128 Gothic;}}\pard{\loch\af0\hich\af0\dbch\f1 \'82\'a0\u25991?}\par}";
    let file = open_bytes(input.as_slice()).unwrap();
    assert_eq!(value(&file, R, "font.ea"), "Mincho");
    assert_eq!(value(&file, R, "font.latin"), "Arial");
    let next = file
        .set(R, props! {Key::wire("font.ea")=>"Gothic"})
        .unwrap();
    assert_eq!(file.text().unwrap(), next.text().unwrap());
    assert_eq!(value(&next, R, "font"), "Gothic");
    assert_eq!(value(&next, R, "font.ea"), "Gothic");
    let bytes = next.to_bytes().unwrap();
    let rtf = std::str::from_utf8(&bytes).unwrap();
    assert!(rtf.contains(r"\'82\'a0"));
    assert!(rtf.contains(r"\u25991?"));
}

#[test]
fn word_theme_variants_keep_their_charset_and_choose_a_base_on_change() {
    let input =
        include_bytes!("../../../../test-data/microsoft-office/word/word-bidi-eastasia.rtf");
    let file = open_bytes(input.as_slice()).unwrap();
    assert_eq!(value(&file, R, "font.csTheme"), "minorBidi");
    let same = file
        .set(R, props! {Key::wire("font.csTheme")=>"minorBidi"})
        .unwrap();
    assert_eq!(same.to_bytes().unwrap(), input);
    let changed = file
        .set(R, props! {Key::wire("font.asciiTheme")=>"majorHAnsi"})
        .unwrap();
    assert_eq!(value(&changed, R, "font"), "Aptos Display");
    let f=open_bytes(br"{\rtf1{\fonttbl{\f0\fcharset0 Plain;}{\fdbmajor\f1\fcharset238 East CE;}{\fdbmajor\f2\fcharset0 East;}}\pard{\dbch\f1 One}{\dbch\f0 Two}\par}".as_slice()).unwrap();
    let next = f
        .set(
            "/body/p[1]/*",
            props! {Key::wire("font.eaTheme")=>"majorEastAsia"},
        )
        .unwrap();
    assert_eq!(value(&next, R, "font.ea"), "East CE");
    assert_eq!(value(&next, "/body/p[1]/r[2]", "font.ea"), "East");
}

#[test]
fn retained_languages_survive_dump_and_equal_edits() {
    let src = br"{\rtf1\pard\lang1024\langfe1024\noproof\langnp1033\langfenp1041 A\par}";
    let f = open_bytes(src.as_slice()).unwrap();
    for (k, v) in [("lang.latin", "en-US"), ("lang.ea", "ja-JP")] {
        assert_eq!(value(&f, R, k), v);
        assert_eq!(
            f.set(R, props! {Key::wire(k)=>v})
                .unwrap()
                .to_bytes()
                .unwrap(),
            src
        );
    }
    replay(&f);
    let next = f.set(R, props! {Key::wire("lang.latin")=>"fr-FR"}).unwrap();
    assert_eq!(value(&next, R, "lang.latin"), "fr-FR");
    assert_eq!(value(&next, R, "noproof"), "true");
    assert!(
        String::from_utf8(next.to_bytes().unwrap())
            .unwrap()
            .contains(r"\langnp1036")
    );
    let proof = next.set(R, props! {Key::wire("noproof")=>false}).unwrap();
    let bytes = proof.to_bytes().unwrap();
    let raw = std::str::from_utf8(&bytes).unwrap();
    assert!(
        raw.contains(r"\lang1036") && raw.contains(r"\langfe1041"),
        "{raw}"
    );
    assert_eq!(value(&proof, R, "noproof"), "false");
}

#[test]
fn removing_numbering_also_removes_only_its_fallback_label() {
    let src=br"{\rtf1{\stylesheet{\s0 Normal;}{\s1\ls1 List;}}{\listtext\pard\plain {3.}\tab}\pard\s1\ls1 A\par{\listtext\pard\plain 4.\tab}\pard\s1\ls1 B\par}";
    let f = open_bytes(src.as_slice()).unwrap();
    let edit = f
        .edit(|e| e.set(P, props! {Key::wire("style")=>"Normal"}))
        .unwrap();
    let bytes = edit.file().to_bytes().unwrap();
    let next = std::str::from_utf8(&bytes).unwrap();
    assert!(!next.contains("3."), "{next}");
    assert!(next.contains(r"{\listtext\pard\plain 4.\tab}"));
    assert_eq!(
        edit.patch()
            .inverse()
            .apply(edit.file())
            .unwrap()
            .to_bytes()
            .unwrap(),
        src
    );
}

#[test]
fn a_second_assignment_compares_with_the_first_in_the_same_batch() {
    use litchi_ops::{BatchItem, BatchMode};
    let src=br"{\rtf1{\fonttbl{\flomajor\f0 Arial;}{\fhimajor\f1 Times;}{\fdbmajor\f2 Mincho;}{\fbimajor\f3 Amiri;}{\flominor\f4 Aptos;}}\pard\rtlch\fcs1\af3\afs24\ab\ai0\alang1025\ltrch\fcs0\kerning2\lang1033\langfe1041\hich\af1\dbch\af2\loch\f0 A\par}";
    let f = open_bytes(src.as_slice()).unwrap();
    for (key, other) in [
        ("font.ascii", "Aptos"),
        ("font.hAnsi", "Aptos"),
        ("font.ea", "Times"),
        ("font.cs", "Times"),
        ("font.asciiTheme", "minorAscii"),
        ("font.hAnsiTheme", "minorAscii"),
        ("font.eaTheme", "minorAscii"),
        ("font.csTheme", "minorAscii"),
        ("size.cs", "17pt"),
        ("bold.cs", "false"),
        ("italic.cs", "true"),
        ("lang.latin", "fr-FR"),
        ("lang.ea", "zh-CN"),
        ("lang.cs", "he-IL"),
        ("kern", "22"),
        ("font.latin", "Arial"),
    ] {
        let file = if key == "font.latin" {
            f.set(R, props! {Key::wire(key)=>"Aptos"}).unwrap()
        } else {
            f.clone()
        };
        let orig = value(&file, R, key);
        let item = |v: &str| {
            let mut item = BatchItem::new("set");
            item.path = Some(R.into());
            item.props = Some(props! {Key::wire(key)=>v.to_owned()}.into_iter().collect());
            item
        };
        let first = item(other);
        let second = item(&orig);
        let result = file.batch([&first, &second], BatchMode::Atomic).unwrap();
        assert_eq!(value(result.file(), R, key), orig, "{key}");
    }
}

#[test]
fn complete_definitions_reset_the_parent_and_direct_overrides_survive() {
    let input=br"{\rtf1{\stylesheet{\s0\ql\li0\ri0\widctlpar\lin0\rin0\fs24\cgrid Normal;}{\s1\ql\li720\ri360\fi-300\sb200\sa400\sl480\slmult1\keep\keepn\pagebb\widctlpar\outlinelevel1\tqr\tx720\brdrt\brdrs\brdrw10\lin720\rin360\fs40\b\i\kerning24\cgrid Parent;}{\s2\ql\li0\ri0\widctlpar\lin0\rin0\fs30\cgrid\sbasedon1 Child;}}\pard\plain\widctlpar A\par\pard\plain Next\par}";
    let f = open_bytes(input.as_slice()).unwrap();
    let parent = f.set(P, props! {Key::wire("style")=>"Parent"}).unwrap();
    let next = parent.set(P, props! {Key::wire("style")=>"Child"}).unwrap();
    for k in [
        "indent",
        "rightIndent",
        "firstLineIndent",
        "spaceBefore",
        "spaceAfter",
    ] {
        assert_eq!(value(&next, P, k), "0pt", "{k}");
    }
    for k in ["keepNext", "keepLines", "pageBreakBefore"] {
        assert_eq!(value(&next, P, k), "false", "{k}");
    }
    assert_eq!(value(&next, P, "outlineLvl"), "9");
    for k in ["border.top", "tabs", "lineSpacing"] {
        assert_eq!(get(&next, P, k), None, "{k}");
    }
    assert_eq!(value(&next, R, "bold"), "false");
    assert_eq!(value(&next, R, "italic"), "false");
    assert_eq!(value(&next, R, "kern"), "0");
    let again = next.set(P, props! {Key::wire("style")=>"Parent"}).unwrap();
    assert_eq!(value(&again, P, "spaceAfter"), "20pt");
    assert_eq!(value(&again, R, "kern"), "24");
    assert_eq!(value(&again, P, "outlineLvl"), "1");
    let direct = parent
        .set(
            P,
            props! {Key::wire("style")=>"Child",Key::wire("spaceAfter")=>"3pt"},
        )
        .unwrap();
    let changed = direct
        .set(P, props! {Key::wire("style")=>"Parent"})
        .unwrap();
    assert_eq!(value(&changed, P, "spaceAfter"), "3pt");
}

#[test]
fn an_equal_theme_is_a_noop_across_named_style_variants() {
    let raw = include_bytes!("../../../../test-data/microsoft-office/word/word-tables-layout.rtf");
    let file = open_bytes(raw.as_slice()).unwrap();
    let path = "/styles/Grid Table 2 Accent 1";
    let theme = value(&file, path, "font.csTheme");
    let same = file
        .set(path, props! {Key::wire("font.csTheme")=>theme})
        .unwrap();
    assert_eq!(same.to_bytes().unwrap(), raw);
    assert!(
        file.set(path, props! {Key::wire("font.csTheme")=>"majorBidi"})
            .is_err()
    );
}

#[test]
fn sparse_list_styles_preserve_the_language_of_grouped_runs() {
    let raw = include_bytes!(
        "../../../../test-data/libreoffice-core/sw/qa/extras/rtfimport/data/tdf108947.rtf"
    );
    let f = open_bytes(raw.as_slice()).unwrap();
    for (i, style) in [(1, "Star List"), (6, "Hand List")] {
        let path = format!("/body/p[{i}]");
        let next = f
            .set(path.as_str(), props! {Key::wire("style")=>style})
            .unwrap();
        assert_eq!(value(&next, &path, "style"), style);
        let run = format!("{path}/r[1]");
        assert_eq!(value(&next, &run, "lang.latin"), "en-CA");
        assert_eq!(next.text().unwrap(), f.text().unwrap());
    }
}
