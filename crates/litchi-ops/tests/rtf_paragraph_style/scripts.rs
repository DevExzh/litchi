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
        r"Caf\'e9\u26085?",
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
