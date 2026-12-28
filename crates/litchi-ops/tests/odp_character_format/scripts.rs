//! No-op detection must include the text attributes used for each script.
use super::{BOX, FIRST, prop, reopen, styled_run, text_fixture};
use litchi_ops::{Key, props};

#[test]
fn general_font_repairs_different_faces_at_every_level() {
    let attrs = r#"fo:font-family="Arial" style:font-family-asian="Arial" style:font-family-complex="Arial""#;
    for key in ["font-name", "font-name-asian", "font-name-complex"] {
        for target in [BOX, "/slide[1]/shape[1]/p[1]", FIRST] {
            let correct = styled_run(attrs);
            let bytes = correct.to_bytes().unwrap();
            let edit = || props! {Key::wire("font")=>"Arial"};
            assert_eq!(
                correct.set(target, edit()).unwrap().to_bytes().unwrap(),
                bytes
            );
            let file = styled_run(&format!(r#"{attrs} style:{key}="Other""#));
            let commit = file.edit(|tx| tx.set(target, edit())).unwrap();
            let updated = reopen(commit.file());
            assert_ne!(updated.to_bytes().unwrap(), file.to_bytes().unwrap());
            for attr in ["font", "font.ea", "font.cs"] {
                assert_eq!(prop(&updated, FIRST, attr).as_deref(), Some("Arial"));
            }
            let same = updated.set(target, edit()).unwrap();
            assert_eq!(updated.to_bytes().unwrap(), same.to_bytes().unwrap());
            assert_eq!(
                commit
                    .patch()
                    .inverse()
                    .apply(commit.file())
                    .unwrap()
                    .to_bytes()
                    .unwrap(),
                file.to_bytes().unwrap()
            );
        }
    }
}

#[test]
fn script_overrides_on_later_runs_are_not_skipped() {
    let file = text_fixture(
        r#"<style:style style:name="A" style:family="text"><style:text-properties fo:font-family="Arial" style:font-family-asian="Arial" style:font-family-complex="Arial"/></style:style>
        <style:style style:name="B" style:family="text"><style:text-properties fo:font-family="Arial" style:font-family-asian="Courier" style:font-family-complex="Courier"/></style:style>"#,
        r#"<text:p><text:span text:style-name="A">Hi</text:span><text:span text:style-name="B">日本</text:span></text:p>"#,
    );
    let edited = file.set(BOX, props! {Key::wire("font")=>"Arial"}).unwrap();
    for key in ["font", "font.ea", "font.cs"] {
        assert_eq!(prop(&edited, BOX, key).as_deref(), Some("Arial"));
    }
}

#[test]
fn typography_repeats_are_noops_only_after_the_scripts_agree() {
    for (key, value, local, western, other) in [
        ("size", "24pt", "font-size", "24pt", "10pt"),
        ("bold", "true", "font-weight", "bold", "normal"),
        ("italic", "true", "font-style", "italic", "normal"),
    ] {
        for target in [BOX, FIRST] {
            let file = styled_run(&format!(
                r#"fo:{local}="{western}" style:{local}-asian="{other}" style:{local}-complex="{other}""#
            ));
            let set = || props! {Key::wire(key)=>value};
            let edited = file.set(target, set()).unwrap();
            let xml = String::from_utf8(edited.to_bytes().unwrap()).unwrap();
            for script in ["asian", "complex"] {
                assert!(xml.contains(&format!(r#"style:{local}-{script}="{western}""#)));
            }
            assert_eq!(
                edited.set(target, set()).unwrap().to_bytes().unwrap(),
                edited.to_bytes().unwrap()
            );
        }
    }
}

#[test]
fn missing_complex_size_with_matching_asian_size_is_not_an_override() {
    let bytes = include_bytes!("../../../../test-data/odf/odp/tdf169979.odp");
    let file = litchi_ops::open_bytes(bytes.to_vec()).unwrap();
    let reported = prop(&file, BOX, "size").unwrap();
    assert_eq!(reported, "44pt");
    let same = file.set(BOX, props! {Key::wire("size")=>reported}).unwrap();
    assert!(same.to_bytes().unwrap() == bytes);
}

#[test]
fn absent_script_attributes_do_not_change_western_values() {
    for attrs in [
        r#"fo:font-weight="normal" fo:font-style="normal" fo:font-family="Arial""#,
        r#"fo:font-weight="bold" fo:font-style="italic" fo:font-family="Arial" style:font-weight-asian="bold""#,
    ] {
        let file = styled_run(attrs);
        for target in [BOX, "/slide[1]/shape[1]/p[1]", FIRST] {
            for key in ["bold", "italic", "font"] {
                let reported = prop(&file, target, key).unwrap();
                let same = file.set(target, props! {Key::wire(key)=>reported}).unwrap();
                assert!(
                    file.to_bytes().unwrap() == same.to_bytes().unwrap(),
                    "{target} {key}"
                );
            }
        }
    }
}
