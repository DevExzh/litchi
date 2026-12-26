use super::{NewNode, each_owner, fixture, prop, reopen, text};
use litchi_ops::{Key, Placement, props::wire_entries};

const BODY: &str = "/slide[1]/shape[3]/paragraph[1]";

#[test]
fn adjacent_runs_stay_addressable_even_with_the_same_style() {
    each_owner(&fixture("ole/ppt/text_shapes.ppt"), |source| {
        let first = format!("{BODY}/run[1]");
        let second = format!("{BODY}/run[2]");
        let after = source
            .add(BODY, NewNode::wire("run").prop(Key::wire("text"), " tail"))
            .unwrap();
        let file = reopen(&after.file);
        assert_eq!(text(&file, &first), "Rectangle");
        assert_eq!(text(&file, &second), " tail");
        let request = [
            "text=🦊",
            "font=Georgia",
            "bold=true",
            "italic=true",
            "underline=single",
            "size=14pt",
            "lang=fr-FR",
            "baseline=20%",
            "color=#204060",
        ];
        let node = NewNode::wire("run")
            .at(Placement::before(second.as_str()).unwrap())
            .with_props(wire_entries(&request[..]))
            .unwrap();
        let added = file.add(BODY, node).unwrap();
        let inserted = reopen(&added.file);
        assert_eq!(text(&inserted, &second), "🦊");
        assert_eq!(text(&inserted, &first), "Rectangle");
        assert_eq!(text(&inserted, &format!("{BODY}/run[3]")), " tail");
        for attr in &request[1..] {
            let (key, value) = attr.split_once('=').unwrap();
            assert_eq!(
                prop(&inserted, &second, key).as_deref(),
                Some(value),
                "{key}"
            );
        }
        let same = inserted
            .set(second.as_str(), wire_entries(&request[..]))
            .unwrap();
        assert!(inserted.to_bytes().unwrap() == same.to_bytes().unwrap());
    });
}

#[test]
fn inserted_script_does_not_shift_the_next_paragraph_or_run() {
    let file = fixture("microsoft-office/powerpoint/powerpoint-text-table.ppt");
    let para = "/slide[1]/shape[2]/paragraph[2]";
    each_owner(&file, |source| {
        let first = format!("{para}/run[1]");
        let second = format!("{para}/run[2]");
        let node = NewNode::wire("run")
            .prop(Key::wire("superscript"), true)
            .prop(Key::wire("text"), "New")
            .at(Placement::Start);
        let next = reopen(&source.add(para, node).unwrap().file);
        assert_eq!(text(&next, &first), "New");
        assert_eq!(prop(&next, &first, "superscript").as_deref(), Some("true"));
        assert_eq!(text(&source, &first), text(&next, &second));
        assert_eq!(prop(&source, &first, "font"), prop(&next, &second, "font"));
        let prior = "/slide[1]/shape[2]/paragraph[1]";
        assert_eq!(text(&source, prior), text(&next, prior));
    });
}
