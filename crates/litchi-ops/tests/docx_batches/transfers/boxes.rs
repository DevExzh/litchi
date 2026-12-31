//! Linked text boxes are copied only in complete chains.
use super::super::{XML, bytes_with_xml, main_document_xml};
use super::{BatchMode, Code, check, failed, items};
const WPS: &str = "http://schemas.microsoft.com/office/word/2010/wordprocessingShape";
const VML: &str = "urn:schemas-microsoft-com:vml";

fn file(first: &str, second: &str, split: bool) -> litchi_ops::File {
    let group =
        |inner: &str| format!(r#"<w:r><w:drawing><wpg:wgp>{inner}</wpg:wgp></w:drawing></w:r>"#);
    let body = if split {
        format!("<w:p>{}</w:p><w:p>{}</w:p>", group(first), group(second))
    } else {
        format!("<w:p>{}</w:p>", group(&format!("{first}{second}")))
    };
    let xml=XML.replace("<w:body>",&format!(r#"<w:body xmlns:wps="{WPS}" xmlns:v="{VML}" xmlns:wpg="http://schemas.microsoft.com/office/word/2010/wordprocessingGroup">{body}"#));
    litchi_ops::open_bytes(bytes_with_xml(&xml)).unwrap()
}

const FIRST: &str =
    r#"<wps:wsp><wps:txbx id="5"><w:txbxContent><w:p/></w:txbxContent></wps:txbx></wps:wsp>"#;
const NEXT: &str = r#"<wps:wsp><wps:linkedTxbx id="5" seq="1"/></wps:wsp>"#;
const V_FIRST: &str = r##"<v:group id="G"><v:shape id="_x0000_s1025" style="width:5pt; mso-next-textbox: #second; height:6pt"><v:textbox/></v:shape></v:group>"##;
const V_NEXT: &str = r#"<v:shape id="second"><v:textbox/></v:shape>"#;

#[test]
fn each_copied_text_box_chain_has_one_new_id() {
    let f = file(FIRST, NEXT, false);
    let xml = main_document_xml(&check(
        &f,
        r#"[{"command":"add","parent":"/body","from":"/body/p[1]"},{"command":"add","parent":"/body","from":"/body/p[4]"}]"#,
    ));
    let ids = |key: &str| {
        xml.split(key)
            .skip(1)
            .map(|s| s.split('"').next().unwrap().parse::<u16>().unwrap())
            .collect::<Vec<_>>()
    };
    let starts = ids("wps:txbx id=\"");
    assert_eq!(starts, ids("wps:linkedTxbx id=\""));
    assert_eq!(
        starts
            .into_iter()
            .collect::<std::collections::HashSet<_>>()
            .len(),
        3
    );
}

#[test]
fn vml_next_textbox_uses_the_new_target_inside_a_group() {
    let xml = main_document_xml(&check(
        &file(V_FIRST, V_NEXT, false),
        r#"[{"command":"add","parent":"/body","from":"/body/p[1]"}]"#,
    ));
    let copy = xml.rsplit_once("mso-next-textbox: #").unwrap().1;
    let (id, tail) = copy.split_once(';').unwrap();
    assert_ne!(id, "second");
    assert!(tail.contains(&format!(r#"<v:shape id="{id}""#)), "{xml}");
    assert!(tail.contains(" height:6pt"));
}

#[test]
fn partial_chains_refuse_both_ends_without_a_partial_edit() {
    for (first, next) in [(FIRST, NEXT), (V_FIRST, V_NEXT)] {
        let f = file(first, next, true);
        for i in [1, 2] {
            let json = format!(r#"[{{"command":"add","parent":"/body","from":"/body/p[{i}]"}}]"#);
            let input = items(&json);
            let err = f.apply(&input[0]).unwrap_err();
            assert!(err.to_string().contains("linked text box"), "{err}");
            assert_eq!(
                f.batch(&input, BatchMode::Atomic).unwrap_err().item(),
                Some(0)
            );
            let c = f.batch(&input, BatchMode::BestEffort).unwrap();
            failed(&c.value()[0], 0, Code::UnsupportedCapability);
            assert_eq!(c.file().to_bytes().unwrap(), f.to_bytes().unwrap());
        }
    }
}

#[test]
fn copying_a_head_and_just_one_of_its_continuations_is_refused() {
    let first = format!("{FIRST}{NEXT}");
    let f = file(&first, &NEXT.replace("seq=\"1\"", "seq=\"2\""), true);
    let input = items(r#"[{"command":"add","parent":"/body","from":"/body/p[1]"}]"#);
    let error = f.apply(&input[0]).unwrap_err();
    assert!(error.to_string().contains("linked text box"), "{error}");
}

#[test]
fn vml_reverse_order_and_style_spelling_keep_the_target() {
    let first = V_FIRST.replace("mso-next-textbox: #second", "MSO-NEXT-TEXTBOX : '#second'");
    let f = file(V_NEXT, &first, false);
    let xml = main_document_xml(&check(
        &f,
        r#"[{"command":"add","parent":"/body","from":"/body/p[1]"}]"#,
    ));
    let name = xml.rsplit_once("<v:shape id=\"").unwrap();
    let id = name
        .0
        .rsplit_once("<v:shape id=\"")
        .unwrap()
        .1
        .split('"')
        .next()
        .unwrap();
    assert_ne!(id, "second");
    assert!(name.1.contains(&format!("#{id}")), "{xml}");
}
