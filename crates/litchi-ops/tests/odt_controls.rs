//! Writer form definitions, drawing anchors and inline content controls.
#![cfg(feature = "odt")]

use litchi_core::FileFormat;
use litchi_ops::{
    BatchItem, BatchMode, Code, File, ItemResult, Props,
    batch::{Options, Unsupported},
    create, open_bytes,
};

const MODES: [BatchMode; 2] = [BatchMode::Atomic, BatchMode::BestEffort];
const TEXT: &str = "/body/p[1]/sdt[1]";
const CHECK: &str = "/body/p[1]/sdt[2]";
const MENU: &str = "/body/p[2]/sdt[1]";
const LIST: &str = "/formfield[1]";

fn sample(attr: &str, text: &str) -> File {
    open_bytes(format!(r#"<office:document office:mimetype="application/vnd.oasis.opendocument.text" office:version="1.3"
        xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0"
        xmlns:f="urn:oasis:names:tc:opendocument:xmlns:form:1.0" xmlns:d="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0"
        xmlns:c="urn:org:documentfoundation:names:experimental:office:xmlns:loext:1.0"><office:styles/><office:automatic-styles/>
        <office:body><office:text><office:forms><f:form f:name="Details">
        <f:listbox f:id="select" f:name="List" f:dropdown="true"><f:option f:label="Red" f:selected="true"/><f:option f:label="Green" f:current-selected="true"/></f:listbox>
        <f:text xml:id="box" f:name="Box" f:value="Reset"/>
        </f:form></office:forms><text:p>a<c:content-control c:plain-text="true" c:alias='old' c:tag="keep" {attr}>{text}</c:content-control>b<c:content-control c:checkbox="true" c:checked="true" c:checked-state="Y" c:unchecked-state="N">Y</c:content-control></text:p>
        <text:p><c:content-control c:dropdown="true"><c:list-item c:display-text="Red" c:value="r"/><c:list-item c:display-text="Green" c:value="g"/>Red</c:content-control></text:p>
        <text:p><d:control d:control="box"/><d:control d:control="select"/></text:p>
        </office:text></office:body></office:document>"#).into_bytes()).unwrap()
}

fn get(file: &File, path: &str, key: &str) -> String {
    let node = file.get(path).unwrap();
    if key == "text" {
        return node.view().text().unwrap().unwrap().into_owned();
    }
    node.view()
        .format()
        .unwrap()
        .find(|p| p.key() == key)
        .unwrap()
        .to_string()
}

fn change<'a>(path: &'a str, pairs: &[(&'a str, &'a str)]) -> BatchItem<'a> {
    let mut item = BatchItem::new(if pairs.is_empty() { "remove" } else { "set" });
    item.path = Some(path.into());
    if !pairs.is_empty() {
        item.props = Some(Props::from_wire(pairs.iter().copied()));
    }
    item
}

fn verify(file: &File, path: &str, pairs: &[(&str, &str)]) -> File {
    let old = file.to_bytes().unwrap();
    let direct = if pairs.is_empty() {
        file.remove(path).unwrap()
    } else {
        file.set(path, Props::from_wire(pairs.iter().copied()))
            .unwrap_or_else(|e| panic!("{path} {pairs:?} {e} {:?}", std::error::Error::source(&e)))
    };
    let bytes = direct.to_bytes().unwrap();
    assert!(old != bytes);
    for mode in MODES {
        let edited = file.batch([change(path, pairs)], mode).unwrap();
        assert!(edited.file().to_bytes().unwrap() == bytes);
        assert!(
            edited
                .patch()
                .inverse()
                .apply(edited.file())
                .unwrap()
                .to_bytes()
                .unwrap()
                == old
        );
    }
    let reopened = open_bytes(bytes.clone()).unwrap();
    if !pairs.is_empty() {
        assert!(
            reopened
                .set(path, Props::from_wire(pairs.iter().copied()))
                .unwrap()
                .to_bytes()
                .unwrap()
                == bytes
        );
    }
    reopened
}

#[test]
fn form_values_keep_the_reset_defaults_and_the_right_anchor() {
    let file = sample("", "First");
    assert_eq!(file.query("formfield").unwrap().count(), 2);
    assert_eq!(get(&file, "/formfield[@name=List]", "text"), "Green");
    let file = verify(&file, LIST, &[("result", "0")]);
    assert_eq!(get(&file, LIST, "text"), "Red");
    let file = verify(&file, "/formfield[2]", &[("value", "A & B")]);
    let file = verify(&file, LIST, &[]);
    assert_eq!(get(&file, LIST, "text"), "A & B");
    let xml = String::from_utf8(file.to_bytes().unwrap()).unwrap();
    assert!(xml.contains("f:value=\"Reset\""));
    assert!(xml.contains("d:control=\"box\""));
    assert!(!xml.contains("d:control=\"select\""));
}

#[test]
fn actual_writer_fields_do_not_depend_on_drawing_order() {
    let file =
        open_bytes(include_bytes!("../../../test-data/odfdo/tests/samples/forms.odt").as_slice())
            .unwrap();
    let edited = verify(&file, LIST, &[("text", "Revised")]);
    let edited = verify(&edited, "/formfield[2]", &[("checked", "false")]);
    assert_eq!(get(&edited, "/formfield[2]", "checked"), "false");
    let edited = verify(&edited, "/formfield[2]", &[]);
    let package =
        litchi_odf_common::core::OwnedPackage::from_bytes(edited.to_bytes().unwrap()).unwrap();
    let xml = String::from_utf8(package.get_file("content.xml").unwrap()).unwrap();
    assert!(xml.contains("draw:control=\"control2\"") && xml.contains("draw:control=\"control4\""));
    assert!(!xml.contains("control3"));
    assert_eq!(get(&edited, LIST, "text"), "Revised");
}

#[test]
fn inline_values_keep_the_list_and_displayed_checkbox_in_sync() {
    let file = sample("", "First");
    assert_eq!(file.query("sdt").unwrap().count(), 3);
    for pairs in [
        [("alias", "label"), ("text", "A &  B")],
        [("text", "A &  B"), ("alias", "label")],
    ] {
        let edited = verify(&file, TEXT, &pairs);
        assert_eq!(get(&edited, TEXT, "alias"), "label");
        assert_eq!(get(&edited, TEXT, "tag"), "keep");
        assert_eq!(get(&edited, TEXT, "text"), "A &  B");
    }
    let file = verify(&file, CHECK, &[("checked", "false")]);
    assert_eq!(get(&file, "/body/p[1]", "text"), "aFirstbN");
    let file = verify(&file, MENU, &[("text", "Green")]);
    assert_eq!(get(&file, MENU, "items"), "Red|r,Green|g");
    let file = verify(&file, TEXT, &[]);
    assert_eq!(get(&file, TEXT, "text"), "N");
    assert_eq!(get(&file, MENU, "text"), "Green");
    let dump = file.dump().unwrap();
    assert_eq!(
        dump.warnings()
            .iter()
            .filter(|e| e.to_string().contains("content controls"))
            .count(),
        1
    );
    for mode in MODES {
        create(FileFormat::Odt)
            .unwrap()
            .batch(dump.items(), mode)
            .unwrap();
    }
}

#[test]
fn each_assignment_sees_the_previous_item() {
    let file = sample("", "First");
    for (path, k, a, b) in [
        (TEXT, "text", "First", "next"),
        (TEXT, "alias", "old", "new"),
        (LIST, "name", "List", "New"),
        (CHECK, "checked", "true", "false"),
        (LIST, "result", "1", "0"),
        (MENU, "text", "Red", "Green"),
    ] {
        for mode in MODES {
            let edited = file
                .batch([change(path, &[(k, b)]), change(path, &[(k, a)])], mode)
                .unwrap_or_else(|e| panic!("{path} {k} {e} {:?}", std::error::Error::source(&e)));
            assert_eq!(get(edited.file(), path, k), a);
        }
    }
}

#[test]
fn warnings_name_only_the_unsupported_key() {
    let file = sample("c:lock=\"contentLocked\"", "stay");
    for (path, key, value, ok) in [
        (TEXT, "TeXt", "new", "alias"),
        (MENU, "ChEcKeD", "true", "alias"),
        (LIST, "CoLoR", "black", "name"),
    ] {
        for mode in MODES {
            let opts = Options::new().mode(mode).unsupported(Unsupported::Warn);
            let batch = file
                .batch_with([change(path, &[(key, value), (ok, "ok")])], &opts)
                .unwrap();
            let ItemResult::Applied(item) = &batch.value()[0] else {
                panic!("expected the label to change")
            };
            assert_eq!(item.warnings[0].property_wire(), Some(key));
            assert_eq!(get(batch.file(), path, ok), "ok");
            assert_eq!(get(batch.file(), TEXT, "text"), "stay");
        }
    }
    for (path, k, v) in [
        (CHECK, "checked", "nope"),
        (LIST, "result", "2"),
        (MENU, "text", "absent"),
    ] {
        assert_eq!(
            file.set(path, Props::from_wire([(k, v)]))
                .unwrap_err()
                .code(),
            Code::InvalidValue
        );
    }
    for keys in [
        [("value", "Red"), ("text", "Green")],
        [("text", "Green"), ("result", "0")],
        [("result", "0"), ("text", "Green")],
    ] {
        assert!(file.set(LIST, Props::from_wire(keys)).is_err());
    }
}

#[test]
fn whitespace_and_style_survive_and_inconsistent_symbols_are_repaired() {
    let file = sample(
        "",
        r#"<text:span text:style-name="Strong">First</text:span>"#,
    );
    let file = verify(&file, TEXT, &[("text", "A  B")]);
    let file = verify(&file, TEXT, &[("text", "C  D")]);
    let file = verify(&file, TEXT, &[("text", "Second")]);
    let file = verify(&file, "/formfield[2]", &[("text", "X\nY\tZ")]);
    assert_eq!(get(&file, "/formfield[2]", "text"), "X\nY\tZ");
    let xml = String::from_utf8(file.to_bytes().unwrap()).unwrap();
    assert!(xml.contains("X&#10;Y&#9;Z"));
    assert!(xml.contains(r#"<text:span text:style-name="Strong">Second</text:span>"#));
    let stale = open_bytes(
        xml.replace(">Y</c:content-control>", ">N</c:content-control>")
            .into_bytes(),
    )
    .unwrap();
    let repaired = verify(&stale, CHECK, &[("checked", "true")]);
    assert_eq!(get(&repaired, CHECK, "text"), "Y");
}

#[test]
fn a_form_name_must_still_resolve_after_the_edit() {
    let file = sample("", "First");
    let path = "/formfield[@name=Box]";
    for mode in MODES {
        let opts = Options::new().mode(mode).unsupported(Unsupported::Warn);
        let changed = file
            .batch_with([change(path, &[("NaMe", "List"), ("text", "New")])], &opts)
            .unwrap();
        let ItemResult::Applied(item) = &changed.value()[0] else {
            panic!("expected a text change")
        };
        assert_eq!(item.warnings[0].property_wire(), Some("NaMe"));
        assert_eq!(get(changed.file(), path, "text"), "New");
    }
}

#[test]
fn a_packaged_inline_control_keeps_surrounding_embedded_objects() {
    use soapberry_zip::office::{StreamingArchiveLimits, StreamingArchiveWriter};
    let mut archive = StreamingArchiveWriter::new(StreamingArchiveLimits::default());
    let mime = "application/vnd.oasis.opendocument.text";
    let parts =
        std::path::Path::new(env!("CARGO_MANIFEST_DIR")).join("../../test-data/odf/writer-objects");
    let manifest = std::fs::read_to_string(parts.join("manifest.xml"))
        .unwrap()
        .replace("{mime}", mime);
    archive.write_stored("mimetype", mime.as_bytes()).unwrap();
    archive
        .write_stored("META-INF/manifest.xml", manifest.as_bytes())
        .unwrap();
    for (path, source) in [
        ("content.xml", "content.xml"),
        ("Chart/content.xml", "chart.xml"),
        ("Book.xls", "../../ole/xls/SimpleWithColours.xls"),
    ] {
        archive
            .write_stored(path, &std::fs::read(parts.join(source)).unwrap())
            .unwrap();
    }
    let file = open_bytes(archive.finish_to_bytes().unwrap()).unwrap();
    assert_eq!(file.query("sdt").unwrap().count(), 1);
    assert_eq!(get(&file, MENU, "text"), "York");
    let changed = verify(&file, MENU, &[("text", "Sydney")]);
    assert_eq!(get(&changed, MENU, "text"), "Sydney");
    let removed = verify(&changed, MENU, &[]);
    assert_eq!(removed.query("sdt").unwrap().count(), 0);
    assert_eq!(removed.query("chart").unwrap().count(), 1);
    assert_eq!(removed.query("ole").unwrap().count(), 1);
}

#[test]
fn a_matching_prompt_becomes_a_value_without_normalizing_the_tag() {
    let file = sample("c:showing-place-holder='true'   c:id = '452' ", "First");
    let edited = verify(&file, TEXT, &[("text", "First")]);
    assert_eq!(get(&edited, TEXT, "placeholder"), "false");
    let xml = String::from_utf8(file.to_bytes().unwrap()).unwrap();
    let expected = xml.replace(
        "showing-place-holder='true'",
        "showing-place-holder='false'",
    );
    assert_eq!(
        String::from_utf8(edited.to_bytes().unwrap()).unwrap(),
        expected
    );
}

#[test]
fn empty_control_expansion_preserves_unrelated_attributes() {
    let original = sample("c:id = '452'   ", "First");
    let raw = String::from_utf8(original.to_bytes().unwrap()).unwrap();
    let empty = raw.replace(">First</c:content-control>", "/>");
    let src = open_bytes(empty.into_bytes()).unwrap();
    for pairs in [
        [("text", "X  Y"), ("alias", "Name")],
        [("alias", "Name"), ("text", "X  Y")],
    ] {
        let file = verify(&src, TEXT, &pairs);
        assert_eq!(get(&file, TEXT, "text"), "X  Y");
        assert_eq!(get(&file, TEXT, "alias"), "Name");
        assert!(
            String::from_utf8(file.to_bytes().unwrap())
                .unwrap()
                .contains("c:id = '452'   >")
        );
    }
}

#[test]
fn native_control_identity_requires_a_raw_path() {
    let file = sample("c:id='452'", "First");
    let path = "/body/p[1]/sdt[@sdtId=452]";
    assert_eq!(file.get(path).unwrap_err().code(), Code::InvalidPath);
    let query = litchi_ops::query::raw::query("sdt[@sdtId=452]").unwrap();
    assert_eq!(file.query(query).unwrap().count(), 1);
    let raw = litchi_ops::path::raw::path(path).unwrap();
    assert_eq!(
        file.get(raw).unwrap().view().text().unwrap().unwrap(),
        "First"
    );
}

#[test]
fn date_controls_keep_their_place_and_refusals_name_the_choices() {
    let file = sample("c:date='true' c:current-date='2026-01-02T00:00:00Z'", "Day");
    let xml = String::from_utf8(file.to_bytes().unwrap()).unwrap();
    let file = open_bytes(xml.replacen("c:plain-text=\"true\" ", "", 1).into_bytes()).unwrap();
    assert_eq!(get(&file, TEXT, "type"), "date");
    assert_eq!(get(&file, CHECK, "checked"), "true");
    assert_eq!(
        file.set(TEXT, Props::from_wire([("text", "Tomorrow")]))
            .unwrap_err()
            .code(),
        Code::UnsupportedProperty
    );
    let renamed = verify(&file, TEXT, &[("alias", "Due")]);
    let removed = verify(&renamed, TEXT, &[]);
    assert_eq!(get(&removed, "/body/p[1]", "text"), "abY");
    for (path, key, value) in [(MENU, "text", "Blue"), (LIST, "result", "7")] {
        let error = file
            .set(path, Props::from_wire([(key, value)]))
            .unwrap_err();
        let detail = std::error::Error::source(&error).unwrap().to_string();
        assert!(detail.contains("Red, Green"), "{detail}");
    }
}

#[test]
fn a_field_drawn_in_a_tracked_deletion_is_not_removed_alone() {
    let xml = String::from_utf8(sample("", "York").to_bytes().unwrap()).unwrap();
    let drawn = r#"<d:control d:control="box"/>"#;
    let without = xml.replacen(drawn, "", 1);
    let deleted = format!(
        "</office:forms><text:tracked-changes><text:changed-region text:id=\"c\"><text:deletion>\
         <office:change-info/><text:p>{drawn}</text:p></text:deletion></text:changed-region>\
         </text:tracked-changes>"
    );
    let tracked = without.replacen("</office:forms>", &deleted, 1);
    let file = open_bytes(tracked.into_bytes()).unwrap();
    assert_eq!(
        file.remove("/formfield[@name=Box]").unwrap_err().code(),
        Code::UnsupportedCapability
    );
    verify(&file, LIST, &[]);
    verify(
        &open_bytes(without.into_bytes()).unwrap(),
        "/formfield[@name=Box]",
        &[],
    );
}
