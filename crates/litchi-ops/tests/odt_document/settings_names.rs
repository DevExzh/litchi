//! Check the XML independently of the settings reader, including expanded
//! attribute names that differ only in their choice of namespace prefix.
use super::{FO_NS, File, Props, open_bytes, property, settings_files};
use quick_xml::{NsReader, events::Event, name::ResolveResult};
use std::collections::HashSet;
use std::io::{Cursor, Read};

const STYLE: &str = "urn:oasis:names:tc:opendocument:xmlns:style:1.0";

fn check_names(xml: &[u8]) {
    let mut reader = NsReader::from_reader(xml);
    loop {
        match reader.read_event().unwrap() {
            Event::Start(tag) | Event::Empty(tag) => {
                let names = reader.resolver();
                let (ns, _) = names.resolve_element(tag.name());
                assert!(!matches!(ns, ResolveResult::Unknown(_)), "{tag:?}");
                let mut seen = HashSet::new();
                for a in tag.attributes().with_checks(false) {
                    let key = a.unwrap().key;
                    if key.as_namespace_binding().is_some() {
                        continue;
                    }
                    let (ns, local) = names.resolve_attribute(key);
                    let uri = match ns {
                        ResolveResult::Bound(ns) => Some(ns.0),
                        ResolveResult::Unbound => None,
                        ResolveResult::Unknown(_) => panic!("unbound {key:?} in {tag:?}"),
                    };
                    assert!(seen.insert((uri, local)), "duplicate {key:?} in {tag:?}");
                }
            },
            Event::Eof => return,
            _ => {},
        }
    }
}

fn edit(file: File, changes: &[(&str, &str)]) -> String {
    let saved = file
        .set("/", Props::from_wire(changes.iter().copied()))
        .unwrap();
    let bytes = saved.to_bytes().unwrap();
    let mut styles = Vec::new();
    if bytes.starts_with(b"PK") {
        let mut package = zip::ZipArchive::new(Cursor::new(&bytes)).unwrap();
        for i in 0..package.len() {
            let mut part = package.by_index(i).unwrap();
            if part.name().unwrap().ends_with(".xml") {
                let mut xml = Vec::new();
                part.read_to_end(&mut xml).unwrap();
                check_names(&xml);
                if part.name().unwrap() == "styles.xml" {
                    styles = xml;
                }
            }
        }
    } else {
        check_names(&bytes);
        styles = bytes.clone();
    }
    let reopened = open_bytes(bytes.clone()).unwrap();
    for &(key, value) in changes {
        assert_eq!(property(&reopened, key).as_deref(), Some(value), "{key}");
    }
    let same = reopened
        .set("/", Props::from_wire(changes.iter().copied()))
        .unwrap();
    assert_eq!(same.to_bytes().unwrap(), bytes);
    String::from_utf8(styles).unwrap()
}

#[test]
fn edit_locally_aliased_settings_in_place() {
    let parts = format!(
        r#"
<o:styles><s:default-style s:family="paragraph">
 <s:paragraph-properties xmlns:x="{FO_NS}" x:margin-top="6pt"/>
 <s:text-properties xmlns:x="{FO_NS}" x:font-size="12pt" xmlns:z="urn:other" z:font-size="keep" xmlns:y="{STYLE}" y:font-name="Old"/>
</s:default-style></o:styles>
<o:automatic-styles><s:page-layout s:name="P" xmlns:y="{STYLE}" y:page-usage="all">
 <s:page-layout-properties xmlns:x="{FO_NS}" x:margin="1cm" x:margin-top="3cm">
  <s:columns xmlns:r="{FO_NS}" r:column-count="3" r:column-gap="2cm">
   <s:column-sep y:style="none"/>
  </s:columns>
 </s:page-layout-properties>
</s:page-layout></o:automatic-styles>
<o:master-styles><s:master-page s:name="M" s:page-layout-name="P"/></o:master-styles>"#
    );
    for file in settings_files(&parts) {
        let xml = edit(
            file,
            &[
                ("docDefaults.fontSize", "14pt"),
                ("docDefaults.spaceBefore", "18pt"),
                ("docDefaults.font", "Arial"),
                ("mirrorMargins", "true"),
                ("marginTop", "2cm"),
                ("columns", "2"),
                ("columnSpace", "1cm"),
                ("columns.separator", "true"),
            ],
        );
        for expected in [
            "x:font-size=",
            "x:margin-top=",
            "y:page-usage=",
            "r:column-count=",
            "r:column-gap=",
            "y:style=",
            r#"z:font-size="keep""#,
        ] {
            assert!(xml.contains(expected), "{expected} in {xml}");
        }
        assert_eq!(xml.matches("x:margin-top=").count(), 2);
        assert!(!xml.contains("y:font-name="));
        assert!(!xml.contains("x:margin="));
    }
}

#[test]
fn new_layout_and_master_bind_their_own_prefixes() {
    let automatic = format!(r#"xmlns:s="{STYLE}" xmlns:f="{FO_NS}""#);
    let master = format!(r#"xmlns:m="{STYLE}""#);
    for (auto, masters) in [
        (automatic.as_str(), ""),
        (&automatic, master.as_str()),
        ("", &master),
        ("", ""),
    ] {
        let parts = format!(r#"<o:automatic-styles {auto}/><o:master-styles {masters}/>"#);
        let styles = format!(
            r#"<o:document-styles xmlns:o="urn:oasis:names:tc:opendocument:xmlns:office:1.0" o:version="1.3">{parts}</o:document-styles>"#
        );
        for file in [
            super::packaged_xml(&styles),
            crate::with_styles("", &parts, "<t:p/>"),
        ] {
            edit(
                file,
                &[
                    ("pageWidth", "20cm"),
                    ("mirrorMargins", "true"),
                    ("columns", "2"),
                ],
            );
        }
    }
}
