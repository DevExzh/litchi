//! PowerPoint resolves competing presentation themes against the first master.
#![cfg(feature = "pptx")]
use litchi_ops::{Key, OpenOptions, Props, SourceMode, open_bytes_with};
use std::io::{Cursor, Read, Write};

fn deck(link_master: bool, missing: Option<&str>) -> Vec<u8> {
    let source = include_bytes!("../../../test-data/ooxml/pptx/shape-soft-edges.pptx");
    let mut input = zip::ZipArchive::new(Cursor::new(source)).unwrap();
    let mut out = zip::ZipWriter::new(Cursor::new(Vec::new()));
    for i in 0..input.len() {
        let mut part = input.by_index(i).unwrap();
        let mut data = Vec::new();
        part.read_to_end(&mut data).unwrap();
        let replacement = match part.name().unwrap().as_ref() {
            "ppt/_rels/presentation.xml.rels" => {
                let mut original = String::from_utf8(data).unwrap();
                if let Some(id) = missing {
                    let start = original
                        .find(&format!(r#"<Relationship Id="{id}""#))
                        .unwrap();
                    let end = start + original[start..].find("/>").unwrap() + 2;
                    original.replace_range(start..end, "");
                }
                let other = r#"<Relationship Id="rId99" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="theme/theme2.xml"/>"#;
                original
                    .replacen("<Relationship Id", &format!("{other}<Relationship Id"), 1)
                    .into_bytes()
            },
            "ppt/theme/theme2.xml" => String::from_utf8(data)
                .unwrap()
                .replace("4472c4", "112233")
                .into_bytes(),
            "ppt/slideMasters/_rels/slideMaster1.xml.rels" if !link_master => {
                String::from_utf8(data)
                    .unwrap()
                    .replace("theme1.xml", "theme3.xml")
                    .into_bytes()
            },
            _ => data,
        };
        out.start_file(
            part.name().unwrap(),
            zip::write::SimpleFileOptions::default(),
        )
        .unwrap();
        out.write_all(&replacement).unwrap();
    }
    out.finish().unwrap().into_inner()
}

#[test]
fn master_match_before_file_order_on_reads_and_edits() {
    let key = "theme.color.accent1";
    for (link_master, missing, color, selected) in [
        (true, None, "#4472C4", 1),
        (false, None, "#112233", 2),
        (true, Some("rId3"), "#4472C4", 1),
    ] {
        let bytes = deck(link_master, missing);
        for mode in [SourceMode::Auto, SourceMode::Eager] {
            for _ in 0..8 {
                let file =
                    open_bytes_with(bytes.clone(), &OpenOptions::new().source_mode(mode)).unwrap();
                let value = file
                    .get("/")
                    .unwrap()
                    .view()
                    .format()
                    .unwrap()
                    .find(|p| p.key() == key)
                    .unwrap()
                    .value()
                    .to_string();
                assert_eq!(value, color, "{mode:?} master match {link_master}");
                let set = |v: &str| {
                    file.set("/", Props::new().with(Key::wire(key), v))
                        .unwrap()
                        .to_bytes()
                        .unwrap()
                };
                assert!(set(color) == bytes);
                let edited = set("#AABBCC");
                let reopened =
                    open_bytes_with(edited.clone(), &OpenOptions::new().source_mode(mode)).unwrap();
                let theme = reopened.get("/theme").unwrap();
                let accent = theme
                    .view()
                    .format()
                    .unwrap()
                    .find(|p| p.key() == "accent1")
                    .unwrap();
                assert_eq!(accent.value().to_string(), "#AABBCC", "{mode:?}");
                let mut archive = zip::ZipArchive::new(Cursor::new(edited)).unwrap();
                for n in [1, 2] {
                    let mut xml = String::new();
                    archive
                        .by_name(&format!("ppt/theme/theme{n}.xml"))
                        .unwrap()
                        .read_to_string(&mut xml)
                        .unwrap();
                    assert_eq!(xml.to_ascii_uppercase().contains("AABBCC"), n == selected);
                }
            }
        }
    }
}

#[test]
fn added_master_reuses_the_selected_presentation_theme() {
    let source = litchi_pptx::Package::from_reader(deck(false, None).as_slice()).unwrap();
    let mut edit = source.edit().unwrap();
    let master = edit.add_slide_master().unwrap();
    let commit = edit.commit().unwrap();
    let opc = commit.package().opc().unwrap();
    let part = opc.get_part(&master.part_name).unwrap();
    assert_eq!(
        part.rels().get("rId1").unwrap().target_ref(),
        "../theme/theme2.xml"
    );
}

#[test]
fn broken_first_master_refuses_ambiguous_theme_edits_by_name() {
    let bytes = deck(true, Some("rId2"));
    for mode in [SourceMode::Auto, SourceMode::Eager] {
        let file = open_bytes_with(bytes.clone(), &OpenOptions::new().source_mode(mode)).unwrap();
        for (path, key) in [("/theme", "accent1"), ("/", "theme.color.accent1")] {
            let err = file
                .set(path, Props::new().with(Key::wire(key), "#AABBCC"))
                .unwrap_err();
            assert_eq!(
                err.code(),
                litchi_ops::Code::UnsupportedProperty,
                "{mode:?} {err}"
            );
            assert_eq!(err.property_wire(), Some(key));
            assert!(file.to_bytes().unwrap() == bytes);
        }
    }
}

#[test]
fn authoring_reads_the_same_presentation_color_without_recoloring_the_master() {
    let source = litchi_pptx::Package::from_reader(deck(false, None).as_slice()).unwrap();
    let model = litchi_pptx::authoring::read(&source).unwrap();
    assert_eq!(
        model.theme.colors.accent[0],
        litchi_core::RGBColor::new(0x11, 0x22, 0x33)
    );
    assert_ne!(
        model.theme.colors.accent[0],
        model.masters[0].theme.colors.accent[0]
    );
}
