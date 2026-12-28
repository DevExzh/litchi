//! Image resources and editable frames in both presentation representations.
use super::{FIRST, FLAT, check, presentations, xml};
use litchi_ops::{Key, NewNode, props};

const PATH: &str = "/slide[1]/picture[1]";
pub(super) const PNG: &str = "data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAQAAAADCAIAAAA7ljmRAAAAFElEQVR4nGN8pyTIAANMDEgAhQMAKz4BJ0yd+LAAAAAASUVORK5CYII=";
const GIF: &str =
    "data:image/gif;base64,R0lGODdhBAADAIEAAO4iEQAAAAAAAAAAACwAAAAABAADAAAICAABCBxIUGBAADs=";

fn picture(src: &str) -> NewNode<'_> {
    NewNode::wire("picture").prop(Key::wire("src"), src)
}

#[test]
fn add_embeds_once_and_preserves_accessibility() {
    for file in presentations(FLAT) {
        let edit = file
            .edit(|tx| {
                tx.add(
                    FIRST,
                    picture(PNG)
                        .prop(Key::wire("x"), "1cm")
                        .prop(Key::wire("y"), "2cm")
                        .prop(Key::wire("width"), "3cm")
                        .prop(Key::wire("height"), "4cm")
                        .prop(Key::wire("alt"), "Red & blue")
                        .prop(Key::wire("name"), "A < B"),
                )?;
                tx.set(PATH, props! {Key::wire("alt") => "Red & blue"})?;
                tx.add(FIRST, picture(PNG))?;
                tx.add(FIRST, picture(GIF))?;
                Ok(())
            })
            .unwrap();
        let next = edit.file();
        assert_eq!(
            file.to_bytes().unwrap(),
            edit.patch()
                .inverse()
                .apply(next)
                .unwrap()
                .to_bytes()
                .unwrap()
        );
        let bytes = next.to_bytes().unwrap();
        let content = xml(next);
        assert!(content.contains("<svg:desc>Red &amp; blue</svg:desc>"));
        if bytes.starts_with(b"PK") {
            let zip = litchi_odf_common::core::package::Package::new(&bytes).unwrap();
            let manifest = zip.manifest();
            assert_eq!(
                manifest.get_media_type("Pictures/image1.png"),
                Some("image/png")
            );
            assert_eq!(
                manifest.get_media_type("Pictures/image1.gif"),
                Some("image/gif")
            );
            assert_eq!(
                zip.files()
                    .unwrap()
                    .iter()
                    .filter(|s| s.starts_with("Pictures/"))
                    .count(),
                2
            );
            assert_eq!(content.matches("Pictures/image1.png").count(), 2);
        } else {
            assert_eq!(content.matches("<office:binary-data>").count(), 3);
            assert_eq!(content.matches(PNG.split_once(',').unwrap().1).count(), 2);
            assert!(!content.contains("Pictures/"));
        }
        let reopened = litchi_ops::open_bytes(bytes).unwrap();
        for (key, expected) in [
            ("alt", "Red & blue"),
            ("name", "A < B"),
            ("x", "1cm"),
            ("y", "2cm"),
            ("width", "3cm"),
            ("height", "4cm"),
        ] {
            check(&reopened, PATH, key, expected);
        }
    }
}

#[test]
fn bad_picture_never_stages_a_frame_or_a_member() {
    for file in presentations(FLAT) {
        let before = file.to_bytes().unwrap();
        for source in [
            "data:;base64,AAAA",
            "data:;base64,/9j/AA==",
            "data:;base64,R0lGODlhOw==",
            &PNG[..PNG.len() - 4],
            &PNG.replace("GN8", "AXX0"),
        ] {
            assert!(file.add(FIRST, picture(source)).is_err(), "{source}");
        }
        assert!(
            file.add(FIRST, picture(PNG).prop(Key::wire("width"), "0cm"))
                .is_err()
        );
        assert!(
            file.add(FIRST, picture(PNG).prop(Key::wire("src"), GIF))
                .is_err()
        );
        assert_eq!(before, file.to_bytes().unwrap());
    }
}

#[test]
fn crop_edges_are_source_lengths_and_update_independently() {
    for file in presentations(FLAT) {
        let first = file
            .add(
                FIRST,
                picture(concat!(
                    env!("CARGO_MANIFEST_DIR"),
                    "/../../test-data/images/jpg/abstract1.jpg"
                ))
                .prop(Key::wire("crop"), "1cm,2cm,3cm,4cm"),
            )
            .unwrap()
            .file;
        assert!(xml(&first).contains("rect(2cm,3cm,4cm,1cm)"));
        check(&first, PATH, "cropLeft", "1cm");
        for reverse in [false, true] {
            let edited = if reverse {
                first.set(
                    PATH,
                    props! {Key::wire("crop.top")=>"5mm",Key::wire("cropLeft")=>"1cm"},
                )
            } else {
                first.set(
                    PATH,
                    props! {Key::wire("cropLeft")=>"1cm",Key::wire("crop.top")=>"5mm"},
                )
            }
            .unwrap();
            check(&edited, PATH, "crop", "1cm,0.5cm,3cm,4cm");
            let same = edited
                .set(PATH, props! {Key::wire("cropTop")=>"5mm"})
                .unwrap();
            assert_eq!(edited.to_bytes().unwrap(), same.to_bytes().unwrap());
            let (first_key, second_key) = if reverse {
                ("crop", "crop.top")
            } else {
                ("crop.top", "crop")
            };
            let error = first
                .set(
                    PATH,
                    props! {Key::wire(first_key)=>"1cm",Key::wire(second_key)=>"2cm"},
                )
                .unwrap_err();
            assert_eq!(error.code(), litchi_ops::Code::UnsupportedProperty);
            assert_eq!(error.property_wire(), Some(second_key));
        }
        assert!(
            first
                .set(
                    PATH,
                    props! {Key::wire("cropBottom")=>"1cm",Key::wire("crop.bottom")=>"2cm"}
                )
                .is_err()
        );
    }
}

#[test]
fn inserting_media_preserves_manifest_extensions_and_indentation() {
    use litchi_odf_common::core::package::Package;
    use std::io::{Cursor, Write};
    let [file, _] = presentations(FLAT);
    let bytes = file.to_bytes().unwrap();
    let source = Package::new(&bytes).unwrap();
    let mut writer = zip::ZipWriter::new(Cursor::new(Vec::new()));
    let options =
        zip::write::SimpleFileOptions::default().compression_method(zip::CompressionMethod::Stored);
    let marker = "\n  <!--foreign entry-->\n  ";
    let manifest = "META-INF/manifest.xml";
    let mut files = source.files().unwrap();
    files.sort_by_key(|path| path != "mimetype");
    for path in files {
        let mut data = source.get_file(&path).unwrap();
        if path == manifest {
            let xml = String::from_utf8(data).unwrap();
            data =
                format!("\u{feff}{}", xml.replacen("><", &format!(">{marker}<"), 1)).into_bytes();
        }
        writer.start_file(path, options).unwrap();
        writer.write_all(&data).unwrap();
    }
    let file = litchi_ops::open_bytes(writer.finish().unwrap().into_inner()).unwrap();
    let added = file
        .add(FIRST, picture(PNG))
        .unwrap()
        .file
        .to_bytes()
        .unwrap();
    let archive = Package::new(&added).unwrap();
    let updated = String::from_utf8(archive.get_file(manifest).unwrap()).unwrap();
    assert!(updated.contains(marker));
    assert_eq!(
        archive.manifest().get_media_type("Pictures/image1.png"),
        Some("image/png")
    );
}

#[test]
fn new_frame_binds_its_geometry_in_minimal_slides() {
    let source = FLAT.replace(
        r#"xmlns:svg="urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0""#,
        "",
    );
    for file in presentations(&source) {
        let added = file
            .add(FIRST, picture(PNG).prop(Key::wire("alt"), "Logo"))
            .unwrap()
            .file;
        check(&added, PATH, "alt", "Logo");
        check(&added, PATH, "width", "3pt");
        check(&added, PATH, "height", "2.25pt");
        let moved = added.set(PATH, props! {Key::wire("x")=>"2cm"}).unwrap();
        check(&moved, PATH, "x", "2cm");
    }
}

#[test]
fn complete_images_may_have_trailers_and_large_dimensions() {
    use base64::{Engine as _, engine::general_purpose::STANDARD};
    let mut jpeg = include_bytes!("../../../../test-data/images/jpg/abstract1.jpg").to_vec();
    // At 256 by 192 dpi, this 1024 by 768 JFIF picture is four inches square.
    jpeg[13..18].copy_from_slice(&[1, 1, 0, 0, 192]);
    let png = STANDARD.decode(PNG.split_once(',').unwrap().1).unwrap();
    let mut gif = STANDARD.decode(GIF.split_once(',').unwrap().1).unwrap();
    // A small image on a wide logical screen.
    gif[6..8].copy_from_slice(&9000_u16.to_le_bytes());
    for (mime, bytes) in [("jpg", jpeg.as_slice()), ("png", &png), ("gif", &gif)] {
        let mut with_trailer = bytes.to_vec();
        with_trailer.extend_from_slice(b"\0metadata\n");
        let src = format!(
            "data:image/{mime};base64,{}",
            STANDARD.encode(&with_trailer)
        );
        for file in presentations(FLAT) {
            let result = file.add(FIRST, picture(&src)).unwrap().file;
            let content = xml(&result);
            if mime == "jpg" {
                check(&result, PATH, "width", "10.16cm");
                check(&result, PATH, "height", "10.16cm");
                assert!(result.set(PATH, props! {Key::wire("crop")=>"2in"}).is_err());
            }
            if content.contains("binary-data") {
                assert!(content.contains(&STANDARD.encode(&with_trailer)));
            } else {
                let output = result.to_bytes().unwrap();
                let zip = litchi_odf_common::core::package::Package::new(&output).unwrap();
                assert_eq!(
                    zip.get_file(&format!("Pictures/image1.{mime}")).unwrap(),
                    with_trailer
                );
            }
        }
    }
    gif[6..10].fill(255);
    let source = format!("data:image/gif;base64,{}", STANDARD.encode(gif));
    for file in presentations(FLAT) {
        let error = file.add(FIRST, picture(&source)).unwrap_err();
        assert_eq!(error.code(), litchi_ops::Code::LimitExceeded);
        assert_eq!(error.property_wire(), Some("src"));
    }
}

#[test]
fn an_oversized_inline_image_names_its_source() {
    let file = litchi_ops::open_bytes(FLAT.as_bytes().to_vec()).unwrap();
    // One complete PNG with a trailer larger than the XML text token budget.
    let mut src = PNG.trim_end_matches('=').to_owned();
    src.push_str(&"A".repeat(4 * 1024 * 1024));
    src.push('=');
    let error = file
        .add(
            FIRST,
            NewNode::wire("picture").prop(Key::wire("SrC"), src.as_str()),
        )
        .unwrap_err();
    assert_eq!(error.code(), litchi_ops::Code::LimitExceeded);
    assert_eq!(error.property_wire(), Some("SrC"));
}

#[test]
fn crop_must_leave_source_pixels_even_in_a_resized_frame() {
    for file in presentations(FLAT) {
        let source = picture(PNG).prop(Key::wire("width"), "8cm");
        let mut pic = file.add(FIRST, source.clone()).unwrap().file;
        check(&pic, PATH, "height", "6cm");
        for (key, bad) in [
            ("CrOp", "1.5pt"),
            ("crop.Top", "2.25pt"),
            ("cropRight", "3pt"),
        ] {
            let error = file
                .add(FIRST, source.clone().prop(Key::wire(key), bad))
                .unwrap_err();
            assert_eq!(error.code(), litchi_ops::Code::InvalidValue);
            assert_eq!(error.property_wire(), Some(key));
            let error = pic.set(PATH, props! {Key::wire(key)=>bad}).unwrap_err();
            assert_eq!(error.code(), litchi_ops::Code::InvalidValue);
            assert_eq!(error.property_wire(), Some(key));
        }
        pic = pic
            .set(PATH, props! {Key::wire("crop.left")=>"1pt"})
            .unwrap();
        assert!(
            pic.set(PATH, props! {Key::wire("cropRight")=>"2pt"})
                .is_err()
        );
        for reverse in [true, false] {
            let changed = if reverse {
                pic.set(
                    PATH,
                    props! {Key::wire("cropLeft")=>"-1pt",Key::wire("cropRight")=>"3pt"},
                )
            } else {
                pic.set(
                    PATH,
                    props! {Key::wire("cropRight")=>"3pt",Key::wire("cropLeft")=>"-1pt"},
                )
            }
            .unwrap();
            check(&changed, PATH, "crop", "-1pt,0cm,3pt,0cm");
            let same = changed
                .set(PATH, props! {Key::wire("crop")=>"-1pt,0cm,3pt,0cm"})
                .unwrap();
            assert_eq!(same.to_bytes().unwrap(), changed.to_bytes().unwrap());
        }
    }
}

#[test]
fn crop_checks_the_header_in_a_large_deflated_member() {
    use litchi_odf_common::core::package::Package;
    use std::io::{Cursor, Write};
    let [file, _] = presentations(FLAT);
    let added = file.add(FIRST, picture(PNG)).unwrap().file;
    let bytes = added.to_bytes().unwrap();
    let source = Package::new(&bytes).unwrap();
    let mut writer = zip::ZipWriter::new(Cursor::new(Vec::new()));
    let mut paths = source.files().unwrap();
    paths.sort_by_key(|name| name != "mimetype");
    for path in paths {
        let mut data = source.get_file(&path).unwrap();
        let method = if path == "Pictures/image1.png" {
            data.resize(128 * 1024, 0);
            zip::CompressionMethod::Deflated
        } else {
            zip::CompressionMethod::Stored
        };
        writer
            .start_file(
                path,
                zip::write::SimpleFileOptions::default().compression_method(method),
            )
            .unwrap();
        writer.write_all(&data).unwrap();
    }
    let file = litchi_ops::open_bytes(writer.finish().unwrap().into_inner()).unwrap();
    let error = file
        .set(PATH, props! {Key::wire("cropLeft")=>"3pt"})
        .unwrap_err();
    assert_eq!(error.code(), litchi_ops::Code::InvalidValue);
    assert_eq!(error.property_wire(), Some("cropLeft"));
}

#[test]
fn alternative_text_is_independent_of_the_picture_title() {
    let original = r#"<d:frame><d:image xlink:href="Pictures/test.png"/><svg:title>Caption</svg:title><svg:desc xml:lang="en">Summary</svg:desc></d:frame>"#;
    for file in presentations(&FLAT.replace("<p:notes>", &format!("{original}<p:notes>"))) {
        check(&file, PATH, "alt", "Summary");
        let edited = file
            .set(PATH, props! {Key::wire("alt")=>"Revised"})
            .unwrap();
        assert!(xml(&edited).contains(
            r#"<svg:title>Caption</svg:title><svg:desc xml:lang="en">Revised</svg:desc>"#
        ));
        let same = edited
            .set(PATH, props! {Key::wire("alt")=>"Revised"})
            .unwrap();
        assert_eq!(same.to_bytes().unwrap(), edited.to_bytes().unwrap());
    }
}

#[test]
fn dump_reports_omitted_text_styles_and_fills_once_per_slide() {
    let mut file = litchi_ops::create(litchi_core::FileFormat::Odp).unwrap();
    for _ in 0..2 {
        file = file
            .add(
                FIRST,
                NewNode::wire("shape")
                    .prop(Key::wire("text"), "abc")
                    .prop(Key::wire("width"), "8cm")
                    .prop(Key::wire("height"), "3cm")
                    .prop(Key::wire("fill"), "123456")
                    .prop(Key::wire("italic"), true),
            )
            .unwrap()
            .file;
    }
    let dump = file.dump().unwrap();
    assert_eq!(dump.warnings().len(), 1);
    for kind in [
        "text formatting",
        "fills",
        "other unsupported content",
        "on /slide[1]",
    ] {
        assert_eq!(
            dump.warnings()
                .iter()
                .filter(|e| e.to_string().contains(kind))
                .count(),
            1
        );
    }
}

#[test]
fn skipped_frames_still_warn_about_their_fills() {
    let source = FLAT
        .replace("</office:automatic-styles>",r##"<style:style style:name="G" style:family="graphic"><style:graphic-properties d:fill="solid" d:fill-color="#123456"/></style:style></office:automatic-styles>"##)
        .replace(r#"<d:frame p:class="title">"#, r#"<d:frame d:style-name="G">"#);
    for file in presentations(&source) {
        let dump = file.dump().unwrap();
        let fills: Vec<_> = dump
            .warnings()
            .iter()
            .map(ToString::to_string)
            .filter(|s| s.contains("fills"))
            .collect();
        assert_eq!(fills.len(), 1);
        assert!(fills[0].ends_with("on /slide[1]"));
    }
}
