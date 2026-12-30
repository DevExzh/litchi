//! Match the payload of the addressed node, including when another object has the same name.
#![cfg(feature = "docx")]

use litchi_core::FileFormat;
use litchi_ops::{Code, Key, NewNode, Overwrite};
use std::{fs, path::Path};

#[test]
fn packages_restore_unicode_names_and_never_clobber_a_match() {
    let dir = tempfile::tempdir().unwrap();
    let source = dir.path().join("résumé.txt");
    let mut file = litchi_ops::create(FileFormat::Docx).unwrap();
    for text in ["one", "two"] {
        fs::write(&source, text).unwrap();
        file = file
            .add(
                "/body",
                NewNode::wire("ole").prop(Key::wire("src"), source.to_str().unwrap()),
            )
            .unwrap()
            .into_file();
    }
    let out = dir.path().join("files");
    let files = file.extract("ole", &out, Overwrite::Refuse).unwrap();
    assert_eq!(files.saved.len(), 2);
    assert_eq!(files.saved[0].path, out.join("résumé.txt"));
    assert_eq!(fs::read(&files.saved[0].path).unwrap(), b"one");
    assert_eq!(fs::read(&files.saved[1].path).unwrap(), b"two");
    let path = file
        .query("ole[2]")
        .unwrap()
        .next()
        .unwrap()
        .unwrap()
        .path()
        .to_string();
    assert_eq!(
        file.extract(&path, &files.saved[0].path, Overwrite::Refuse)
            .unwrap_err()
            .code(),
        Code::FileExists
    );
    assert_eq!(fs::read(&files.saved[0].path).unwrap(), b"one");
    file.extract(&path, &files.saved[0].path, Overwrite::Replace)
        .unwrap();
    assert_eq!(fs::read(&files.saved[0].path).unwrap(), b"two");
    assert_eq!(
        file.extract("ole", &out, Overwrite::Replace).unwrap(),
        files
    );
    assert_eq!(fs::read(&files.saved[0].path).unwrap(), b"one");
}

#[test]
fn extracting_a_book_keeps_its_bytes_and_the_input() {
    let dir = tempfile::tempdir().unwrap();
    let source = dir.path().join("source.docx");
    let original =
        include_bytes!("../../../test-data/poi/test-data/document/EmbeddedDocument.docx");
    fs::write(&source, original).unwrap();
    let file = litchi_ops::open(&source).unwrap();
    let path = "/body/p[3]/ole[1]";
    assert!(file.extract(path, &source, Overwrite::Replace).is_err());
    assert!(
        file.extract("/body", dir.path(), Overwrite::Refuse)
            .is_err()
    );
    let output = file.extract("ole", dir.path(), Overwrite::Refuse).unwrap();
    assert_eq!(fs::read(&source).unwrap(), original);
    let mut package = zip::ZipArchive::new(std::io::Cursor::new(original)).unwrap();
    let mut expected = Vec::new();
    std::io::Read::read_to_end(
        &mut package
            .by_name("word/embeddings/Microsoft_Office_Excel_97-2003_Worksheet1.xls")
            .unwrap(),
        &mut expected,
    )
    .unwrap();
    assert_eq!(fs::read(&output.saved[0].path).unwrap(), expected);
}

#[test]
fn pictures_use_the_same_node_on_disk_and_in_memory() {
    let root = Path::new(env!("CARGO_MANIFEST_DIR")).join("../../test-data");
    for fixture in [
        "microsoft-office/word/word-visual-objects.docx",
        #[cfg(feature = "doc")]
        "ole/doc/PngPicture.doc",
        #[cfg(feature = "pptx")]
        "microsoft-office/powerpoint/powerpoint-visual-objects.pptx",
        #[cfg(feature = "ppt")]
        "microsoft-office/powerpoint/powerpoint-visual-objects.ppt",
        #[cfg(feature = "xls")]
        "microsoft-office/excel/excel-conditional-drawings.xls",
        #[cfg(feature = "xlsb")]
        "microsoft-office/excel/excel-conditional-drawings.xlsb",
        #[cfg(feature = "xlsx")]
        "microsoft-office/excel/excel-conditional-drawings.xlsx",
        #[cfg(feature = "rtf")]
        "microsoft-office/word/word-visual-objects.rtf",
        #[cfg(feature = "odt")]
        "odf/corpus/writer-images-frames.odt",
        #[cfg(feature = "odp")]
        "odf/odp/text-in-image.odp",
    ] {
        let dir = tempfile::tempdir().unwrap();
        let source = root.join(fixture);
        let file = litchi_ops::open(&source).unwrap();
        let path = file
            .query("picture")
            .unwrap()
            .next()
            .unwrap()
            .unwrap()
            .path()
            .to_string();
        let output = file
            .extract("picture[1]", dir.path(), Overwrite::Refuse)
            .unwrap();
        assert_eq!(output.saved.len(), 1, "{fixture}");
        let bytes = fs::read(&output.saved[0].path).unwrap();
        assert!(!bytes.is_empty(), "{fixture}");
        let other = dir.path().join("copy");
        litchi_ops::open_bytes(fs::read(source).unwrap())
            .unwrap()
            .extract(&path, &other, Overwrite::Refuse)
            .unwrap();
        assert!(bytes == fs::read(other).unwrap(), "{fixture}");
    }
}

#[cfg(feature = "ods")]
#[test]
fn sheet_picture_is_the_original_file() {
    let image =
        Path::new(env!("CARGO_MANIFEST_DIR")).join("../../test-data/equations/x-squared.png");
    let file = litchi_ops::open("../../test-data/odf/corpus/calc-cell-styles.ods")
        .unwrap()
        .add(
            "/sheet[1]",
            NewNode::wire("picture").prop(Key::wire("src"), image.to_str().unwrap()),
        )
        .unwrap()
        .into_file();
    let dir = tempfile::tempdir().unwrap();
    let result = file
        .extract("picture", dir.path(), Overwrite::Refuse)
        .unwrap();
    assert_eq!(
        fs::read(&result.saved[0].path).unwrap(),
        fs::read(image).unwrap()
    );
}

#[cfg(feature = "odp")]
#[test]
fn the_preview_does_not_replace_an_object() {
    let file = litchi_ops::open(
        "../../test-data/odf/native-resave/libreoffice-resaved/tdf169979-litchi.odp",
    )
    .unwrap();
    let dir = tempfile::tempdir().unwrap();
    let result = file
        .extract("/slide[2]/ole[1]", dir.path(), Overwrite::Refuse)
        .unwrap();
    assert!(
        fs::read(&result.saved[0].path)
            .unwrap()
            .starts_with(litchi_core::detection::utils::OLE2_SIGNATURE)
    );
    assert!(
        file.extract("/slide[1]/ole[1]", dir.path(), Overwrite::Refuse)
            .is_err()
    );
}

#[cfg(feature = "ppt")]
#[test]
fn a_legacy_slide_contains_a_native_workbook() {
    let file = litchi_ops::open("../../test-data/poi/test-data/slideshow/testPPT_oleWorkbook.ppt")
        .unwrap();
    let dir = tempfile::tempdir().unwrap();
    let result = file.extract("ole", dir.path(), Overwrite::Refuse).unwrap();
    assert_eq!(result.saved[0].path.extension().unwrap(), "xlsx");
    assert!(fs::read(&result.saved[0].path).unwrap().starts_with(b"PK"));
}

#[cfg(feature = "xlsx")]
#[test]
fn sheet_objects_keep_the_file_inside_each_package() {
    for (book, name, signature) in [
        ("WithEmbeded.xlsx", "c.xls.zip", b"PK".as_slice()),
        (
            "bug64512_embed.xlsx",
            "Apache_POI_project_logo_(2018).pdf",
            b"%PDF",
        ),
    ] {
        let file =
            litchi_ops::open(format!("../../test-data/poi/test-data/spreadsheet/{book}")).unwrap();
        let out = tempfile::tempdir().unwrap();
        let paths = file.extract("ole", out.path(), Overwrite::Refuse).unwrap();
        assert_eq!(paths.saved.len(), 2);
        let first = out.path().join(name);
        assert!(paths.saved.iter().any(|entry| entry.path == first));
        assert!(fs::read(first).unwrap().starts_with(signature));
        assert_ne!(paths.saved[0].path, paths.saved[1].path);
    }
}

#[cfg(feature = "xls")]
#[test]
fn excel_object_preview_uses_the_stored_blip() {
    let dir = tempfile::tempdir().unwrap();
    let book =
        litchi_ops::open("../../test-data/microsoft-office/excel/excel-links-objects.xls").unwrap();
    let path = dir.path().join("preview.emf");
    book.extract("/sheet[1]/picture[1]", &path, Overwrite::Refuse)
        .unwrap();
    let data = fs::read(path).unwrap();
    assert_eq!(data.len(), 69_384);
    assert_eq!(&data[48..52], &69_384u32.to_le_bytes());
    assert_eq!(&data[40..44], b" EMF");
}

#[cfg(feature = "rtf")]
#[test]
fn packed_bitmap_gets_a_bmp_header() {
    let rtf = br"{\rtf1\ansi a{\pict\dibitmap0\picw1\pich1\picwgoal100\pichgoal100 28000000010000000100000001001800000000000400000000000000000000000000000000000000ff000000}\par}";
    let doc = litchi_ops::open_bytes(rtf.to_vec()).unwrap();
    let dir = tempfile::tempdir().unwrap();
    doc.extract("picture", dir.path(), Overwrite::Refuse)
        .unwrap();
    let file = fs::read_dir(dir.path())
        .unwrap()
        .next()
        .unwrap()
        .unwrap()
        .path();
    assert_eq!(file.extension().unwrap(), "bmp");
    let bytes = fs::read(file).unwrap();
    assert_eq!(&bytes[..14], b"BM\x3a\0\0\0\0\0\0\0\x36\0\0\0");
    assert_eq!(&bytes[54..], &[255, 0, 0, 0]);
}

#[cfg(feature = "ods")]
#[test]
fn flat_sheet_inline_images_belong_to_their_frames() {
    let xml = include_str!(
        "../../../test-data/libreoffice-core/chart2/qa/extras/data/fods/stacked-column-chart.fods"
    );
    let (prefix, rest) = xml.split_once("<draw:image>").unwrap();
    let (image, end) = rest.split_once("</draw:image>").unwrap();
    let (open, _) = image.split_once("<office:binary-data>").unwrap();
    let xml = format!(
        "{prefix}<draw:image>{open}<office:binary-data> iVBORw0K\nGgo= </office:binary-data></draw:image>{end}"
    );
    let file = litchi_ops::open_bytes(xml.into_bytes()).unwrap();
    let dir = tempfile::tempdir().unwrap();
    let path = dir.path().join("image.png");
    file.extract("/sheet[1]/picture[1]", &path, Overwrite::Refuse)
        .unwrap();
    assert_eq!(fs::read(path).unwrap(), b"\x89PNG\r\n\x1a\n");
}

#[test]
fn svg_relationship_is_preferred_to_the_preview() {
    let svg = Path::new(env!("CARGO_MANIFEST_DIR"))
        .join("../../test-data/microsoft-office/assets/svg-blue-yellow-007.svg");
    let doc = litchi_ops::create(FileFormat::Docx)
        .unwrap()
        .add(
            "/body",
            NewNode::wire("p").prop(Key::wire("text"), "drawing"),
        )
        .unwrap()
        .into_file()
        .add(
            "/body/p[1]",
            NewNode::wire("picture")
                .prop(Key::wire("src"), svg.to_str().unwrap())
                .prop(Key::wire("width"), "3cm")
                .prop(Key::wire("height"), "3cm"),
        )
        .unwrap()
        .into_file();
    let dir = tempfile::tempdir().unwrap();
    let out = dir.path().join("drawing.svg");
    doc.extract("/body/p[1]/picture[1]", &out, Overwrite::Refuse)
        .unwrap();
    assert_eq!(fs::read(out).unwrap(), fs::read(svg).unwrap());
}

#[cfg(feature = "pptx")]
#[test]
fn svg_only_powerpoint_picture_has_content() {
    let path = "../../test-data/microsoft-office/powerpoint/powerpoint-modern-media.pptx";
    let file = litchi_ops::open(path).unwrap();
    let dir = tempfile::tempdir().unwrap();
    let out = dir.path().join("slide.svg");
    file.extract("/slide[5]/picture[1]", &out, Overwrite::Refuse)
        .unwrap();
    let svg = fs::read_to_string(out).unwrap();
    assert!(svg.contains("<svg"));
    assert_eq!(svg.len(), 418);
}

// Keep the producer's picture, relationships and anchor. Only replace its blip.
fn patch_part(fixture: &str, mut change: impl FnMut(&str, Vec<u8>) -> Vec<u8>) -> litchi_ops::File {
    use std::io::{Cursor, Read, Write};
    let mut input = zip::ZipArchive::new(
        fs::File::open(format!("../../test-data/microsoft-office/{fixture}")).unwrap(),
    )
    .unwrap();
    let mut out = zip::ZipWriter::new(Cursor::new(Vec::new()));
    out.start_file("native.svg", zip::write::SimpleFileOptions::default())
        .unwrap();
    out.write_all(include_bytes!(
        "../../../test-data/microsoft-office/assets/svg-blue-yellow-007.svg"
    ))
    .unwrap();
    for i in 0..input.len() {
        let mut part = input.by_index(i).unwrap();
        let name = part.name().unwrap().into_owned();
        let mut bytes = Vec::new();
        part.read_to_end(&mut bytes).unwrap();
        out.start_file(&name, zip::write::SimpleFileOptions::default())
            .unwrap();
        out.write_all(&change(&name, bytes)).unwrap();
    }
    litchi_ops::open_bytes(out.finish().unwrap().into_inner()).unwrap()
}

#[test]
fn native_svg_with_or_without_fallback_in_office_xml() {
    let svg = include_bytes!("../../../test-data/microsoft-office/assets/svg-blue-yellow-007.svg");
    for (fixture, part) in [
        ("word/word-visual-objects.docx", "word/document.xml"),
        #[cfg(feature = "pptx")]
        (
            "powerpoint/powerpoint-visual-objects.pptx",
            "ppt/slides/slide2.xml",
        ),
        #[cfg(feature = "xlsx")]
        (
            "excel/excel-conditional-drawings.xlsx",
            "xl/drawings/drawing1.xml",
        ),
        #[cfg(feature = "xlsb")]
        (
            "excel/excel-conditional-drawings.xlsb",
            "xl/drawings/drawing1.xml",
        ),
    ] {
        for fallback in [true, false] {
            let (folder, file) = part.rsplit_once('/').unwrap();
            let rels = format!("{folder}/_rels/{file}.rels");
            let doc = patch_part(fixture, |n, bytes| {
                if n != part && n != rels && n != "[Content_Types].xml" {
                    return bytes;
                }
                let mut text = String::from_utf8(bytes).unwrap();
                if n == part {
                    let i = text.find("<a:blip ").unwrap();
                    let mut j = i + text[i..].find('>').unwrap() + 1;
                    if !text[..j].ends_with("/>") {
                        j += text[j..].find("</a:blip>").unwrap() + 9;
                    }
                    let id = text[i..j]
                        .split_once("r:embed=\"")
                        .unwrap()
                        .1
                        .split('"')
                        .next()
                        .unwrap();
                    let attr = if fallback {
                        format!(" r:embed=\"{id}\"")
                    } else {
                        String::new()
                    };
                    text.replace_range(i..j,&format!(r#"<a:blip xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"{attr}><a:extLst><a:ext uri="{{96DAC541-7B7A-43D3-8B79-37D633B846F1}}"><asvg:svgBlip xmlns:asvg="http://schemas.microsoft.com/office/drawing/2016/SVG/main" r:embed="rIdNative"/></a:ext></a:extLst></a:blip>"#));
                } else if n == rels {
                    text=text.replace("</Relationships>",r#"<Relationship Id="rIdNative" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="/native.svg"/></Relationships>"#);
                } else {
                    text = text.replace(
                        "</Types>",
                        r#"<Override PartName="/native.svg" ContentType="image/svg+xml"/></Types>"#,
                    );
                }
                text.into_bytes()
            });
            let dir = tempfile::tempdir().unwrap();
            doc.extract("picture[1]", dir.path(), Overwrite::Refuse)
                .unwrap();
            assert!(
                fs::read(dir.path().join("native.svg")).is_ok_and(|b| b == svg.as_slice()),
                "{fixture}, fallback={fallback}"
            );
        }
    }
}

#[test]
fn drawing_labels_are_not_file_names() {
    for label in ["Abb. 3", "setup.exe", "photo.jpg"] {
        let doc = patch_part("word/word-visual-objects.docx", |name, b| {
            if name != "word/document.xml" {
                return b;
            }
            let mut s = String::from_utf8(b).unwrap();
            let (i, _) = s.match_indices("<wp:docPr").next().unwrap();
            let i = i + s[i..].find("name=\"").unwrap() + 6;
            let j = i + s[i..].find('"').unwrap();
            s.replace_range(i..j, label);
            s.into_bytes()
        });
        let dir = tempfile::tempdir().unwrap();
        doc.extract("picture[1]", dir.path(), Overwrite::Refuse)
            .unwrap();
        assert!(dir.path().join("image1.jpg").is_file(), "{label}");
    }
}

#[test]
fn extracted_names_are_visible_short_and_distinct() {
    use std::collections::HashSet;
    let dir = tempfile::tempdir().unwrap();
    let mut doc = litchi_ops::create(FileFormat::Docx).unwrap();
    for name in [
        "café.txt",
        "cafe\u{301}.txt",
        "abc\u{202e}\u{200b}def.txt",
        &format!("{}.txt", "é".repeat(108)),
    ] {
        let path = dir.path().join(name);
        fs::write(&path, name).unwrap();
        doc = doc
            .add(
                "/body",
                NewNode::wire("ole").prop(Key::wire("src"), path.to_str().unwrap()),
            )
            .unwrap()
            .into_file();
    }
    let out = dir.path().join("out");
    doc.extract("ole", &out, Overwrite::Replace).unwrap();
    let names: HashSet<_> = fs::read_dir(out)
        .unwrap()
        .map(|f| f.unwrap().file_name().into_string().unwrap())
        .collect();
    assert_eq!(names.len(), 4);
    assert!(names.contains("abc__def.txt"));
    assert!(
        names
            .iter()
            .any(|s| s.starts_with("2-cafe") || s.starts_with("2-café"))
    );
    assert!(names.iter().all(|n| n.len() <= 200 && n.ends_with(".txt")));
}

#[cfg(feature = "doc")]
#[test]
fn every_missing_and_saved_picture_is_identified() {
    let file = litchi_ops::open("../../test-data/ole/doc/testPictures.doc").unwrap();
    let out = tempfile::tempdir().unwrap();
    let report = file
        .extract("picture", out.path(), Overwrite::Refuse)
        .unwrap();
    assert_eq!(report.saved.len(), 6);
    assert_eq!(report.skipped.len(), 2);
    assert!(report.stopped.is_none());
    for item in report.saved {
        assert!(item.path.is_file());
        assert!(file.get(item.node.as_str()).is_ok());
    }
    for item in report.skipped {
        assert!(!item.reason.is_empty());
        assert!(file.get(item.node.as_str()).is_ok());
    }
}

#[test]
fn output_failure_retains_the_earlier_success() {
    let file =
        litchi_ops::open("../../test-data/microsoft-office/word/word-visual-objects.docx").unwrap();
    let out = tempfile::tempdir().unwrap();
    fs::create_dir(out.path().join("image2.png")).unwrap();
    let report = file
        .extract("picture", out.path(), Overwrite::Replace)
        .unwrap();
    assert_eq!(report.saved.len(), 1);
    assert!(report.saved[0].path.is_file());
    let failure = report.stopped.unwrap();
    assert_eq!(failure.code, Code::IoError);
    assert_eq!(failure.node, "/body/p[4]/picture[1]");
}
