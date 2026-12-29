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
    assert_eq!(files.len(), 2);
    assert_eq!(files[0], out.join("résumé.txt"));
    assert_eq!(fs::read(&files[0]).unwrap(), b"one");
    assert_eq!(fs::read(&files[1]).unwrap(), b"two");
    let path = file
        .query("ole[2]")
        .unwrap()
        .next()
        .unwrap()
        .unwrap()
        .path()
        .to_string();
    assert_eq!(
        file.extract(&path, &files[0], Overwrite::Refuse)
            .unwrap_err()
            .code(),
        Code::FileExists
    );
    assert_eq!(fs::read(&files[0]).unwrap(), b"one");
    file.extract(&path, &files[0], Overwrite::Replace).unwrap();
    assert_eq!(fs::read(&files[0]).unwrap(), b"two");
    assert_eq!(
        file.extract("ole", &out, Overwrite::Replace).unwrap(),
        files
    );
    assert_eq!(fs::read(&files[0]).unwrap(), b"one");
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
    assert_eq!(fs::read(&output[0]).unwrap(), expected);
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
        assert_eq!(output.len(), 1, "{fixture}");
        let bytes = fs::read(&output[0]).unwrap();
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
    assert_eq!(fs::read(&result[0]).unwrap(), fs::read(image).unwrap());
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
        fs::read(&result[0])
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
    assert_eq!(result[0].extension().unwrap(), "xlsx");
    assert!(fs::read(&result[0]).unwrap().starts_with(b"PK"));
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
        assert_eq!(paths.len(), 2);
        let first = out.path().join(name);
        assert!(paths.contains(&first));
        assert!(fs::read(first).unwrap().starts_with(signature));
        assert_ne!(paths[0], paths[1]);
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
    assert_eq!(data.len(), 33303);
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
