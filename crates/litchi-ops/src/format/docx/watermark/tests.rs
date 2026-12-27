use super::{Key, doc_xml, open, props, put, reopened, values};
use crate::{BatchMode, Code, File, NewNode};
use litchi_core::FileFormat;

const PATH: &str = "/watermark";
const PNG: &str = "data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAQAAAACCAYAAAB/qH1jAAAAEklEQVR4nGP4z8DwHxkzoAsAAA8hD/EEN8afAAAAAElFTkSuQmCC";

fn replay(file: &File) -> File {
    let dump = file.dump().unwrap();
    let blank = crate::create(FileFormat::Docx).unwrap();
    let replay = blank.batch(dump.items(), BatchMode::Atomic).unwrap();
    let restored = replay.patch().inverse().apply(replay.file()).unwrap();
    assert_eq!(restored.to_bytes().unwrap(), blank.to_bytes().unwrap());
    reopened(replay.file())
}

#[test]
fn watermark_headers_inherit_without_changing_page_settings() {
    for eager in [false, true] {
        let source = open(
            "<w:p><w:pPr><w:sectPr/></w:pPr><w:r><w:t>Body</w:t></w:r></w:p><w:p/><w:sectPr/>",
            eager,
        );
        let added = source
            .add(
                "/body",
                NewNode::wire("watermark")
                    .prop(Key::wire("text"), "DRAFT & <1>")
                    .prop(Key::wire("color"), "#11223344")
                    .prop(Key::wire("opacity"), ".25")
                    .prop(Key::wire("font"), "Calibri")
                    .prop(Key::wire("rotation"), -45)
                    .prop(Key::wire("size"), "72pt")
                    .prop(Key::wire("width"), "2in")
                    .prop(Key::wire("height"), "45pt"),
            )
            .unwrap();
        assert_eq!(added.path.to_string(), PATH);
        let file = reopened(&added.into_file());
        assert_eq!(file.text().unwrap(), source.text().unwrap());
        let xml = doc_xml(&file);
        assert_eq!(xml.matches("headerReference").count(), 3);
        assert!(xml.contains("<w:p/><w:sectPr/>"));
        assert!(!xml.contains("titlePg"));
        let props = values(&file, PATH);
        assert_eq!(props["color"], "#112233");
        assert_eq!(props["rotation"], "315");
        assert_eq!(props["width"], "2in");
        assert_eq!(props["text"], "DRAFT & <1>");
        let same = file
            .set(
                PATH,
                props
                    .iter()
                    .map(|(k, v)| (Key::wire(k.as_str()), v.as_str()))
                    .collect::<Vec<_>>(),
            )
            .unwrap();
        assert_eq!(same.to_bytes().unwrap(), file.to_bytes().unwrap());
        assert_eq!(values(&replay(&file), PATH), props);
        let changed = put(&file, PATH, "rotation", "87");
        assert_eq!(values(&reopened(&changed), PATH)["rotation"], "87");
        assert!(reopened(&changed.remove(PATH).unwrap()).get(PATH).is_err());
    }
}

#[test]
fn picture_watermark_replays_once_and_releases_the_media() {
    let source = open("<w:p/>", false);
    let file = source
        .add(
            "/",
            NewNode::wire("watermark")
                .prop(Key::wire("src"), PNG)
                .prop(Key::wire("width"), "60pt"),
        )
        .unwrap()
        .into_file();
    let file = replay(&file);
    let list = |f: &File| {
        let zip = zip::ZipArchive::new(std::io::Cursor::new(f.to_bytes().unwrap())).unwrap();
        zip.file_names()
            .filter(|s| s.as_ref().is_ok_and(|n| n.starts_with("word/media/")))
            .count()
    };
    assert_eq!(list(&file), 1);
    assert_eq!(values(&file, PATH)["width"], "60pt");
    let same = put(&file, PATH, "path", PNG);
    assert_eq!(file.to_bytes().unwrap(), same.to_bytes().unwrap());
    assert_eq!(list(&file.remove(PATH).unwrap()), 0);
    let error = file
        .set(
            PATH,
            props! {Key::wire("FoNT")=>"Calibri", Key::wire("width")=>"25pt"},
        )
        .unwrap_err();
    assert_eq!(error.code(), Code::UnsupportedProperty);
    assert_eq!(error.property_wire(), Some("FoNT"));
}

#[test]
fn word_watermark_changes_only_the_requested_attributes() {
    let before=crate::open_bytes(include_bytes!("../../../../../../test-data/libreoffice-core/sw/qa/extras/ooxmlexport/data/textWatermark.docx").to_vec()).unwrap();
    let after = put(&before, PATH, "text", "Review");
    let header = |file: &File, n: usize| {
        use std::io::Read as _;
        let mut zip = zip::ZipArchive::new(std::io::Cursor::new(file.to_bytes().unwrap())).unwrap();
        let mut text = String::new();
        zip.by_name(&format!("word/header{n}.xml"))
            .unwrap()
            .read_to_string(&mut text)
            .unwrap();
        text
    };
    for n in 1..=3 {
        assert_eq!(
            header(&after, n),
            header(&before, n).replace("Airplane", "Review")
        );
    }
    for bad in ["-1", "1.1", "nan"] {
        assert_eq!(
            before
                .set(PATH, props! {Key::wire("Opacity")=>bad})
                .unwrap_err()
                .code(),
            Code::InvalidValue
        );
    }
}

fn parts(file: &File) -> std::collections::BTreeMap<String, Vec<u8>> {
    use std::io::Read as _;
    let mut zip = zip::ZipArchive::new(std::io::Cursor::new(file.to_bytes().unwrap())).unwrap();
    (0..zip.len())
        .map(|i| {
            let mut entry = zip.by_index(i).unwrap();
            let mut data = Vec::new();
            entry.read_to_end(&mut data).unwrap();
            (entry.name().unwrap().into_owned(), data)
        })
        .collect()
}

#[test]
fn watermark_cycles_release_only_created_headers() {
    for body in ["<w:p/>", "<w:p><w:pPr><w:sectPr/></w:pPr></w:p><w:sectPr/>"] {
        let source = open(body, false);
        let mut file = source.clone();
        for _ in 0..5 {
            file = file
                .add("/body", NewNode::wire("watermark"))
                .unwrap()
                .into_file();
            assert_eq!(values(&file, PATH)["text"], "DRAFT");
            file = file
                .add(
                    "/body",
                    NewNode::wire("watermark").prop(Key::wire("image"), PNG),
                )
                .unwrap()
                .into_file();
            let mut removal = crate::BatchItem::new("remove");
            removal.path = Some(PATH.into());
            let commit = file.batch([removal], BatchMode::Atomic).unwrap();
            let undone = commit.patch().inverse().apply(commit.file()).unwrap();
            assert_eq!(undone.to_bytes().unwrap(), file.to_bytes().unwrap());
            file = reopened(commit.file());
            assert_eq!(
                parts(&file).keys().collect::<Vec<_>>(),
                parts(&source).keys().collect::<Vec<_>>()
            );
            assert!(!doc_xml(&file).contains("headerReference"));
        }
        let header = file
            .add("/", NewNode::wire("header").prop(Key::wire("text"), "Stay"))
            .unwrap()
            .into_file();
        let marked = header
            .add("/", NewNode::wire("watermark"))
            .unwrap()
            .into_file();
        let headers = parts(&marked);
        let xml = std::str::from_utf8(&headers["word/header1.xml"]).unwrap();
        assert_eq!(xml.matches("<w:p>").count(), 1);
        assert!(xml.contains("Stay"));
        let clean = parts(&marked.remove(PATH).unwrap());
        assert_eq!(
            clean["word/header1.xml"],
            parts(&header)["word/header1.xml"]
        );
    }
}

#[test]
fn libreoffice_watermark_updates_the_drawing_and_its_fallback() {
    let source = crate::open_bytes(
        include_bytes!("../../../../../../test-data/word/watermarks/picture.docx").to_vec(),
    )
    .unwrap();
    let reported = values(&source, PATH);
    let reported = reported.iter();
    let same = source
        .set(
            PATH,
            reported
                .map(|(k, v)| (Key::wire(k.as_str()), v.as_str()))
                .collect::<Vec<_>>(),
        )
        .unwrap();
    assert_eq!(same.to_bytes().unwrap(), source.to_bytes().unwrap());
    let changed = source
        .set(
            PATH,
            props! {Key::wire("width")=>"50pt",Key::wire("image")=>PNG},
        )
        .unwrap();
    let edited = parts(&changed);
    assert_eq!(edited.keys().filter(|k| k.contains("/media/")).count(), 1);
    for n in 1..=3 {
        let header = std::str::from_utf8(&edited[&format!("word/header{n}.xml")]).unwrap();
        assert!(header.contains("width:50pt"));
        assert_eq!(header.matches("cx=\"635000\"").count(), 2);
        assert!(!header.contains("rId1\"") && !header.contains("rId2\""));
    }
    let removed = parts(&source.remove(PATH).unwrap());
    assert!(!removed.keys().any(|k| k.contains("/media/")));
    for n in 1..=3 {
        assert!(
            !std::str::from_utf8(&removed[&format!("word/header{n}.xml")])
                .unwrap()
                .contains("AlternateContent")
        );
    }
}

fn marked_header(inner: &str) -> File {
    marked_headers(&[inner])
}

fn marked_headers(headers: &[&str]) -> File {
    use std::io::{Cursor, Write as _};
    let mut source = open("<w:p/>", false);
    for (_, kind) in headers.iter().zip(["default", "first", "even"]) {
        source = source
            .add(
                "/",
                NewNode::wire("header")
                    .prop(Key::wire("type"), kind)
                    .prop(Key::wire("text"), "head"),
            )
            .unwrap()
            .into_file();
    }
    let mut bytes = parts(&source);
    for (i, inner) in headers.iter().enumerate() {
        let xml = format!(
            r#"<w:hdr xmlns:w="{}" xmlns:v="urn:schemas-microsoft-com:vml" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">{inner}</w:hdr>"#,
            super::W
        );
        let name = format!("word/header{}.xml", i + 1);
        assert!(bytes.insert(name, xml.into_bytes()).is_some());
    }
    let mut zip = zip::ZipWriter::new(Cursor::new(Vec::new()));
    for (name, data) in bytes {
        zip.start_file(name, zip::write::SimpleFileOptions::default())
            .unwrap();
        zip.write_all(&data).unwrap();
    }
    crate::open_bytes(zip.finish().unwrap().into_inner()).unwrap()
}

#[test]
fn watermark_recognition_and_value_equality() {
    for (fill, color) in [
        ("silver", "#C0C0C0"),
        ("silver [3212]", "#C0C0C0"),
        ("red", "#FF0000"),
        ("#abc", "#AABBCC"),
    ] {
        let shape = format!(
            r#"<w:p><w:r><w:pict><v:shape id="PowerPlusWaterMarkObject1" fillcolor="{fill}" style="rotation:1474560fd;width:77pt"><v:fill opacity="32768f"/><v:textpath string="Hold"/></v:shape></w:pict></w:r></w:p>"#
        );
        let file = marked_header(&shape);
        let got = values(&file, PATH);
        assert_eq!(got["rotation"], "22.5");
        assert_eq!(got["color"], color);
        assert_eq!(got["opacity"], "0.5");
        for (k, v) in &got {
            let same = file
                .set(PATH, [(Key::wire(k.as_str()), v.as_str())])
                .unwrap();
            assert_eq!(same.to_bytes().unwrap(), file.to_bytes().unwrap(), "{k}");
        }
        let copy = values(&replay(&file), PATH);
        for key in ["rotation", "color", "opacity"] {
            assert_eq!(copy[key], got[key])
        }
        assert_eq!(
            values(&put(&file, PATH, "rotation", "-22.5"), PATH)["rotation"],
            "337.5"
        );
    }
    let art = r##"<w:p><w:r><w:pict><v:shape id="WordArt 1" type="#_x0000_t136" style="z-index:-1;mso-position-horizontal:center;mso-position-vertical:center"><v:textpath string="Logo"/></v:shape></w:pict></w:r></w:p>"##;
    assert!(marked_header(art).get(PATH).is_err());
    let gallery = marked_header(&format!(
        r#"<w:sdt><w:sdtPr><w:docPartObj><w:docPartGallery w:val="Watermarks"/></w:docPartObj></w:sdtPr><w:sdtContent>{art}</w:sdtContent></w:sdt>"#
    ));
    let clean = parts(&gallery.remove(PATH).unwrap());
    assert!(
        !std::str::from_utf8(&clean["word/header1.xml"])
            .unwrap()
            .contains("sdt")
    );
}

fn header_xml(file: &File) -> String {
    String::from_utf8(parts(file)["word/header1.xml"].clone()).unwrap()
}

#[test]
fn drawing_text_watermarks_change_in_both_forms_or_not_at_all() {
    let file = marked_header(
        r##"<w:p><w:r><mc:AlternateContent xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><mc:Choice Requires="wps"><w:drawing><w:txbxContent><w:p><w:r><w:t>Old</w:t></w:r></w:p></w:txbxContent></w:drawing></mc:Choice><mc:Fallback><w:pict><v:shape id="PowerPlusWaterMarkObject1" fillcolor="silver" style="width:77pt"><v:textpath string="Old"/></v:shape></w:pict></mc:Fallback></mc:AlternateContent></w:r></w:p>"##,
    );
    let changed = header_xml(&put(&file, PATH, "text", "A & B"));
    assert!(changed.contains("<w:t>A &amp; B</w:t>"));
    assert!(changed.contains(r#"string="A &amp; B""#));
    for (key, value) in [("Color", "red"), ("WIDTH", "9pt"), ("font", "Arial")] {
        let error = file
            .set(
                PATH,
                props! {Key::wire("text")=>"New", Key::wire(key)=>value},
            )
            .unwrap_err();
        assert_eq!(error.code(), Code::UnsupportedProperty);
        assert_eq!(error.property_wire(), Some(key));
    }
}

#[test]
fn removal_follows_the_references_and_keeps_a_header_readable() {
    // A section added later takes the references with it.
    let marked = open("<w:p/><w:sectPr/>", false)
        .add("/body", NewNode::wire("watermark"))
        .unwrap()
        .into_file()
        .add("/body", NewNode::wire("section"))
        .unwrap()
        .into_file();
    let clean = reopened(&marked.remove(PATH).unwrap());
    assert!(!doc_xml(&clean).contains("headerReference"));
    assert!(!parts(&clean).keys().any(|name| name.contains("header")));

    // Two marks go together, and a foreign header keeps a paragraph.
    let gallery = |content: &str| {
        format!(
            r#"<w:sdt><w:sdtPr><w:docPartObj><w:docPartGallery w:val="Watermarks"/></w:docPartObj></w:sdtPr><w:sdtContent>{content}</w:sdtContent></w:sdt>"#
        )
    };
    let run = r##"<w:r><w:pict><v:shape id="PowerPlusWaterMarkObject1"><v:textpath string="X"/></v:shape></w:pict></w:r>"##;
    let style = r#"<w:pPr><w:pStyle w:val="Header"/></w:pPr>"#;
    let block = gallery(&format!("<w:p>{style}{run}</w:p>"));
    let inline = format!("<w:p>{style}{}</w:p>", gallery(run));
    let ended = block.replace("</w:sdtPr>", "</w:sdtPr><w:sdtEndPr/>");
    let declared = block.replace("<w:sdt>", r#"<w:sdt xmlns:x="urn:x">"#);
    let control = |content: &str| format!("<w:sdt><w:sdtContent>{content}</w:sdtContent></w:sdt>");
    let nested = gallery(&control(&format!("<w:p>{style}{run}</w:p>")));
    let other = "<w:sdt><w:sdtContent><w:p/></w:sdtContent></w:sdt>";
    let cell = |content: &str| {
        format!("<w:tbl><w:tr><w:tc><w:tcPr/>{content}</w:tc></w:tr></w:tbl><w:p/>")
    };
    let table = "<w:tbl><w:tr><w:tc><w:p/></w:tc></w:tr></w:tbl>";
    let text_box = |content: &str| {
        format!(
            "<w:p><w:r><w:pict><v:shape><v:textbox><w:txbxContent>{content}</w:txbxContent></v:textbox></v:shape></w:pict></w:r></w:p>"
        )
    };
    for (inner, left) in [
        (block.repeat(2), format!("<w:p>{style}</w:p>")),
        (block.clone(), format!("<w:p>{style}</w:p>")),
        (inline.clone(), format!("<w:p>{style}</w:p>")),
        (
            format!("{inline}<w:p/>"),
            format!("<w:p>{style}</w:p><w:p/>"),
        ),
        (format!("{block}<w:p/>"), "<w:p/>".to_owned()),
        // What would not end with a paragraph keeps the one of the control:
        // a header, a table cell, a text box and another content control.
        (
            format!("{table}{block}"),
            format!("{table}<w:p>{style}</w:p>"),
        ),
        (cell(&block), cell(&format!("<w:p>{style}</w:p>"))),
        (
            cell(&format!("{table}{block}")),
            cell(&format!("{table}<w:p>{style}</w:p>")),
        ),
        (cell(&format!("<w:p/>{block}")), cell("<w:p/>")),
        (cell(&format!("{block}{other}")), cell(other)),
        (
            cell(&format!(
                "<w:sdt><w:sdtContent>{block}</w:sdtContent></w:sdt>"
            )),
            cell(&format!(
                "<w:sdt><w:sdtContent><w:p>{style}</w:p></w:sdtContent></w:sdt>"
            )),
        ),
        (text_box(&block), text_box(&format!("<w:p>{style}</w:p>"))),
        (cell(&ended), cell(&format!("<w:p>{style}</w:p>"))),
        (cell(&declared), cell("<w:p/>")),
        // Another control may lie between the control and its paragraph.
        (cell(&nested), cell(&format!("<w:p>{style}</w:p>"))),
        (cell(&gallery(&block)), cell(&format!("<w:p>{style}</w:p>"))),
        (text_box(&nested), text_box(&format!("<w:p>{style}</w:p>"))),
        (cell(&gallery(&control(&declared))), cell("<w:p/>")),
        // No paragraph to keep, and a control among the runs of one.
        (cell(&gallery(run)), cell("<w:p/>")),
        (cell(&inline), cell(&format!("<w:p>{style}</w:p>"))),
        (
            cell(&gallery(&format!("<w:p>{style}{run}</w:p>{table}"))),
            cell(&gallery(&format!("<w:p>{style}</w:p>{table}"))),
        ),
    ] {
        let file = marked_header(&inner);
        let xml = header_xml(&file.remove(PATH).unwrap());
        let content = xml.split_once('>').unwrap().1;
        assert_eq!(content, format!("{left}</w:hdr>"));

        // A new watermark takes the place of the old one.
        let added = file
            .add(
                "/body",
                NewNode::wire("watermark").prop(Key::wire("text"), "NEW"),
            )
            .unwrap()
            .into_file();
        assert_eq!(values(&added, PATH)["text"], "NEW");
        let xml = header_xml(&added.remove(PATH).unwrap());
        let content = xml.split_once('>').unwrap().1;
        let plain = |xml: &str| xml.replace("<w:p></w:p>", "<w:p/>");
        assert_eq!(plain(content), format!("{}</w:hdr>", plain(&left)));
    }
}

#[test]
fn a_dump_preserves_watermark_colors_including_system_colors() {
    for fill in ["silver", "infoBackground"] {
        let file = marked_header(&format!(
            r#"<w:p><w:r><w:pict><v:shape id="PowerPlusWaterMarkObject1" fillcolor="{fill}"><v:textpath string="X"/></v:shape></w:pict></w:r></w:p>"#
        ));
        let dump = file.dump().unwrap();
        let about = dump
            .warnings()
            .iter()
            .filter(|w| w.message().contains("color of the DOCX watermark"));
        assert_eq!(about.count(), 0);
        let copy = replay(&file);
        assert_eq!(header_xml(&copy), header_xml(&file));
        assert_eq!(values(&copy, PATH), values(&file, PATH));
    }
}

#[test]
fn header_text_and_watermark_share_a_paragraph() {
    let control = marked_header(
        "<w:sdt><w:sdtContent><w:p><w:r><w:t>Page</w:t></w:r></w:p></w:sdtContent></w:sdt>",
    );
    let before = header_xml(&control);
    let marked = control
        .add("/body", NewNode::wire("watermark"))
        .unwrap()
        .into_file();
    assert_eq!(header_xml(&marked).matches("</w:p>").count(), 1);
    assert_eq!(header_xml(&marked.remove(PATH).unwrap()), before);

    let marked = marked_header("<w:p><w:r><w:t>Head</w:t></w:r></w:p>")
        .add("/body", NewNode::wire("watermark"))
        .unwrap()
        .into_file();
    let changed = put(&marked, "/header[1]", "text", "Other");
    let xml = header_xml(&changed);
    assert!(xml.contains("Other") && !xml.contains("Head<"));
    assert_eq!(values(&changed, PATH)["text"], "DRAFT");
}

#[test]
fn a_dump_preserves_different_watermarks_in_each_header() {
    let mark = |id, text| {
        format!(
            r#"<w:p><w:r><w:pict><v:shape id="PowerPlusWaterMarkObject{id}" fillcolor="silver"><v:textpath string="{text}"/></v:shape></w:pict></w:r></w:p>"#
        )
    };
    for headers in [
        [mark(1, "X"), mark(2, "X"), "<w:p/>".to_owned()],
        [
            mark(1, "X") + &mark(2, "Y"),
            mark(3, "X"),
            "<w:p/>".to_owned(),
        ],
        [mark(1, "X"), "<w:p/>".to_owned(), mark(2, "Y")],
        [mark(1, "X"), mark(2, "X"), mark(3, "Y")],
    ] {
        let headers: Vec<_> = headers.iter().map(String::as_str).collect();
        let file = marked_headers(&headers);
        let dump = file.dump().unwrap();
        let about = dump
            .warnings()
            .iter()
            .filter(|w| w.message().contains("different DOCX watermarks"));
        assert_eq!(about.count(), 0, "{headers:?}");
        let copy = replay(&file);
        assert_eq!(values(&copy, PATH)["text"], "X");
        let before = parts(&file);
        let after = parts(&copy);
        for i in 1..=3 {
            let name = format!("word/header{i}.xml");
            assert_eq!(after[&name], before[&name]);
        }
    }
}

#[test]
fn remove_empty_vml_groups_but_keep_other_shapes() {
    let mark = r#"<v:shape id="PowerPlusWaterMarkObject1"><v:textpath string="DRAFT"/></v:shape>"#;
    for sibling in ["", "<v:rect/>", "<!--keep-->"] {
        let shape = format!("<w:r><w:pict><v:group>{mark}{sibling}</v:group></w:pict></w:r>");
        let file = marked_header(&format!("<w:p>{shape}</w:p>"));
        let before = header_xml(&file);
        let expected = before.replace(if sibling.is_empty() { &shape } else { mark }, "");
        assert_eq!(header_xml(&file.remove(PATH).unwrap()), expected);
    }
}

#[test]
fn equivalent_watermark_units_do_not_warn() {
    let mark = |id, width, height, opacity| {
        format!(
            r#"<w:p><w:r><w:pict><v:shape id="PowerPlusWaterMarkObject{id}" style="width:{width};height:{height}"><v:textpath string="DRAFT" style="font-size:{height}"/><v:fill opacity="{opacity}"/></v:shape></w:pict></w:r></w:p>"#
        )
    };
    let first = mark(1, "1in", "36pt", "0.50");
    for (other, different) in [
        (mark(2, "72pt", "0.5in", "50%"), false),
        (mark(2, "2.54cm", "36pt", "32768f"), false),
        (mark(2, "72pt", "36pt", "0.49"), true),
        (mark(2, "73pt", "36pt", "50%"), true),
    ] {
        let file = marked_header(&format!("{first}{other}"));
        // The dump carries whole headers, so ask for its fallback directly.
        let File::Docx(docx) = &file else {
            panic!("expected a DOCX file");
        };
        let (props, others) = docx.dump_watermark().unwrap().unwrap();
        assert_eq!(others, different);
        assert_eq!(
            props.get(Key::wire("width")).and_then(|v| v.as_text()),
            Some("1in")
        );
    }
}
