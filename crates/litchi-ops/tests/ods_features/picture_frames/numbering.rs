use super::{File, Key, Must, PNG, modify, part, picture, prop, props, workbook};

fn grouped(alias: bool) -> File {
    let file = workbook()
        .add("/Sheet1", picture().prop(Key::wire("name"), "First"))
        .must()
        .file;
    modify(&file, |xml| {
        let start = xml.find("<draw:frame ").unwrap();
        let end = xml.find("</draw:frame>").unwrap() + "</draw:frame>".len();
        let frame = &xml[start..end];
        let nested = frame.replace("First", "Grouped");
        let second = frame.replace("First", "Second");
        let group = format!(
            r#"<draw:g xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0">{nested}</draw:g>"#
        );
        let mut result = xml.replace(frame, &format!("{group}{frame}{second}"));
        if alias {
            result = result
                .replace(
                    "office:version=",
                    r#"xmlns:aa="http://www.w3.org/1999/xlink" office:version="#,
                )
                .replacen(" xlink:href=", " aa:href=", 1);
        }
        result
    })
}

fn check_direct(book: &File) {
    for (i, name) in [(1, "First"), (2, "Second")] {
        let path = format!("/Sheet1/picture[{i}]");
        assert_eq!(prop(book, &path, "name").as_deref(), Some(name));
        let renamed = book
            .set(path.as_str(), props! {Key::wire("name")=>"Changed"})
            .must();
        let xml = part(&renamed, "content.xml");
        assert!(xml.contains("Grouped") && !xml.contains(name));
        let removed = part(&book.remove(path.as_str()).must(), "content.xml");
        assert!(removed.contains("Grouped") && !removed.contains(name));
    }
}

#[test]
fn unusual_bindings_keep_only_main_direct_pictures() {
    let book = grouped(true);
    check_direct(&book);
    assert_eq!(book.query("picture").must().count(), 2);
    let third = "/Sheet1/picture[3]";
    assert!(book.get(third).is_err());
    assert!(book.remove(third).is_err());
    assert!(book.set(third, props! {Key::wire("src")=>PNG}).is_err());
    assert!(
        !book
            .dump()
            .must()
            .items()
            .iter()
            .any(|i| i.kind.as_deref() == Some("picture"))
    );
}

#[test]
fn grouped_frames_follow_all_direct_pictures() {
    let book = grouped(false);
    check_direct(&book);
    assert_eq!(book.query("picture").must().count(), 3);
    assert_eq!(
        prop(&book, "/Sheet1/picture[3]", "name").as_deref(),
        Some("Grouped")
    );
    let replay = workbook()
        .batch(book.dump().must().items(), super::BatchMode::Atomic)
        .must()
        .into_file();
    assert_eq!(replay.query("picture").must().count(), 2);
    for i in 1..=2 {
        let path = format!("/Sheet1/picture[{i}]");
        assert_eq!(prop(&replay, &path, "name"), prop(&book, &path, "name"));
    }
    let added = book
        .add(
            "/Sheet1",
            picture()
                .prop(Key::wire("name"), "Added")
                .prop(Key::wire("brightness"), 15),
        )
        .must();
    assert_eq!(added.path.to_string(), "/sheet[1]/picture[3]");
    assert_eq!(
        prop(&added.file, "/Sheet1/picture[3]", "brightness").as_deref(),
        Some("15")
    );
    assert_eq!(
        prop(&added.file, "/Sheet1/picture[4]", "name").as_deref(),
        Some("Grouped")
    );
}

fn payload(file: &File, path: &str) -> Vec<u8> {
    use std::io::{Cursor, Read};
    let src = prop(file, path, "src").unwrap();
    let mut z = zip::ZipArchive::new(Cursor::new(file.to_bytes().must())).unwrap();
    let mut bytes = Vec::new();
    z.by_name(&src).unwrap().read_to_end(&mut bytes).unwrap();
    bytes
}

#[test]
fn grouped_page_picture_cannot_replace_a_direct_cell_picture_on_replay() {
    let gif = "data:image/gif;base64,R0lGODlhAQABAIAAAAAAAP///ywAAAAAAQABAAACAUwAOw==";
    let file = workbook()
        .add(
            "/Sheet1",
            picture()
                .prop(Key::wire("anchor"), "B3:D5")
                .prop(Key::wire("name"), "Direct"),
        )
        .must()
        .file
        .add(
            "/Sheet1",
            super::NewNode::wire("picture")
                .prop(Key::wire("src"), gif)
                .prop(Key::wire("name"), "Grouped"),
        )
        .must()
        .file;
    let file = modify(&file, |xml| {
        xml.replace("<table:shapes>",r#"<table:shapes><draw:g xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0">"#).replace("</table:shapes>","</draw:g></table:shapes>")
    });
    let file = file
        .add(
            "/Sheet1",
            super::NewNode::wire("picture")
                .prop(Key::wire("src"), gif)
                .prop(Key::wire("name"), "Another")
                .prop(Key::wire("anchor"), "C8:D9"),
        )
        .must()
        .file;
    let dump = file.dump().must();
    assert!(dump.warnings().iter().any(
        |w| w.to_string().contains("Grouped") && w.to_string().contains("/sheet[1]/picture[3]")
    ));
    for mode in [super::BatchMode::Atomic, super::BatchMode::BestEffort] {
        let blank = litchi_ops::create(litchi_core::FileFormat::Ods).must();
        let replay = blank.batch(dump.items(), mode).must().into_file();
        assert_eq!(replay.query("picture").must().count(), 2);
        for i in 1..=2 {
            let path = format!("/Sheet1/picture[{i}]");
            assert_eq!(payload(&replay, &path), payload(&file, &path));
            for key in ["name", "x", "y", "width", "height", "anchorMode"] {
                assert_eq!(
                    prop(&replay, &path, key),
                    prop(&file, &path, key),
                    "{path} {key}"
                );
            }
        }
        let mut commands = dump.items().to_vec();
        let mut remove = litchi_ops::BatchItem::new("remove");
        remove.path = Some("/Sheet1/picture[1]".into());
        commands.push(remove);
        let removed = blank.batch(&commands, mode).must().into_file();
        assert_eq!(
            payload(&removed, "/Sheet1/picture[1]"),
            payload(&file, "/Sheet1/picture[2]")
        );
    }
}
