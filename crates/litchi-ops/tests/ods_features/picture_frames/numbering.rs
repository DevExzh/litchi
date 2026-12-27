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
    for i in 1..=3 {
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
