//! Document properties and ordinary sheets can share a path segment.
use super::*;
use litchi_ops::{BatchMode, NewNode};

#[test]
fn sheet_names_keep_their_content_paths() {
    for format in [Xlsx, Xls, Xlsb, Ods, Numbers] {
        for name in ["metadata", "Metadata"] {
            let book = create(format).unwrap();
            let book = if format == Numbers {
                book
            } else {
                book.set("/metadata", props! {Key::wire("title")=>"Notes"})
                    .unwrap()
            };
            let book = book
                .add(
                    "/",
                    NewNode::new(ElementKind::Sheet).prop(Key::wire("name"), name),
                )
                .unwrap()
                .file;
            let path = format!("/{name}");
            let reopened = open_bytes(book.to_bytes().unwrap()).unwrap();
            for file in [&book, &reopened] {
                let sheet = file.get(path.as_str()).unwrap();
                assert_eq!(sheet.kind(), ElementKind::Sheet, "{format:?} {name}");
                assert_eq!(sheet.path().to_string(), "/sheet[2]");
                assert_eq!(
                    file.find(path.as_str()).unwrap().unwrap().kind(),
                    ElementKind::Sheet
                );
                assert_eq!(
                    file.query("sheet[name=Metadata]")
                        .unwrap()
                        .first()
                        .unwrap()
                        .unwrap()
                        .path()
                        .to_string(),
                    "/sheet[2]"
                );
                let rooted = file.query(path.as_str()).unwrap().first().unwrap().unwrap();
                assert_eq!(rooted.kind(), ElementKind::Sheet);
                let metadata = file.query("metadata").unwrap().first().unwrap().unwrap();
                assert_eq!(metadata.kind(), ElementKind::Metadata);
                if format != Numbers {
                    assert_eq!(read(file, "/metadata/title")["title"], "Notes");
                    assert_eq!(
                        file.get(format!("{path}/A1").as_str()).unwrap().kind(),
                        ElementKind::Cell
                    );
                }
            }
            if format != Numbers {
                let book = book
                    .set(path.as_str(), props! {Key::wire("title")=>"Updated"})
                    .unwrap();
                let dump = book.dump().unwrap();
                for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
                    let replay = create(format).unwrap().batch(dump.items(), mode).unwrap();
                    assert_eq!(read(replay.file(), "/metadata/title")["title"], "Updated");
                    assert_eq!(
                        replay.file().get(path.as_str()).unwrap().kind(),
                        ElementKind::Sheet
                    );
                }
            }
            let renamed = book
                .set(path.as_str(), props! {Key::wire("name")=>"Budget"})
                .unwrap();
            assert_eq!(renamed.get("/Budget").unwrap().kind(), ElementKind::Sheet);
            assert_eq!(
                renamed.get("/metadata").unwrap().kind(),
                ElementKind::Metadata
            );
            let removed = book.remove(path.as_str()).unwrap();
            assert_eq!(
                removed.get("/metadata").unwrap().kind(),
                ElementKind::Metadata
            );
        }
    }
}
