//! Saving and re-editing an XLSB handle after changes to the source path.

use std::fs::{self, OpenOptions};
use std::io::Write;
use std::time::{Duration, SystemTime};

use super::{NewNode, PNG, prop, props, workbook};
use litchi_ops::{File, Key};

fn edited(path: &std::path::Path) -> File {
    let source = workbook()
        .add(
            "/Sheet1",
            NewNode::wire("picture").prop(Key::wire("src"), PNG),
        )
        .unwrap()
        .file;
    fs::write(path, source.to_bytes().unwrap()).unwrap();
    litchi_ops::open(path)
        .unwrap()
        .set("/Sheet1", props! {Key::wire("tabColor")=>"FF0000"})
        .unwrap()
}

fn verify(bytes: Vec<u8>, expected: &File) {
    let reopened = litchi_ops::open_bytes(bytes).unwrap();
    for (path, key) in [("/Sheet1", "tabColor"), ("/Sheet1/picture[1]", "fileSize")] {
        let value = prop(expected, path, key).unwrap();
        assert_eq!(prop(&reopened, path, key), Some(value));
    }
}

#[test]
fn edited_workbook_survives_source_changes() {
    let dir = tempfile::tempdir().unwrap();
    let path = dir.path().join("source.xlsb");
    for action in [
        "stream", "rewrite", "truncate", "append", "touch", "save", "replace", "delete",
    ] {
        let book = edited(&path);
        match action {
            "stream" => {
                book.write_to(fs::File::create(&path).unwrap()).unwrap();
                verify(fs::read(&path).unwrap(), &book);
            },
            "rewrite" => fs::write(&path, book.to_bytes().unwrap()).unwrap(),
            "truncate" => fs::write(&path, []).unwrap(),
            "append" => OpenOptions::new()
                .append(true)
                .open(&path)
                .unwrap()
                .write_all(b"xx")
                .unwrap(),
            "touch" => fs::File::open(&path)
                .unwrap()
                .set_modified(SystemTime::now() + Duration::from_secs(5))
                .unwrap(),
            "save" => {
                book.save_as(&path).unwrap();
            },
            "replace" => {
                let other = dir.path().join("other.xlsb");
                fs::write(&other, b"another file").unwrap();
                fs::rename(other, &path).unwrap();
            },
            "delete" => fs::remove_file(&path).unwrap(),
            _ => unreachable!(),
        }
        verify(book.to_bytes().unwrap(), &book);
        let mut stream = Vec::new();
        book.write_to(&mut stream).unwrap();
        verify(stream, &book);
        let next = book
            .set("/Sheet1", props! {Key::wire("tabColor")=>"00FF00"})
            .unwrap()
            .set("/Sheet1", props! {Key::wire("printArea")=>"A1:B2"})
            .unwrap()
            .set("/Sheet1/A1", props! {Key::wire("value")=>9})
            .unwrap();
        let read = litchi_ops::open_bytes(next.to_bytes().unwrap()).unwrap();
        assert_eq!(
            prop(&read, "/Sheet1", "printArea").as_deref(),
            Some("A1:B2")
        );
        assert_eq!(
            read.get("/Sheet1/A1")
                .unwrap()
                .view()
                .text()
                .unwrap()
                .as_deref(),
            Some("9")
        );
        assert_ne!(
            prop(&read, "/Sheet1", "tabColor"),
            prop(&book, "/Sheet1", "tabColor")
        );
        book.save_as(&path).unwrap();
        verify(fs::read(&path).unwrap(), &book);
    }
}

#[test]
fn a_mid_stream_change_fails_without_restarting_and_the_handle_can_retry() {
    struct Truncate<'a> {
        path: &'a std::path::Path,
        written: usize,
    }

    impl Write for Truncate<'_> {
        fn write(&mut self, bytes: &[u8]) -> std::io::Result<usize> {
            if self.written == 0 && !bytes.is_empty() {
                fs::write(self.path, [])?;
            }
            self.written += bytes.len();
            Ok(bytes.len())
        }

        fn flush(&mut self) -> std::io::Result<()> {
            Ok(())
        }
    }

    let dir = tempfile::tempdir().unwrap();
    let path = dir.path().join("source.xlsb");
    let book = edited(&path);
    let mut sink = Truncate {
        path: &path,
        written: 0,
    };
    book.write_to(&mut sink).unwrap_err();
    assert!(sink.written > 0);
    verify(book.to_bytes().unwrap(), &book);
}
