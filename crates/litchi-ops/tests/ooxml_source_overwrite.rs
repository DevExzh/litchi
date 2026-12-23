//! An edited document can outlive the file it was opened from.

#![cfg(all(feature = "docx", feature = "pptx", any(unix, windows)))]

use litchi_ops::{File, Key, open, props};
use std::fs;
use std::io::{self, Write};
use std::path::Path;

fn edit(file: &File, second: bool) -> File {
    match file {
        File::Docx(_) => file.set(
            "/body/p[1]",
            props! {Key::wire("align") => if second { "right" } else { "center" }},
        ),
        File::Pptx(_) => file.set(
            "/slide[1]",
            props! {Key::wire("name") => if second { "Second" } else { "First" }},
        ),
        _ => unreachable!(),
    }
    .unwrap()
}

struct Interrupt<'a> {
    path: &'a Path,
    output: Vec<u8>,
    changed: bool,
}

impl Write for Interrupt<'_> {
    fn write(&mut self, bytes: &[u8]) -> io::Result<usize> {
        if !self.changed && !self.output.is_empty() {
            self.changed = true;
            let time = fs::metadata(self.path)?.modified()?;
            let mut damaged = fs::read(self.path)?;
            let quarter = damaged.len() / 4;
            damaged[quarter..3 * quarter].fill(0);
            fs::write(self.path, damaged)?;
            fs::File::open(self.path)?.set_modified(time)?;
        }
        self.output.write(bytes)
    }

    fn flush(&mut self) -> io::Result<()> {
        Ok(())
    }
}

fn exercise(fixture: &str) {
    let original = fs::read(Path::new("../../test-data/microsoft-office").join(fixture)).unwrap();
    for action in [
        "same",
        "hardlink",
        "symlink",
        "second",
        "twice",
        "fail",
        "truncate",
        "replace",
        "delete",
        "overwrite",
    ] {
        let dir = tempfile::tempdir().unwrap();
        let path = dir.path().join("source");
        let other = dir.path().join("other");
        fs::write(&path, &original).unwrap();
        let source = open(&path).unwrap();
        let edited = edit(&source, false);
        let expected = edited.to_bytes().unwrap();
        assert_ne!(expected, original);
        let next = edit(&edited, true).to_bytes().unwrap();
        assert_ne!(next, expected);
        match action {
            "same" | "hardlink" | "symlink" => {
                let dest = match action {
                    "hardlink" => {
                        fs::hard_link(&path, &other).unwrap();
                        &other
                    },
                    "symlink" => {
                        #[cfg(unix)]
                        std::os::unix::fs::symlink(&path, &other).unwrap();
                        #[cfg(windows)]
                        continue;
                        #[cfg(unix)]
                        &other
                    },
                    _ => &path,
                };
                edited.write_to(fs::File::create(dest).unwrap()).unwrap();
                assert_eq!(fs::read(&path).unwrap(), expected);
            },
            "second" => {
                let second = edit(&open(&path).unwrap(), true);
                let independent = second.to_bytes().unwrap();
                second.write_to(fs::File::create(&path).unwrap()).unwrap();
                edited.save_as(&path).unwrap();
                assert_eq!(second.to_bytes().unwrap(), independent);
            },
            "twice" => {
                edited.save_as(&path).unwrap();
                edited.save_as(&path).unwrap();
                assert_eq!(fs::read(&path).unwrap(), expected);
            },
            "fail" => {
                let mut prefix = [0; 256];
                edited.write_to(prefix.as_mut_slice()).unwrap_err();
                fs::write(&path, prefix).unwrap();
            },
            "truncate" => fs::write(&path, &original[..original.len() / 2]).unwrap(),
            "replace" => {
                fs::write(&other, b"other file").unwrap();
                fs::rename(&other, &path).unwrap();
            },
            "delete" => fs::remove_file(&path).unwrap(),
            "overwrite" => {
                let mut sink = Interrupt {
                    path: &path,
                    output: Vec::new(),
                    changed: false,
                };
                if edited.write_to(&mut sink).is_ok() {
                    assert_eq!(sink.output, expected);
                }
                assert!(sink.changed);
            },
            _ => unreachable!(),
        }
        assert_eq!(edited.to_bytes().unwrap(), expected, "{action}");
        assert_eq!(edit(&edited, true).to_bytes().unwrap(), next, "{action}");
        edited.save_as(&path).unwrap();
        assert_eq!(fs::read(&path).unwrap(), expected, "{action}");
        open(&path).unwrap();
    }
}

#[test]
fn edited_document_keeps_its_members() {
    exercise("word/word-text-structure.docx");
}

#[test]
fn edited_presentation_keeps_its_members() {
    exercise("powerpoint/powerpoint-visual-objects.pptx");
}
