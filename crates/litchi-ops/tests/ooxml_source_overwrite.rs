//! An edited document can outlive the file it was opened from.

#![cfg(all(any(feature = "docx", feature = "pptx"), any(unix, windows)))]

use litchi_ops::{File, Key, open, props};
use std::fs;
use std::io::{self, Write};
use std::path::Path;

fn edit(file: &File, second: bool) -> File {
    match file {
        #[cfg(feature = "docx")]
        File::Docx(_) => file.set(
            "/body/p[1]",
            props! {Key::wire("align") => if second { "right" } else { "center" }},
        ),
        #[cfg(feature = "pptx")]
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
        #[cfg(unix)]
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
                    #[cfg(unix)]
                    "symlink" => {
                        std::os::unix::fs::symlink(&path, &other).unwrap();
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
                struct Full(Option<fs::File>);
                impl Write for Full {
                    fn write(&mut self, bytes: &[u8]) -> io::Result<usize> {
                        self.0
                            .take()
                            .ok_or_else(|| io::Error::other("disk full"))?
                            .write(&bytes[..bytes.len().min(256)])
                    }
                    fn flush(&mut self) -> io::Result<()> {
                        Ok(())
                    }
                }
                edited
                    .write_to(Full(Some(fs::File::create(&path).unwrap())))
                    .unwrap_err();
                assert_ne!(fs::metadata(&path).unwrap().len(), 0);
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

#[cfg(feature = "docx")]
#[test]
fn edited_document_keeps_its_members() {
    exercise("word/word-text-structure.docx");
}

#[cfg(feature = "pptx")]
#[test]
fn edited_presentation_keeps_its_members() {
    exercise("powerpoint/powerpoint-visual-objects.pptx");
}

fn check_unsigned(fixture: &str) {
    let dir = tempfile::tempdir().unwrap();
    let path = dir.path().join(fixture);
    fs::copy(
        Path::new("../../test-data/poi/test-data/xmldsign").join(fixture),
        &path,
    )
    .unwrap();
    let File::Signed(signed) = open(&path).unwrap() else {
        panic!("expected signed fixture {fixture}")
    };
    let source = signed.unsign();
    let metadata = source
        .set("/", props! {Key::wire("title") => "Updated"})
        .unwrap();
    let changed = edit(&source, false);
    let expected = [metadata.to_bytes().unwrap(), changed.to_bytes().unwrap()];
    fs::write(&path, []).unwrap();
    for (file, bytes) in [metadata, changed].iter().zip(expected) {
        assert_eq!(file.to_bytes().unwrap(), bytes);
        file.save_as(&path).unwrap();
        assert_eq!(fs::read(&path).unwrap(), bytes);
        assert!(!open(&path).unwrap().is_signed());
        assert_ne!(edit(file, true).to_bytes().unwrap(), bytes);
    }
}

#[cfg(feature = "docx")]
#[test]
fn unsigned_document_survives_truncation() {
    check_unsigned("hello-world-signed.docx");
}

#[cfg(feature = "pptx")]
#[test]
fn unsigned_presentation_survives_truncation() {
    check_unsigned("hello-world-signed.pptx");
    check_unsigned("ms-office-2010-signed.pptx");
}

fn one_shot(fixture: &str) {
    let dir = tempfile::tempdir().unwrap();
    let path = dir.path().join("source");
    let alias = dir.path().join("alias");
    let original = fs::read(Path::new("../../test-data/microsoft-office").join(fixture)).unwrap();
    let open_once = || {
        let options = litchi_ops::OpenOptions::new().for_one_shot(&path);
        litchi_ops::open_with(&path, &options).unwrap()
    };
    fs::write(&path, &original).unwrap();
    fs::hard_link(&path, &alias).unwrap();
    let edited = edit(&open_once(), false);
    let expected = edited.to_bytes().unwrap();
    edited.save_as(&alias).unwrap();
    assert_eq!(fs::read(&alias).unwrap(), expected);
    assert_eq!(fs::read(&path).unwrap(), original);
    edit(&open_once(), false).save().unwrap();
    assert_eq!(fs::read(&path).unwrap(), expected);

    fs::write(&path, &original).unwrap();
    let source = open_once();
    let edited = edit(&source, false);
    let promoted = source
        .set("/", props! {Key::wire("title") => "One shot"})
        .unwrap();
    #[cfg(unix)]
    {
        let modified = fs::metadata(&path).unwrap().modified().unwrap();
        let mut other = original.clone();
        other[0] ^= 1;
        fs::write(&path, other).unwrap();
        fs::File::open(&path)
            .unwrap()
            .set_modified(modified)
            .unwrap();
        assert_eq!(
            edited.save_as(&alias).unwrap_err().code(),
            litchi_ops::Code::IoError
        );
        assert_eq!(fs::read(&alias).unwrap(), expected);
    }
    fs::write(&path, []).unwrap();
    for file in [edited, promoted] {
        assert_eq!(
            file.save_as(&alias).unwrap_err().code(),
            litchi_ops::Code::IoError
        );
        assert_eq!(fs::read(&alias).unwrap(), expected);
    }
}

#[cfg(feature = "docx")]
#[test]
fn one_shot_document_checks_its_source_before_rename() {
    one_shot("word/word-text-structure.docx");
}

#[cfg(feature = "pptx")]
#[test]
fn one_shot_presentation_checks_its_source_before_rename() {
    one_shot("powerpoint/powerpoint-visual-objects.pptx");
}
