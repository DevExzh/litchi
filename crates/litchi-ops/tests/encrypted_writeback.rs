//! Office-authored envelopes exercise the same command channel as plain OPC.
#![cfg(all(
    feature = "encryption",
    feature = "docx",
    feature = "pptx",
    feature = "xlsx",
    feature = "xlsb"
))]

use std::path::Path;

use litchi_crypto::ooxml::{Limits, open as decrypt};
use litchi_ops::{BatchMode, Code, File, Password, SaveOptions, SaveTo, batch, open_bytes};

fn unlock(bytes: Vec<u8>, password: &str) -> File {
    let File::Locked(locked) = open_bytes(bytes).unwrap() else {
        panic!("expected a password-protected document");
    };
    locked.unlock(Password::new(password.into())).unwrap()
}

#[test]
fn office_passwords_survive_batches_and_exact_undo() {
    let directory = tempfile::tempdir().unwrap();
    for (app, ext, password) in [
        ("word", "docx", "Office42!"),
        ("excel", "xlsx", "OfficeFixture42!"),
        ("excel", "xlsb", "OfficeFixture42!"),
        ("powerpoint", "pptx", "OfficeFixture42!"),
    ] {
        let source = Path::new(env!("CARGO_MANIFEST_DIR")).join(format!(
            "../../test-data/microsoft-office/{app}/{app}-encrypted.{ext}"
        ));
        let original = std::fs::read(source).unwrap();
        let profile = decrypt(original.clone(), password, &Limits::default())
            .unwrap()
            .profile();
        let file = unlock(original.clone(), password);
        #[cfg(feature = "conversion")]
        {
            let target = directory.path().join("converted.xlsx");
            assert_eq!(
                file.export(&target).unwrap_err().code(),
                Code::DocumentProtected
            );
            assert!(!target.exists());
        }
        let dump = serde_json::to_string(&file.dump().unwrap()).unwrap();
        assert!(!dump.contains(password));
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let commands = batch::from_bytes(
                br#"[
                {"command":"set","path":"/metadata","props":{"title":"First"}},
                {"command":"set","path":"/metadata","props":{"title":"Final"}}
            ]"#,
                &batch::SourceLimits::default(),
            )
            .unwrap();
            let commit = file.batch(commands, mode).unwrap();
            assert!(commit.diagnostics().changed());
            assert!(!format!("{file:?} {commit:?}").contains(password));
            let mut saved = Vec::new();
            commit.file().write_to(&mut saved).unwrap();
            let reopened = unlock(saved.clone(), password);
            let package = decrypt(saved, password, &Limits::default()).unwrap();
            assert_eq!(package.profile(), profile);
            let clear = open_bytes(package.into_bytes()).unwrap();
            assert_eq!(
                clear.metadata().unwrap().unwrap().title.as_deref(),
                Some("Final"),
                "{ext}"
            );
            let undone = commit.patch().inverse().apply(commit.file()).unwrap();
            assert_eq!(undone.to_bytes().unwrap(), original);
            let undone = commit.patch().inverse().apply(&reopened).unwrap();
            assert_eq!(undone.to_bytes().unwrap(), original);
        }
        let target = directory.path().join(format!("copy.{ext}"));
        let options = SaveOptions::new().reencrypt(Password::new("replacement".into()));
        file.save_with(SaveTo::Path(&target), &options).unwrap();
        let saved = std::fs::read(&target).unwrap();
        let package = decrypt(saved.clone(), "replacement", &Limits::default()).unwrap();
        assert_eq!(profile, package.profile());
        assert!(decrypt(saved.clone(), password, &Limits::default()).is_err());
        let error = file
            .save_with(SaveTo::Path(&target), &options.remove_password())
            .unwrap_err();
        assert_eq!(error.code(), Code::InvalidArgument);
        assert_eq!(std::fs::read(&target).unwrap(), saved);
        file.save_with(SaveTo::Path(&target), &SaveOptions::new().remove_password())
            .unwrap();
        assert_eq!(std::fs::read(&target).unwrap(), package.into_bytes());
        assert_eq!(file.to_bytes().unwrap(), original);
    }
}

#[test]
fn word_compatibility_stream_survives_an_edit_and_password_change() {
    use litchi_cfb::{OleFile, OleFileLimits};
    use std::io::Cursor;

    let dir = Path::new(env!("CARGO_MANIFEST_DIR"))
        .join("../../test-data/libreoffice-core/sw/qa/extras/ooxmlexport/data");
    let source = std::fs::read_dir(dir)
        .unwrap()
        .flatten()
        .map(|e| e.path())
        .find(|p| {
            p.file_stem()
                .unwrap()
                .to_string_lossy()
                .starts_with("Encrypted_MSO2007_")
        })
        .unwrap();
    let key = source
        .file_stem()
        .unwrap()
        .to_str()
        .unwrap()
        .rsplit('_')
        .next()
        .unwrap();
    let original = std::fs::read(&source).unwrap();
    let stream = |bytes: &[u8]| {
        OleFile::open(Cursor::new(bytes), OleFileLimits::default())
            .unwrap()
            .open_stream(&["WordDocument"])
            .expect("Word compatibility stream")
    };
    let expected = stream(&original);
    let edited = unlock(original, key)
        .set(
            "/metadata",
            litchi_ops::Props::from_wire([("title", "Revised")]),
        )
        .unwrap();
    let saved = edited.to_bytes().unwrap();
    assert_eq!(stream(&saved), expected);
    let directory = tempfile::tempdir().unwrap();
    let target = directory.path().join("changed.docx");
    let next = std::process::id().to_string();
    edited
        .save_with(
            SaveTo::Path(&target),
            &SaveOptions::new().reencrypt(Password::new(next.clone())),
        )
        .unwrap();
    let copy = std::fs::read(target).unwrap();
    assert_eq!(stream(&copy), expected);
    assert_eq!(
        unlock(copy, &next)
            .metadata()
            .unwrap()
            .unwrap()
            .title
            .as_deref(),
        Some("Revised")
    );
}
