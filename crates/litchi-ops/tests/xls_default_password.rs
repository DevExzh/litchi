//! A workbook encrypted with Excel's default password opens without one, as
//! in Excel and LibreOffice; one with another password stays locked.
#![cfg(all(feature = "xls", feature = "encryption"))]

use litchi_ops::{File, open, open_bytes};
use litchi_xls::{Builder, EncryptionProfile, WorkbookDefect};

fn encrypted(password: &str) -> Vec<u8> {
    let mut builder = Builder::new();
    let sheet = builder.add_worksheet("Data").unwrap();
    builder.write_string(sheet, 0, 0, "protected").unwrap();
    builder
        .set_password(password, EncryptionProfile::OfficeBinaryRc4)
        .unwrap();
    builder.set_encryption_entropy(litchi_xls::EncryptionEntropy::generate().unwrap());
    builder.build().unwrap().to_encrypted_bytes().unwrap()
}

#[test]
fn excel_default_password_opens_on_both_routes() {
    let bytes = encrypted(litchi_xls::EXCEL_DEFAULT_PASSWORD);
    let directory = tempfile::tempdir().unwrap();
    let path = directory.path().join("default.xls");
    std::fs::write(&path, &bytes).unwrap();
    for file in [open_bytes(bytes).unwrap(), open(&path).unwrap()] {
        let File::Xls(workbook) = &file else {
            panic!("expected an opened workbook, got {file:?}");
        };
        assert!(file.text().unwrap().contains("protected"));
        assert_eq!(
            workbook
                .tolerance_report()
                .unwrap()
                .count(WorkbookDefect::DefaultPassword),
            1
        );
    }
}

#[test]
fn another_password_keeps_the_workbook_locked() {
    let bytes = encrypted("secret");
    let directory = tempfile::tempdir().unwrap();
    let path = directory.path().join("secret.xls");
    std::fs::write(&path, &bytes).unwrap();
    for file in [open_bytes(bytes).unwrap(), open(&path).unwrap()] {
        assert!(matches!(file, File::Locked(_)), "{file:?}");
    }
}
