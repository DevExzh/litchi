//! A workbook encrypted with Excel's default password opens without one, as
//! in Excel and LibreOffice; one with another password stays locked.
#![cfg(all(feature = "xls", feature = "encryption"))]

use litchi_ops::{File, open, open_bytes};
use litchi_xls::{Builder, EncryptionProfile, WorkbookDefect};

fn encrypted(password: &str) -> Vec<u8> {
    encrypted_with(password, EncryptionProfile::OfficeBinaryRc4)
}

fn encrypted_with(password: &str, profile: EncryptionProfile) -> Vec<u8> {
    let mut builder = Builder::new();
    let sheet = builder.add_worksheet("Data").unwrap();
    builder.write_string(sheet, 0, 0, "protected").unwrap();
    if profile == EncryptionProfile::XorObfuscation {
        builder
            .set_xor_obfuscation_password(
                password,
                litchi_xls::WeakEncryptionPolicy::allow_xor_obfuscation(),
            )
            .unwrap();
    } else {
        builder.set_password(password, profile).unwrap();
    }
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

/// XOR obfuscation's 16-bit verifier can accept the default password for
/// another one; the records it then decrypts do not parse. Such a workbook
/// stays locked rather than failing to open.
#[test]
fn a_default_password_that_verifies_but_does_not_decrypt_keeps_the_workbook_locked() {
    let mut bytes = encrypted_with(
        litchi_xls::EXCEL_DEFAULT_PASSWORD,
        EncryptionProfile::XorObfuscation,
    );
    // Record headers are not obfuscated: find BoundSheet8 ("Data", 10 bytes)
    // and spoil its name length, which is.
    let at = bytes
        .windows(4)
        .position(|window| window == [0x85, 0x00, 0x0C, 0x00])
        .expect("a BoundSheet8 record");
    bytes[at + 4 + 6] ^= 0xFF;
    let directory = tempfile::tempdir().unwrap();
    let path = directory.path().join("collision.xls");
    std::fs::write(&path, &bytes).unwrap();
    for file in [open_bytes(bytes).unwrap(), open(&path).unwrap()] {
        let File::Locked(locked) = file else {
            panic!("expected a locked workbook, got {file:?}");
        };
        // The default password verifies, yet the workbook does not read.
        assert!(
            locked
                .unlock(litchi_ops::Password::new(
                    litchi_xls::EXCEL_DEFAULT_PASSWORD.to_owned()
                ))
                .is_err()
        );
    }
}
