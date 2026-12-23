//! Distinguish encrypted ODF content from malformed XML at package open.

use litchi_core::FileFormat;
use litchi_odf_common::constants;

fn protected(format: FileFormat, mime: &str, entry: &str) {
    let manifest = format!(
        r#"<m:manifest xmlns:m="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0">
        <m:file-entry m:full-path="{entry}" m:media-type="{mime}" m:size="8">
            <m:encryption-data>
                <m:algorithm m:algorithm-name="http://www.w3.org/2009/xmlenc11#aes256-gcm" m:initialisation-vector="AAAAAAAAAAAAAAAA"/>
                <m:start-key-generation m:start-key-generation-name="SHA1" m:key-size="20"/>
                <m:key-derivation m:key-derivation-name="PBKDF2" m:salt="AQ==" m:iteration-count="1000" m:key-size="32"/>
            </m:encryption-data>
        </m:file-entry>
    </m:manifest>"#
    );
    let bytes = super::zip(&[
        ("mimetype", mime.as_bytes()),
        ("META-INF/manifest.xml", manifest.as_bytes()),
        (entry, b"ciphertext"),
    ]);
    #[cfg(any(unix, windows))]
    let temporary = crate::tests::temporary_with(
        &bytes,
        &format!(
            ".{}",
            constants::get_extension_from_mime_type(mime).unwrap()
        ),
    );
    #[cfg(feature = "odf-encryption")]
    if entry == "encrypted-package" {
        let owner =
            litchi_odf_common::OwnedPackage::from_bytes_with_password(bytes.clone(), "pw").unwrap();
        for error in [
            owner.package().err().unwrap(),
            #[cfg(any(unix, windows))]
            litchi_odf_common::SourceBackedPackage::from_path_with_password(temporary.path(), "pw")
                .err()
                .unwrap(),
        ] {
            let litchi_core::Error::Refused(reason) = error else {
                panic!("expected a typed package refusal, got {error}");
            };
            assert_eq!(
                reason.kind(),
                litchi_core::edit::RefusalKind::UnsupportedOperation
            );
            assert!(reason.reason().contains(entry));
            assert!(!reason.reason().contains("password"));
        }
    }
    for result in [
        crate::open_bytes(bytes),
        #[cfg(any(unix, windows))]
        crate::open(temporary.path()),
    ] {
        let error = result.expect_err("encrypted ODF requires decryption");
        assert_eq!(error.format(), Some(format), "{error}");
        if cfg!(feature = "odf-encryption") {
            assert_eq!(error.code(), crate::Code::DocumentProtected, "{error}");
            assert!(error.message().contains("password"), "{error}");
            assert!(error.message().contains(entry), "{error}");
        } else {
            assert_eq!(error.code(), crate::Code::UnsupportedCapability, "{error}");
            assert!(error.message().contains("`encryption`"), "{error}");
        }
        assert!(error.message().starts_with("ODF open refused"), "{error}");
    }
}

#[cfg(feature = "ods")]
#[test]
fn encrypted_ods_content_names_the_entry() {
    protected(FileFormat::Ods, constants::ODF_SPREADSHEET, "content.xml");
}

#[test]
fn encrypted_package_is_protected_before_looking_up_content() {
    #[cfg(feature = "ods")]
    protected(
        FileFormat::Ods,
        constants::ODF_SPREADSHEET,
        "encrypted-package",
    );
    #[cfg(feature = "odt")]
    protected(FileFormat::Odt, constants::ODF_TEXT, "encrypted-package");
    #[cfg(feature = "odp")]
    protected(
        FileFormat::Odp,
        constants::ODF_PRESENTATION,
        "encrypted-package",
    );
    #[cfg(feature = "odg")]
    protected(FileFormat::Odg, constants::ODF_DRAWING, "encrypted-package");
}
