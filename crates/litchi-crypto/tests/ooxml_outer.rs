//! Streams beside the protected package must survive replacement of the two encryption streams.
#![cfg(feature = "ooxml")]

use std::io::Cursor;

use litchi_cfb::{OleFile, OleFileLimits, OleWriter};
use litchi_crypto::ooxml::{Error, Limits, Mode, encrypt, open, rekey};

fn outer(bytes: &[u8]) -> OleFile<Cursor<&[u8]>> {
    OleFile::open(Cursor::new(bytes), OleFileLimits::default()).unwrap()
}

fn with_entries(original: &[u8], change: impl FnOnce(&mut Vec<u8>)) -> Vec<u8> {
    with_outer_entry(original, change, |_| {})
}

fn with_outer_entry(
    original: &[u8],
    change: impl FnOnce(&mut Vec<u8>),
    add: impl FnOnce(&mut OleWriter),
) -> Vec<u8> {
    let mut source = outer(original);
    let mut writer = OleWriter::new();
    let mut change = Some(change);
    for path in source.list_streams() {
        let path: Vec<_> = path.iter().map(String::as_str).collect();
        let mut bytes = source.open_stream(&path).unwrap();
        if path == ["EncryptionInfo"] {
            change.take().unwrap()(&mut bytes);
        }
        writer.create_stream_owned(&path, bytes).unwrap();
    }
    writer.set_root_state_bits(33);
    writer.set_root_clsid([11; 16]);
    writer.create_storage(&["Foo"]).unwrap();
    writer.create_storage(&["Foo", "Empty"]).unwrap();
    writer.set_storage_clsid(&["Foo"], [17; 16]).unwrap();
    writer.set_storage_metadata(&["Foo"], 7, 8, 9).unwrap();
    writer
        .create_stream_with_metadata(&["Foo", "Bar"], &[71; 5500], 3, 4, 5)
        .unwrap();
    writer
        .create_stream(&["Foo", "EncryptionInfo"], b"nested")
        .unwrap();
    writer.create_stream(&["MyData"], &[0, 255, 1]).unwrap();
    writer
        .create_stream(&["\u{5}SummaryInformation"], b"public properties")
        .unwrap();
    writer.create_stream(&["WordDocument"], &[0; 4096]).unwrap();
    add(&mut writer);
    let mut sink = Cursor::new(Vec::new());
    writer.write_to(&mut sink).unwrap();
    sink.into_inner()
}

#[test]
fn changing_password_preserves_all_siblings_and_metadata() {
    let limits = Limits::default();
    let key = std::process::id().to_string();
    for mode in [Mode::Standard, Mode::AgileAes256Sha512] {
        let input = with_entries(
            &encrypt(vec![13; 100], &key, mode, &limits).unwrap(),
            |_| {},
        );
        let next = format!("{key}-new");
        let data = rekey(input.clone(), &key, &next, &limits).unwrap();
        assert_eq!(
            open(data.clone(), &next, &limits).unwrap().bytes(),
            &[13; 100]
        );
        let mut before = outer(&input);
        let mut after = outer(&data);
        assert!(after.directory_exists(&["Foo", "Empty"]));
        for path in before.list_streams() {
            let path: Vec<_> = path.iter().map(String::as_str).collect();
            if path != ["EncryptionInfo"] && path != ["EncryptedPackage"] {
                assert_eq!(
                    after.open_stream(&path).unwrap(),
                    before.open_stream(&path).unwrap()
                );
            }
        }
        let metadata = |file: &OleFile<Cursor<&[u8]>>| {
            let root = file.root_entry().unwrap();
            let foo = file
                .list_directory_entries(&[])
                .unwrap()
                .into_iter()
                .find(|e| e.name == "Foo")
                .unwrap();
            let bar = file
                .list_directory_entries(&["Foo"])
                .unwrap()
                .into_iter()
                .find(|e| e.name == "Bar")
                .unwrap();
            (
                root.clsid.clone(),
                root.state_bits,
                foo.clsid.clone(),
                foo.state_bits,
                foo.creation_time,
                foo.modified_time,
                bar.state_bits,
                bar.creation_time,
                bar.modified_time,
            )
        };
        assert_eq!(metadata(&before), metadata(&after));
    }
}

#[test]
fn unsupported_key_encryptors_are_named_in_either_order() {
    let limits = Limits::default();
    let key = std::process::id().to_string();
    let source = encrypt(vec![13; 100], &key, Mode::Agile, &limits).unwrap();
    for kind in ["certificate", "unrecognized"] {
        for anchor in ["<keyEncryptor ", "</keyEncryptors>"] {
            let input = with_entries(&source, |info| {
                let xml = std::str::from_utf8(&info[8..]).unwrap();
                let at = xml.find(anchor).unwrap() + 8;
                let element = format!(
                    r#"<keyEncryptor uri="http://schemas.microsoft.com/office/2006/keyEncryptor/{kind}"/>"#
                );
                info.splice(at..at, element.bytes());
            });
            let error = open(input, &key, &limits).unwrap_err();
            assert!(
                matches!(&error, Error::Unsupported(message) if message.contains(kind)),
                "{kind} at {anchor} did not identify the unsupported encryptor"
            );
        }
    }
}

#[test]
fn unrepresentable_entry_is_refused_by_name_before_rekeying() {
    let limits = Limits::default();
    let key = std::process::id().to_string();
    let mut input = with_entries(
        &encrypt(vec![13; 100], &key, Mode::Standard, &limits).unwrap(),
        |_| {},
    );
    // A reader may accept a legacy directory name that a CFB writer cannot create.
    let at = input
        .windows(12)
        .position(|w| w == b"M\0y\0D\0a\0t\0a\0")
        .unwrap();
    input[at + 2] = b'!';
    assert!(open(input.clone(), &key, &limits).is_ok());
    let Err(error) = rekey(input, &key, &key, &limits) else {
        panic!("the invalid outer name was silently removed");
    };
    assert!(error.to_string().contains("M!Data"));
}

#[test]
fn outer_entries_with_unwritable_directory_fields_are_named() {
    let limits = Limits::default();
    let key = std::process::id().to_string();
    let source = with_entries(
        &encrypt(vec![13; 100], &key, Mode::Standard, &limits).unwrap(),
        |_| {},
    );
    for (name, field) in [
        ("MyData", 80),     // stream class ID
        ("MyData", 76),     // stream child link
        ("Foo", 120),       // storage size
        ("Root Entry", 68), // root sibling link
    ] {
        let mut bytes = source.clone();
        let prefix: Vec<_> = name.encode_utf16().flat_map(u16::to_le_bytes).collect();
        let entry = bytes
            .chunks_exact_mut(128)
            .find(|e| e.starts_with(&prefix))
            .unwrap();
        entry[field] ^= 1;
        assert!(open(bytes.clone(), &key, &limits).is_ok());
        let Err(error) = rekey(bytes, &key, &key, &limits) else {
            panic!("the outer directory field at {name} + {field} was silently reset");
        };
        assert!(error.to_string().contains(name));
    }
}

#[test]
fn compatibility_only_supplies_a_graph_when_the_storage_is_absent() {
    let key = std::process::id().to_string();
    let limits = Limits {
        allow_missing_data_spaces: true,
        ..Limits::default()
    };
    let bytes = encrypt(vec![7; 128], &key, Mode::Standard, &limits).unwrap();
    let profile = open(bytes.clone(), &key, &limits)
        .unwrap()
        .profile()
        .unwrap();
    let mut ole = outer(&bytes);
    for present in [false, true] {
        let mut writer = OleWriter::new();
        for stream in ["EncryptionInfo", "EncryptedPackage"] {
            writer
                .create_stream_owned(&[stream], ole.open_stream(&[stream]).unwrap())
                .unwrap();
        }
        if present {
            writer
                .create_storage(&[litchi_crypto::spaces::STORAGE])
                .unwrap();
        }
        writer.create_stream(&["MyData"], b"keep").unwrap();
        let mut sink = Cursor::new(Vec::new());
        writer.write_to(&mut sink).unwrap();
        let result = profile.encrypt_preserving(vec![9; 128], &key, &limits, sink.get_ref());
        if present {
            assert!(
                result.is_err(),
                "an invalid DataSpaces graph cannot be reused"
            );
        } else {
            let saved = result.unwrap();
            assert_eq!(outer(&saved).open_stream(&["MyData"]).unwrap(), b"keep");
            assert_eq!(
                open(saved, &key, &Limits::default()).unwrap().bytes(),
                &[9; 128]
            );
        }
    }
}

#[test]
fn custom_xml_is_refused_by_outer_storage_without_parsing_items() {
    use litchi_ole_common::custom_xml::{
        MODIFIED_PROMOTION_STORAGE, REDUNDANT_PROMOTION_STORAGE, STORE_STORAGE,
    };

    let limits = Limits::default();
    let key = std::process::id().to_string();
    let source = encrypt(vec![13; 100], &key, Mode::Standard, &limits).unwrap();
    for name in [
        STORE_STORAGE,
        MODIFIED_PROMOTION_STORAGE,
        REDUNDANT_PROMOTION_STORAGE,
    ] {
        let bytes = with_outer_entry(
            &source,
            |_| {},
            |writer| {
                writer.create_storage(&[name]).unwrap();
                if name == STORE_STORAGE {
                    writer.create_stream(&[name, "Invalid"], b"<").unwrap();
                }
            },
        );
        let error = open(bytes, &key, &limits).unwrap_err();
        assert!(matches!(error, Error::Unsupported(message) if message.contains(name)));
    }
    let bytes = with_outer_entry(
        &source,
        |_| {},
        |writer| {
            writer.create_storage(&["Foo", STORE_STORAGE]).unwrap();
        },
    );
    assert!(open(bytes, &key, &limits).is_ok());
}

#[test]
fn sensitivity_labels_are_named_before_xml_or_rights_management_validation() {
    use litchi_crypto::ooxml::{Kind, inspect, open_encrypted};
    use litchi_crypto::{labels, spaces};

    let limits = Limits::default();
    let key = std::process::id().to_string();
    let source = encrypt(vec![13; 100], &key, Mode::Standard, &limits).unwrap();
    let profile = open(source.clone(), &key, &limits)
        .unwrap()
        .profile()
        .unwrap();
    let label = format!(
        concat!(
            r#"<?xml version="1.0" encoding="utf-8"?><labelList xmlns="{}">"#,
            r#"<label id="aaaaaaaa-bbbb-cccc-dddd-eeeeeeeeeeee" enabled="1" method="Standard" "#,
            r#"siteId="12345678-1234-5678-90ab-1234567890ab" contentBits="8" removed="0"/></labelList>"#,
        ),
        labels::NAMESPACE
    );
    labels::parse(label.as_bytes(), &labels::Limits::default()).unwrap();
    for contents in [label.as_bytes(), b"<"] {
        let bytes = with_outer_entry(
            &source,
            |_| {},
            |writer| {
                writer
                    .create_stream(&[spaces::STORAGE, "TransformInfo", "LabelInfo"], contents)
                    .unwrap();
            },
        );
        assert_eq!(
            inspect(&bytes, &limits).unwrap(),
            Kind::Encrypted(Mode::Standard)
        );
        for error in [
            open_encrypted(&bytes, &key, &limits).unwrap_err(),
            profile
                .encrypt_preserving(vec![8; 100], &key, &limits, &bytes)
                .unwrap_err(),
        ] {
            assert!(matches!(error, Error::Unsupported(message)
                if message.contains("sensitivity labels") && message.contains("saving") && message.contains("Office")));
        }
    }
}
