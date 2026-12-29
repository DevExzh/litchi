//! Streams beside the protected package must survive replacement of the two encryption streams.
#![cfg(feature = "ooxml")]

use std::io::Cursor;

use litchi_cfb::{OleFile, OleFileLimits, OleWriter};
use litchi_crypto::ooxml::{Error, Limits, Mode, encrypt, open, rekey};

fn outer(bytes: &[u8]) -> OleFile<Cursor<&[u8]>> {
    OleFile::open(Cursor::new(bytes), OleFileLimits::default()).unwrap()
}

fn with_entries(original: &[u8], change: impl FnOnce(&mut Vec<u8>)) -> Vec<u8> {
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
