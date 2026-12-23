use super::{NewNode, PNG, fixture, prop, props, reopen, stream, workbook};
use litchi_ops::{BatchMode, Key};

const FIRST: &str = "/Sheet1/picture[1]";
const SECOND: &str = "/Sheet1/picture[2]";
const LINK: &str = "https://example.org/diagram?a=1&b=2";

#[test]
fn crop_and_links_belong_to_one_frame() {
    let image = || NewNode::wire("picture").prop(Key::wire("src"), PNG);
    let file = workbook()
        .add(
            "/Sheet1",
            image()
                .prop(Key::wire("crop.l"), "12.5%")
                .prop(Key::wire("cropTop"), "2")
                .prop(Key::wire("cropRight"), "3")
                .prop(Key::wire("hyperlink"), LINK),
        )
        .unwrap()
        .file;
    let file = file.add("/Sheet1", image()).unwrap().file;
    for eager in [false, true] {
        let file = reopen(&file, eager);
        let before = file.to_bytes().unwrap();
        for (key, value) in [
            ("crop", "12.5,2,3,0"),
            ("cropLeft", "12.5"),
            ("cropTop", "2"),
            ("cropRight", "3"),
            ("cropBottom", "0"),
            ("hyperlink", LINK),
        ] {
            assert_eq!(prop(&file, FIRST, key).as_deref(), Some(value), "{key}");
            assert_eq!(prop(&file, SECOND, key), None);
            let same = file.set(FIRST, props! { Key::wire(key) => value }).unwrap();
            assert_eq!(same.to_bytes().unwrap(), before, "{key}");
        }
        assert_eq!(file.query("picture[cropLeft=12.5]").unwrap().count(), 1);
        let tx = file
            .edit(|edit| {
                edit.set(
                    FIRST,
                    props! {
                        Key::wire("srcRect") => "r=4,b=-1.25%",
                        Key::wire("hyperlink") => "https://example.org/new",
                        Key::wire("alt") => "diagram"
                    },
                )
            })
            .unwrap();
        assert_eq!(
            tx.patch()
                .inverse()
                .apply(tx.file())
                .unwrap()
                .to_bytes()
                .unwrap(),
            before
        );
        let after = reopen(tx.file(), eager);
        assert_eq!(
            prop(&after, FIRST, "crop").as_deref(),
            Some("12.5,2,4,-1.25")
        );
        assert_eq!(
            prop(&after, FIRST, "hyperlink").as_deref(),
            Some("https://example.org/new")
        );
        assert_eq!(prop(&after, FIRST, "alt").as_deref(), Some("diagram"));
        assert_eq!(
            drawing_records(&stream(&file), 0xeb, true),
            drawing_records(&stream(&after), 0xeb, true)
        );
        let dump = after.dump().unwrap();
        let replay = workbook().batch(dump.items(), BatchMode::Atomic).unwrap();
        assert_eq!(replay.file().dump().unwrap().items(), dump.items());
        assert_eq!(
            prop(replay.file(), FIRST, "crop").as_deref(),
            Some("12.5,2,4,-1.25")
        );
        let cleared = after
            .set(
                FIRST,
                props! {
                    Key::wire("hyperlink") => "none", Key::wire("crop") => "0"
                },
            )
            .unwrap();
        for key in ["hyperlink", "crop"] {
            assert_eq!(prop(&cleared, FIRST, key), None);
        }
        let updated = cleared
            .set(FIRST, props! { Key::wire("srcRect") => "5,6" })
            .unwrap();
        assert_eq!(prop(&updated, FIRST, "crop").as_deref(), Some("6,5,6,5"));
    }
}

#[test]
fn invalid_picture_assignments_are_atomic() {
    let file = workbook()
        .add(
            "/Sheet1",
            NewNode::wire("picture")
                .prop(Key::wire("src"), PNG)
                .prop(Key::wire("crop.r"), "5"),
        )
        .unwrap()
        .file;
    let before = file.to_bytes().unwrap();
    for props in [
        props! { Key::wire("crop.l") => "96", Key::wire("crop.r") => "0" },
        props! { Key::wire("crop.r") => "0", Key::wire("crop.l") => "96" },
    ] {
        let result = file.set(FIRST, props.clone()).unwrap();
        assert_eq!(prop(&result, FIRST, "crop").as_deref(), Some("96,0,0,0"));
        let repeated = result.set(FIRST, props).unwrap();
        assert_eq!(result.to_bytes().unwrap(), repeated.to_bytes().unwrap());
    }
    for bad in [
        props! { Key::wire("cropLeft") => "4", Key::wire("crop.l") => "4" },
        props! { Key::wire("srcRect") => "1", Key::wire("crop.t") => "2" },
        props! { Key::wire("crop.t") => "2", Key::wire("srcRect") => "1" },
        props! { Key::wire("crop.l") => "95", Key::wire("name") => "unchanged" },
        props! { Key::wire("crop.b") => "-9999999%", Key::wire("name") => "unchanged" },
        props! { Key::wire("crop") => "t=3,T=4", Key::wire("name") => "unchanged" },
        props! { Key::wire("crop") => "1,2,3", Key::wire("name") => "unchanged" },
        props! { Key::wire("alt") => "changed", Key::wire("crop.t") => "NaN" },
        props! { Key::wire("hyperlink") => LINK, Key::wire("hyperlink") => "" },
        props! { Key::wire("hyperlink") => "#Sheet1!A1", Key::wire("name") => "unchanged" },
        props! { Key::wire("hyperlink") => "file:///local", Key::wire("name") => "unchanged" },
    ] {
        assert!(file.set(FIRST, bad).is_err());
    }
    assert_eq!(file.to_bytes().unwrap(), before);
}

#[test]
fn native_picture_keeps_opaque_complex_flags_and_shared_store() {
    let file = fixture("SimpleWithImages.xls");
    let before = stream(&file);
    let file = file
        .set(
            "/sheet[1]/picture[1]",
            props! {
                Key::wire("crop.l") => "10%", Key::wire("hyperlink") => LINK
            },
        )
        .unwrap();
    let after = stream(&file);
    let store = |bytes: &[u8]| drawing_records(bytes, 0xeb, true);
    assert!(store(&before).len() > 8224);
    assert_eq!(store(&before), store(&after));
    for bytes in [&before, &after] {
        assert!(bytes.windows(6).any(|p| p == [5, 0xc1, 12, 0, 0, 0]));
        assert!(bytes.windows(12).any(|p| p == b"c\0l\0o\0c\0k\0\0\0"));
    }
    assert_eq!(prop(&file, "/sheet[1]/picture[2]", "crop"), None);
}

#[test]
fn continued_frame_keeps_its_tertiary_payload() {
    let source =
        include_bytes!("../../../../test-data/microsoft-office/excel/excel-chart-families.xls");
    let file = litchi_ops::open_bytes(source.to_vec()).unwrap();
    let path = "/sheet[8]/picture[1]";
    let before = stream(&file);
    let changed = file
        .set(
            path,
            props! { Key::wire("cropLeft") => "7%", Key::wire("hyperlink") => LINK },
        )
        .unwrap();
    let after = stream(&changed);
    // The drawing contains a packaged alternative image (metroBlob).
    let payload = |bytes: &[u8]| {
        let data = drawing_records(bytes, 0xec, false);
        let start = data.windows(4).position(|w| w == b"PK\x03\x04").unwrap();
        let end = data.windows(4).position(|w| w == b"PK\x05\x06").unwrap() + 22;
        data[start..end].to_vec()
    };
    assert_eq!(payload(&before), payload(&after));
    let reopened = reopen(&changed, true);
    assert_eq!(prop(&reopened, path, "cropLeft").as_deref(), Some("7"));
    assert_eq!(prop(&reopened, path, "hyperlink").as_deref(), Some(LINK));
}

fn drawing_records(bytes: &[u8], kind: u16, headers: bool) -> Vec<u8> {
    let mut data = Vec::new();
    let mut drawing = false;
    for record in litchi_biff::Records::new(bytes, Default::default()).unwrap() {
        let record = record.unwrap();
        if record.kind().get() != 0x3c {
            drawing = record.kind().get() == kind;
        }
        if drawing {
            data.extend_from_slice(if headers {
                record.encoded()
            } else {
                record.payload()
            });
        }
    }
    data
}
