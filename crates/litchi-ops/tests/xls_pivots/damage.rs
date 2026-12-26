//! A broken BIFF detail must not turn into a plausible pivot setting.
use litchi_ops::File;
use std::io::Cursor;

fn damaged(mut patch: impl FnMut(u16, &mut [u8], &mut [u8]) -> bool) -> File {
    let bytes =
        include_bytes!("../../../../test-data/microsoft-office/excel/excel-pivot-controls.xls");
    let mut ole =
        litchi_cfb::OleFile::open(Cursor::new(bytes.as_slice()), Default::default()).unwrap();
    let mut output = litchi_cfb::OleWriter::new();
    let mut patched = false;
    for path in ole.list_streams() {
        let names: Vec<_> = path.iter().map(String::as_str).collect();
        let mut data = ole.open_stream(&names).unwrap();
        if names == ["Workbook"] {
            let mut records = data.as_mut_slice();
            while records.len() >= 4 {
                let (header, rest) = records.split_at_mut(4);
                let kind = u16::from_le_bytes([header[0], header[1]]);
                let length = usize::from(u16::from_le_bytes([header[2], header[3]]));
                let (body, next) = rest.split_at_mut(length);
                if patch(kind, header, body) {
                    patched = true;
                    break;
                }
                records = next;
            }
        }
        output.create_stream(&names, &data).unwrap();
    }
    assert!(patched);
    let mut bytes = Cursor::new(Vec::new());
    output.write_to(&mut bytes).unwrap();
    litchi_ops::open_bytes(bytes.into_inner()).unwrap()
}

fn check(file: File, missing: &[&str]) {
    let node = file.get("/sheet[2]/pivottable[1]").unwrap();
    let props: Vec<_> = node
        .view()
        .format()
        .unwrap()
        .map(|p| p.key().to_owned())
        .collect();
    for key in missing {
        assert!(!props.iter().any(|k| k == key), "{key} in {props:?}");
    }
    assert_eq!(
        file.query(r#"pivot[rows="Region"][dataFieldCount=1]"#)
            .unwrap()
            .count(),
        1
    );
}

#[test]
fn unreadable_style_omits_the_whole_style() {
    let file = damaged(|kind, _, d| {
        if kind != 0x864 || d.get(4..6) != Some(&[0, 0x1e]) {
            return false;
        }
        d[14] = 127;
        true
    });
    check(
        file,
        &[
            "style",
            "showRowHeaders",
            "showColHeaders",
            "showRowStripes",
            "showColStripes",
            "showLastColumn",
        ],
    );
}

#[test]
fn unknown_aggregation_omits_values() {
    let file = damaged(|kind, _, d| {
        if kind != 0xc5 {
            return false;
        }
        d[2..4].copy_from_slice(&0x0200u16.to_le_bytes());
        true
    });
    check(file, &["values"]);
}

#[test]
fn a_truncated_layout_does_not_imply_classic_layout() {
    let file = damaged(|kind, header, d| {
        if kind != 0x864 || d.get(4..6) != Some(&[0, 0x19]) {
            return false;
        }
        // Keep the BIFF stream length stable with a reserved frame.
        header[2..4].copy_from_slice(&6u16.to_le_bytes());
        d[6..].copy_from_slice(&[0xff, 0x0f, 2, 0, 0, 0]);
        true
    });
    check(file, &["layout"]);
}
