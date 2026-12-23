use super::{FRAME, PNG, image, shared, source, wire_entries};
use base64::Engine as _;
use litchi_ops::{
    Code, File,
    batch::{self, Options, Unsupported},
};

fn uri(data: &[u8]) -> String {
    format!(
        "src=data:image/png;base64,{}",
        base64::engine::general_purpose::STANDARD.encode(data)
    )
}

#[test]
fn malformed_replacements_cannot_publish_another_change() {
    let file = shared();
    let original = file.to_bytes().unwrap();
    let mut bad_crc = PNG.to_vec();
    bad_crc[30] ^= 1;
    let mut bmp = [0u8; 62];
    bmp[..2].copy_from_slice(b"BM");
    for data in [
        &PNG[..30],
        &PNG[..PNG.len() - 12],
        &bad_crc,
        b"\xff\xd8\xffgarbage\xff\xd9",
        &bmp,
        b"II*\0",
        b"MM\0*\xff\xff\xff\xff",
    ] {
        let assignment = uri(data);
        let err = file
            .set(
                FRAME,
                wire_entries(&["name=Invalid", assignment.as_str()][..]),
            )
            .unwrap_err();
        assert_eq!(err.code(), Code::InvalidValue);
        assert_eq!(err.property_wire(), Some("src"));
        assert!(err.message().contains("picture"));
        assert!(file.to_bytes().unwrap() == original);
    }
}

#[test]
fn unsupported_image_or_frame_skips_only_the_requested_key() {
    let ole = litchi_ops::open_bytes(
        include_bytes!("../../../../test-data/ole/ppt/graph-freeform.ppt").to_vec(),
    )
    .unwrap();
    let plain = shared();
    let valid = source();
    for (file, key, value) in [
        (&plain, "src", "data:image/gif;base64,R0lGODlh"),
        (&plain, "path", "data:image/gif;base64,R0lGODlh"),
        (&ole, "src", &valid[4..]),
        (&ole, "PaTh", &valid[4..]),
        (&plain, "PATH", "data:image/gif;base64,R0lGODlh"),
        (&plain, "OpAcItY", "50%"),
    ] {
        let mut item = litchi_ops::BatchItem::new("set");
        item.path = Some(FRAME.into());
        item.props = Some(
            litchi_ops::Props::new()
                .with(litchi_ops::Key::wire(key), value)
                .with(litchi_ops::Key::wire("name"), "Changed"),
        );
        let err = file.apply(&item).unwrap_err();
        assert_eq!(err.code(), Code::UnsupportedProperty);
        assert_eq!(err.property_wire(), Some(key));
        let result = file
            .apply_with(item, &Options::new().unsupported(Unsupported::Warn))
            .unwrap();
        assert_eq!(result.value().warnings.len(), 1);
        assert_eq!(result.value().warnings[0].property_wire(), Some(key));
        assert_eq!(
            result
                .file()
                .get(FRAME)
                .unwrap()
                .as_ppt()
                .unwrap()
                .shape_name(),
            Some("Changed")
        );
    }
}

#[test]
fn invalid_source_in_a_run_names_its_item() {
    let file = shared();
    let json = format!(
        r#"[{{"command":"set","path":"{FRAME}","props":{{"src":"{}"}}}},
           {{"command":"set","path":"/slide[2]/picture[1]","props":{{"src":"data:image/tiff;base64,SUkqAA=="}}}}]"#,
        &source()[4..]
    );
    let items = batch::from_bytes(json.as_bytes(), &batch::SourceLimits::default()).unwrap();
    let error = file
        .batch_with(&items, &Options::new().unsupported(Unsupported::Warn))
        .unwrap_err();
    assert_eq!(error.item(), Some(1));
    assert_eq!(error.property_wire(), Some("src"));
}

#[test]
fn restoring_an_image_reuses_its_vacant_or_shared_slot() {
    fn slots(file: &File) -> u16 {
        let pkg = litchi_ppt::Package::from_bytes(&file.to_bytes().unwrap()).unwrap();
        pkg.presentation()
            .unwrap()
            .image_store()
            .unwrap()
            .unwrap()
            .len()
    }
    let input = shared();
    let old = uri(&image(&input, FRAME));
    let new = source();
    let mut file = input.set(FRAME, wire_entries(&[new.as_str()][..])).unwrap();
    for value in [&old, &new, &old, &new] {
        file = file
            .set(FRAME, wire_entries(&[value.as_str()][..]))
            .unwrap();
        assert_eq!(slots(&file), slots(&input) + 1);
    }
    assert_eq!(image(&file, FRAME), PNG);
}

#[test]
fn picture_batch_keeps_every_assignment_on_its_frame() {
    let file = shared();
    let src = source();
    let other = "/slide[1]/picture[2]";
    let apply = |file: &File| {
        file.edit(|edit| {
            edit.set(FRAME, wire_entries(&["name=First", &*src][..]))?;
            edit.set(other, wire_entries(&[&*src, "name=Other"][..]))
        })
        .unwrap()
    };
    let updated = apply(&file);
    for (path, name) in [(FRAME, "First"), (other, "Other")] {
        assert_eq!(image(updated.file(), path), PNG);
        assert_eq!(
            updated
                .file()
                .get(path)
                .unwrap()
                .as_ppt()
                .unwrap()
                .shape_name(),
            Some(name)
        );
    }
    assert!(apply(updated.file()).patch().is_noop());
    let renamed = updated
        .file()
        .edit(|edit| edit.set(FRAME, wire_entries(&[&*src, "name=Changed"][..])))
        .unwrap();
    assert_eq!(
        renamed
            .file()
            .get(FRAME)
            .unwrap()
            .as_ppt()
            .unwrap()
            .shape_name(),
        Some("Changed")
    );
    assert!(
        updated
            .patch()
            .inverse()
            .apply(updated.file())
            .unwrap()
            .to_bytes()
            .unwrap()
            == file.to_bytes().unwrap()
    );
}

#[test]
fn complete_images_can_have_trailers_and_unspecified_bmp_file_size() {
    let file = shared();
    let mut png = PNG.to_vec();
    png.extend_from_slice(&[0, 0]);
    let mut jpg = include_bytes!("../../../../test-data/images/jpg/abstract1.jpg").to_vec();
    jpg.extend_from_slice(b"camera trailer");
    let mut bmp = vec![0; 58];
    bmp[..2].copy_from_slice(b"BM");
    bmp[10] = 54;
    bmp[14] = 40;
    bmp[18] = 1;
    bmp[22] = 1;
    bmp[26] = 1;
    bmp[28] = 24;
    bmp[54] = 255;
    assert!(
        file.set(FRAME, wire_entries(&[uri(&bmp[..57]).as_str()][..]))
            .is_err()
    );
    for (data, skip) in [(&png, 0), (&jpg, 0), (&bmp, 14)] {
        let property = uri(data);
        let fields = [property.as_str()];
        let edited = file.set(FRAME, wire_entries(&fields[..])).unwrap();
        assert_eq!(image(&edited, FRAME), data[skip..]);
        assert!(
            edited
                .set(FRAME, wire_entries(&fields[..]))
                .unwrap()
                .to_bytes()
                .unwrap()
                == edited.to_bytes().unwrap()
        );
    }
}
