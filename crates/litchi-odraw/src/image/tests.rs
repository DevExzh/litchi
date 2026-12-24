use super::LimitKind;
use super::*;
use crate::Error;

fn record(version: u8, instance: u16, kind: u16, body: &[u8]) -> Vec<u8> {
    let mut bytes = Vec::with_capacity(8 + body.len());
    bytes.extend_from_slice(&(u16::from(version) | (instance << 4)).to_le_bytes());
    bytes.extend_from_slice(&kind.to_le_bytes());
    bytes.extend_from_slice(&u32::try_from(body.len()).unwrap().to_le_bytes());
    bytes.extend_from_slice(body);
    bytes
}

fn png_body(two: bool, data: &[u8]) -> Vec<u8> {
    let mut body = vec![1; 16];
    if two {
        body.extend_from_slice(&[2; 16]);
    }
    body.push(0xFF);
    body.extend_from_slice(data);
    body
}

#[test]
fn parses_borrowed_two_uid_bitmap_and_retains_jpeg_flavor() {
    let bytes = record(0, 0x6E1, 0xF01E, &png_body(true, b"png"));
    let blip = Blip::parse(&bytes, Default::default()).expect("valid PNG BLIP");
    let Blip::Png(bitmap) = blip else {
        panic!("expected PNG")
    };
    assert_eq!(bitmap.uids().second(), Some(Uid::new([2; 16])));
    assert_eq!(bitmap.data(), b"png");
    assert_eq!(bitmap.data().as_ptr(), bytes[8 + 33..].as_ptr());

    let jpeg = record(0, 0x46A, 0xF02A, &png_body(false, b"jpeg"));
    let Blip::Jpeg(jpeg_bitmap) =
        Blip::parse(&jpeg, Default::default()).expect("valid alternate JPEG")
    else {
        panic!("expected JPEG")
    };
    assert_eq!(jpeg_bitmap.jpeg_flavor(), Some(JpegFlavor::Alternate));
    assert_eq!(jpeg_bitmap.record().raw_kind(), 0xF02A);
}

#[test]
fn validates_metafile_sizes_and_compression() {
    let mut body = vec![0; 16];
    body.extend_from_slice(&3u32.to_le_bytes());
    body.extend_from_slice(&[0; 24]);
    body.extend_from_slice(&3u32.to_le_bytes());
    body.push(0xFE);
    body.push(0xFE);
    body.extend_from_slice(b"wmf");
    let bytes = record(0, 0x216, 0xF01B, &body);
    let Blip::Wmf(meta) = Blip::parse(&bytes, Default::default()).expect("valid WMF") else {
        panic!("expected WMF")
    };
    assert_eq!(meta.header().compression, Compression::None);
    assert_eq!(meta.data(), b"wmf");

    let mut invalid = bytes;
    invalid[8 + 16 + 28] = 4;
    assert!(matches!(
        Blip::parse(&invalid, Default::default()),
        Err(Error::ImageSizeMismatch {
            field: "cbSave",
            ..
        })
    ));
}

#[test]
fn accepts_metafile_payloads_with_trailing_record_bytes() {
    let mut body = vec![0; 16];
    body.extend_from_slice(&3u32.to_le_bytes());
    body.extend_from_slice(&[0; 24]);
    body.extend_from_slice(&3u32.to_le_bytes());
    body.extend_from_slice(&[0xFE, 0xFE]);
    body.extend_from_slice(b"wmf");
    body.extend_from_slice(b"stale");
    let bytes = record(0, 0x216, 0xF01B, &body);
    let Blip::Wmf(meta) = Blip::parse(&bytes, Default::default()).expect("valid WMF") else {
        panic!("expected WMF")
    };
    assert_eq!(meta.header().saved, 3);
    assert_eq!(meta.data(), b"wmf");
    assert_eq!(meta.trailing_len(), 5);

    // A payload shorter than its declared size stays malformed.
    let mut truncated = bytes;
    truncated[8 + 16 + 28] = 9;
    assert!(matches!(
        Blip::parse(&truncated, Default::default()),
        Err(Error::ImageSizeMismatch {
            field: "cbSave",
            declared: 9,
            actual: 8,
        })
    ));
}

#[test]
fn preserves_unknown_file_block_kinds() {
    let bytes = record(7, 0x123, 0xF020, b"future");
    let Blip::Opaque(opaque) = Blip::parse(&bytes, Default::default()).expect("opaque BLIP") else {
        panic!("expected opaque BLIP")
    };
    assert_eq!(opaque.raw_kind(), 0xF020);
    assert_eq!(opaque.data(), b"future");
}

#[test]
fn direct_image_parsers_classify_record_byte_admission() {
    let blip = record(0, 0x6E0, 0xF01E, &png_body(false, b"png"));
    let blip_body = u32::try_from(blip.len() - 8).unwrap();
    assert!(matches!(
        Blip::parse(
            &blip,
            Limits {
                records: crate::Limits {
                    max_record_bytes: blip_body - 1,
                    ..crate::Limits::default()
                },
                ..Limits::default()
            }
        ),
        Err(Error::ImageLimitExceeded {
            limit: LimitKind::RecordBytes,
            observed,
            maximum,
        }) if observed == u64::from(blip_body) && maximum == u64::from(blip_body - 1)
    ));

    let child = record(0, 0, 0xF01E, &[]);
    let store = record(0x0F, 1, 0xF001, &child);
    let store_body = u32::try_from(store.len() - 8).unwrap();
    assert!(matches!(
        Store::parse(
            &store,
            Limits {
                records: crate::Limits {
                    max_record_bytes: store_body - 1,
                    ..crate::Limits::default()
                },
                ..Limits::default()
            }
        ),
        Err(Error::ImageLimitExceeded {
            limit: LimitKind::RecordBytes,
            observed,
            maximum,
        }) if observed == u64::from(store_body) && maximum == u64::from(store_body - 1)
    ));
}

#[test]
fn entry_admission_checks_the_complete_instance_before_resolution() {
    for instance in [255_u16, 256, 4095] {
        let mut body = vec![0; 36];
        body[0] = instance.to_le_bytes()[0];
        body[1] = body[0];
        let bytes = record(2, instance, 0xF007, &body);
        let parsed = crate::Record::parse(&bytes, 0, crate::Limits::default())
            .unwrap()
            .0;
        let entry = Entry::parse(parsed, Limits::default());
        if instance == 255 {
            let entry = entry.unwrap();
            assert_eq!(entry.kind().unwrap().raw(), 255);
            assert!(matches!(entry.storage().unwrap(), Storage::Empty));
            assert!(entry.resolve(Context::new()).unwrap().is_none());
        } else {
            assert!(matches!(entry, Err(Error::MalformedImage { .. })));
        }
    }
}

#[test]
fn lazily_validates_direct_and_fbse_store_blocks() {
    let png = record(0, 0x6E0, 0xF01E, &png_body(false, b"x"));
    let mut fbse_body = Vec::new();
    fbse_body.extend_from_slice(&[Kind::Png.raw(), Kind::Pict.raw()]);
    fbse_body.extend_from_slice(&[1; 16]);
    fbse_body.extend_from_slice(&0u16.to_le_bytes());
    fbse_body.extend_from_slice(&u32::try_from(png.len()).unwrap().to_le_bytes());
    fbse_body.extend_from_slice(&1u32.to_le_bytes());
    fbse_body.extend_from_slice(&0u32.to_le_bytes());
    fbse_body.extend_from_slice(&[0; 4]);
    fbse_body.extend_from_slice(&png);
    let fbse = record(2, u16::from(Kind::Png.raw()), 0xF007, &fbse_body);

    let mut body = fbse;
    body.extend_from_slice(&png);
    let store_record = record(0x0F, 2, 0xF001, &body);
    let store = Store::parse(&store_record, Default::default()).expect("valid store");
    assert_eq!(store.len(), 2);
    let Some(Block::Entry(entry)) = store.get(Id::new(1).unwrap()).unwrap() else {
        panic!("expected FBSE")
    };
    assert_eq!(entry.win(), Kind::Png);
    assert_eq!(entry.mac(), Kind::Pict);
    assert!(matches!(
        store.get(Id::new(2).unwrap()).unwrap(),
        Some(Block::Blip(Blip::Png(_)))
    ));
}

#[test]
fn resolves_delay_offset_zero_and_rejects_missing_context() {
    let png = record(0, 0x6E0, 0xF01E, &png_body(false, b"x"));
    let mut fbse_body = Vec::new();
    fbse_body.extend_from_slice(&[Kind::Png.raw(), Kind::Png.raw()]);
    fbse_body.extend_from_slice(&[1; 16]);
    fbse_body.extend_from_slice(&0u16.to_le_bytes());
    fbse_body.extend_from_slice(&u32::try_from(png.len()).unwrap().to_le_bytes());
    fbse_body.extend_from_slice(&1u32.to_le_bytes());
    fbse_body.extend_from_slice(&0u32.to_le_bytes());
    fbse_body.extend_from_slice(&[0; 4]);
    let fbse = record(2, u16::from(Kind::Png.raw()), 0xF007, &fbse_body);
    let store_record = record(0x0F, 1, 0xF001, &fbse);
    let store = Store::parse(&store_record, Default::default()).unwrap();
    let id = Id::new(1).unwrap();
    assert_eq!(
        store.resolve(id, Context::new()).unwrap_err(),
        Error::MissingDelayStore
    );
    assert!(matches!(
        store
            .resolve(
                id,
                Context::new().with_delay(Delay::new(&png, Default::default()))
            )
            .unwrap(),
        Some(Blip::Png(_))
    ));
    // The FBSE pixel-data UID and BLIP file-data UID are independent.
    let mut other_uid = png;
    other_uid[8] ^= 0xFF;
    let resolved = store
        .resolve(
            id,
            Context::new().with_delay(Delay::new(&other_uid, Default::default())),
        )
        .unwrap()
        .unwrap();
    let Some(Block::Entry(entry)) = store.get(id).unwrap() else {
        panic!("expected entry")
    };
    assert_eq!(entry.uid(), Uid::new([1; 16]));
    assert_ne!(resolved.uids().unwrap().effective(), entry.uid());
    assert_eq!(resolved.data(), b"x");

    // Identity independence does not permit a mismatched size or kind.
    let mut wrong_size = other_uid.clone();
    wrong_size.push(0);
    wrong_size[4..8]
        .copy_from_slice(&(u32::try_from(other_uid.len() - 8).unwrap() + 1).to_le_bytes());
    assert!(matches!(
        store.resolve(
            id,
            Context::new().with_delay(Delay::new(&wrong_size, Default::default()))
        ),
        Err(Error::ImageSizeMismatch {
            field: "FBSE size",
            ..
        })
    ));
    let mut wrong_kind = other_uid;
    wrong_kind[0..2].copy_from_slice(&(0x46au16 << 4).to_le_bytes());
    wrong_kind[2..4].copy_from_slice(&0xf01du16.to_le_bytes());
    assert!(matches!(
        store.resolve(
            id,
            Context::new().with_delay(Delay::new(&wrong_kind, Default::default()))
        ),
        Err(Error::MalformedImage {
            reason: "resolved BLIP kind does not match the FBSE instance"
        })
    ));
}

#[test]
fn delayed_blip_accepts_an_fbse_size_that_counts_the_image_data_only() {
    let png = record(0, 0x6E0, 0xF01E, &png_body(false, b"pixels"));
    for size in [png.len(), b"pixels".len()] {
        let mut fbse_body = Vec::new();
        fbse_body.extend_from_slice(&[Kind::Png.raw(), Kind::Png.raw()]);
        fbse_body.extend_from_slice(&[1; 16]);
        fbse_body.extend_from_slice(&0u16.to_le_bytes());
        fbse_body.extend_from_slice(&u32::try_from(size).unwrap().to_le_bytes());
        fbse_body.extend_from_slice(&1u32.to_le_bytes());
        fbse_body.extend_from_slice(&0u32.to_le_bytes());
        fbse_body.extend_from_slice(&[0; 4]);
        let fbse = record(2, u16::from(Kind::Png.raw()), 0xF007, &fbse_body);
        let store_record = record(0x0F, 1, 0xF001, &fbse);
        let store = Store::parse(&store_record, Default::default()).unwrap();
        let resolved = store
            .resolve(
                Id::new(1).unwrap(),
                Context::new().with_delay(Delay::new(&png, Default::default())),
            )
            .unwrap()
            .unwrap();
        assert_eq!(resolved.data(), b"pixels");
    }
}

#[test]
fn store_holds_the_children_it_contains_whatever_recinstance_says() {
    let png = record(0, 0x6E0, 0xF01E, &png_body(false, b"x"));
    let mut children = png.clone();
    children.extend_from_slice(&png);
    children.extend_from_slice(&png);

    for instance in [0, 1, 3, 9] {
        let bytes = record(0x0F, instance, 0xF001, &children);
        let store = Store::parse(&bytes, Default::default()).expect("store with any recInstance");
        assert_eq!(store.len(), 3);
        let blocks = store.iter().collect::<Result<Vec<_>, _>>().expect("blocks");
        assert_eq!(blocks.len(), 3);
        let id = Id::new(3).expect("identifier");
        assert!(store.get(id).expect("lookup").is_some());
        assert!(
            store
                .get(Id::new(4).expect("identifier"))
                .expect("lookup")
                .is_none()
        );
    }

    let empty = record(0x0F, 1, 0xF001, &[]);
    let store = Store::parse(&empty, Default::default()).expect("empty store");
    assert!(store.is_empty());

    let bytes = record(0x0F, 3, 0xF001, &children);
    let strict = Limits {
        max_store_entries: 2,
        ..Limits::default()
    };
    assert!(matches!(
        Store::parse(&bytes, strict),
        Err(Error::ImageLimitExceeded {
            limit: LimitKind::StoreEntries,
            maximum: 2,
            ..
        })
    ));
}

#[test]
fn store_retains_origin_and_caller_policy_intersection() {
    let child = record(0, 0, 0xF01E, &[]);
    let bytes = record(0x0F, 1, 0xF001, &child);
    let origin = crate::Limits {
        max_record_bytes: u32::try_from(bytes.len()).unwrap(),
        max_depth: 2,
        max_records: 3,
    };
    let record = crate::Record::parse(&bytes, 0, origin).unwrap().0;

    let caller = Limits {
        records: crate::Limits {
            max_record_bytes: u32::MAX,
            max_depth: u16::MAX,
            max_records: u32::MAX,
        },
        ..Limits::default()
    };
    let store = Store::from_record(record, caller).expect("origin policy admits store");
    assert_eq!(store.limits().records, origin);

    let strict_caller = Limits {
        records: crate::Limits {
            max_record_bytes: u32::try_from(bytes.len()).unwrap(),
            max_depth: 1,
            max_records: 1,
        },
        ..Limits::default()
    };
    let permissive_origin = crate::Record::parse(&bytes, 0, crate::Limits::default())
        .unwrap()
        .0;
    let store =
        Store::from_record(permissive_origin, strict_caller).expect("caller policy admits store");
    assert_eq!(store.limits().records, strict_caller.records);
}

#[test]
fn entry_retains_origin_and_caller_policy_intersection() {
    let mut body = vec![0; 36];
    body[0] = Kind::Png.raw();
    body[1] = Kind::Png.raw();
    let bytes = record(2, u16::from(Kind::Png.raw()), 0xF007, &body);
    let body_len = u32::try_from(bytes.len() - 8).unwrap();
    let origin = crate::Limits {
        max_record_bytes: body_len,
        max_depth: 2,
        max_records: 1,
    };

    let origin_record = crate::Record::parse(&bytes, 0, origin).unwrap().0;
    let entry = Entry::parse(origin_record, Limits::default()).expect("origin policy admits entry");
    assert_eq!(entry.record().limits(), origin);

    let strict_caller = Limits {
        records: crate::Limits {
            max_record_bytes: body_len,
            max_depth: 1,
            max_records: 1,
        },
        ..Limits::default()
    };
    let permissive_origin = crate::Record::parse(&bytes, 0, crate::Limits::default())
        .unwrap()
        .0;
    let entry = Entry::parse(permissive_origin, strict_caller).expect("caller policy admits entry");
    assert_eq!(entry.record().limits(), strict_caller.records);
}

#[test]
fn bounds_headerless_delay_block_count_and_fuses_after_error() {
    let png = record(0, 0x6E0, 0xF01E, &png_body(false, b"x"));
    let mut bytes = png.clone();
    bytes.extend_from_slice(&png);
    let mut blocks = Delay::new(
        &bytes,
        Limits {
            max_store_entries: 1,
            ..Limits::default()
        },
    )
    .iter();

    assert!(blocks.next().is_some_and(|block| block.is_ok()));
    assert!(matches!(
        blocks.next(),
        Some(Err(Error::ImageLimitExceeded {
            limit: LimitKind::StoreEntries,
            maximum: 1,
            ..
        }))
    ));
    assert!(blocks.next().is_none());
}

fn zlib(data: &[u8]) -> Vec<u8> {
    use std::io::Write as _;
    let mut encoder = flate2::write::ZlibEncoder::new(Vec::new(), flate2::Compression::default());
    encoder.write_all(data).expect("in-memory zlib");
    encoder.finish().expect("in-memory zlib")
}

/// A metafile BLIP body: one UID, the `OfficeArtMetafileHeader`, the payload.
fn meta_body(
    size: usize,
    bounds: [i32; 4],
    extent: [i32; 2],
    compressed: bool,
    payload: &[u8],
) -> Vec<u8> {
    let mut body = vec![7; 16];
    body.extend_from_slice(&u32::try_from(size).unwrap().to_le_bytes());
    for value in bounds.into_iter().chain(extent) {
        body.extend_from_slice(&value.to_le_bytes());
    }
    body.extend_from_slice(&u32::try_from(payload.len()).unwrap().to_le_bytes());
    body.push(if compressed { 0x00 } else { 0xFE });
    body.push(0xFE);
    body.extend_from_slice(payload);
    body
}

/// A standard WMF that sets its window to (-10, 20) + (400, 300).
fn bare_wmf() -> Vec<u8> {
    let mut bytes = Vec::new();
    for word in [1u16, 9, 0x0300, 0, 0, 0, 5, 0, 0] {
        bytes.extend_from_slice(&word.to_le_bytes());
    }
    // META_SETWINDOWORG y=20 x=-10, META_SETWINDOWEXT y=300 x=400, META_EOF.
    for (function, y, x) in [(0x020Bu16, 20i16, -10i16), (0x020C, 300, 400)] {
        bytes.extend_from_slice(&5u32.to_le_bytes());
        bytes.extend_from_slice(&function.to_le_bytes());
        bytes.extend_from_slice(&y.to_le_bytes());
        bytes.extend_from_slice(&x.to_le_bytes());
    }
    bytes.extend_from_slice(&3u32.to_le_bytes());
    bytes.extend_from_slice(&0u16.to_le_bytes());
    bytes
}

fn u16_at(bytes: &[u8], offset: usize) -> u16 {
    u16::from_le_bytes([bytes[offset], bytes[offset + 1]])
}

#[test]
fn compressed_wmf_becomes_a_placeable_wmf_file() {
    let wmf = bare_wmf();
    // ptSize: 400 units shown 2 inches wide, so 200 units per inch.
    let body = meta_body(
        wmf.len(),
        [0; 4],
        [2 * 914_400, 1_371_600],
        true,
        &zlib(&wmf),
    );
    let bytes = record(0, 0x216, 0xF01B, &body);
    let blip = Blip::parse(&bytes, Limits::default()).expect("valid WMF BLIP");
    let file = File::new(blip, None, 0, Limits::default());
    let data = file.file_data().expect("decodable WMF");
    assert_eq!(&data[..4], &0x9AC6_CDD7u32.to_le_bytes());
    let bounds: Vec<i16> = (0..4)
        .map(|index| i16::from_le_bytes(u16_at(&data, 6 + 2 * index).to_le_bytes()))
        .collect();
    assert_eq!(bounds, [-10, 20, 390, 320]);
    assert_eq!(u16_at(&data, 14), 200);
    let checksum = (0..10).fold(0u16, |sum, index| sum ^ u16_at(&data, 2 * index));
    assert_eq!(u16_at(&data, 20), checksum);
    assert_eq!(&data[22..], wmf.as_slice());

    // A producer can also compress an already placeable WMF. At the exact
    // file budget the owned result keeps the original header and every byte.
    let stored = meta_body(data.len(), [0; 4], [1, 1], true, &zlib(&data));
    let bytes = record(0, 0x216, 0xF01B, &stored);
    let blip = Blip::parse(&bytes, Limits::default()).unwrap();
    let embedded = File::new(blip, None, 0, Limits::default());
    let budget = data.len() as u64;
    assert_eq!(
        embedded.owned_file_data_within(budget).unwrap().as_deref(),
        Some(data.as_ref())
    );
    assert!(
        embedded
            .owned_file_data_within(budget - 1)
            .unwrap()
            .is_none()
    );
}

#[test]
fn bare_wmf_without_window_is_framed_by_its_record_bounds() {
    let mut wmf = Vec::new();
    for word in [1u16, 9, 0x0300, 0, 0, 0, 3, 0, 0, 3, 0, 0] {
        wmf.extend_from_slice(&word.to_le_bytes());
    }
    let body = meta_body(wmf.len(), [0, 0, 1440, 720], [0, 0], false, &wmf);
    let bytes = record(0, 0x216, 0xF01B, &body);
    let Blip::Wmf(meta) = Blip::parse(&bytes, Limits::default()).expect("valid WMF") else {
        panic!("expected WMF")
    };
    let data = meta.file_data(u32::MAX).expect("decodable WMF");
    assert_eq!(u16_at(&data, 10), 1440);
    assert_eq!(u16_at(&data, 12), 720);
    assert_eq!(u16_at(&data, 14), 1440);
    assert_eq!(&data[22..], wmf.as_slice());
}

#[test]
fn compressed_emf_inflates_unchanged_and_ignores_trailing_bytes() {
    let mut emf = vec![1, 0, 0, 0, 108, 0, 0, 0];
    emf.resize(40, 0);
    emf.extend_from_slice(b" EMF");
    emf.resize(108, 3);
    let mut payload = zlib(&emf);
    payload.extend_from_slice(b"junk");
    // A wrong `cbSize` only sizes the buffer.
    let body = meta_body(10, [0; 4], [914_400, 914_400], true, &payload);
    let bytes = record(0, 0x3D4, 0xF01A, &body);
    let Blip::Emf(meta) = Blip::parse(&bytes, Limits::default()).expect("valid EMF") else {
        panic!("expected EMF")
    };
    assert_eq!(
        meta.file_data(u32::MAX).expect("decodable EMF").as_ref(),
        emf.as_slice()
    );
}

#[test]
fn placeable_and_uncompressed_payloads_stay_borrowed() {
    let mut wmf = 0x9AC6_CDD7u32.to_le_bytes().to_vec();
    wmf.resize(40, 0);
    let body = meta_body(wmf.len(), [0; 4], [0; 2], false, &wmf);
    let bytes = record(0, 0x216, 0xF01B, &body);
    let Blip::Wmf(meta) = Blip::parse(&bytes, Limits::default()).expect("valid WMF") else {
        panic!("expected WMF")
    };
    assert!(
        matches!(meta.file_data(u32::MAX), Ok(std::borrow::Cow::Borrowed(data)) if data == wmf.as_slice())
    );
}

#[test]
fn metafile_decoding_is_bounded_and_rejects_broken_streams() {
    let emf = vec![9; 4096];
    let compressed = zlib(&emf);
    let body = meta_body(emf.len(), [0; 4], [0; 2], true, &compressed);
    let bytes = record(0, 0x3D4, 0xF01A, &body);
    let Blip::Emf(meta) = Blip::parse(&bytes, Limits::default()).expect("valid EMF") else {
        panic!("expected EMF")
    };
    assert_eq!(meta.file_data(4096).expect("fits").len(), 4096);
    assert!(matches!(
        meta.file_data(4095),
        Err(Error::ImageLimitExceeded {
            limit: LimitKind::BlipBytes,
            maximum: 4095,
            ..
        })
    ));

    let truncated = &compressed[..compressed.len() - 6];
    let body = meta_body(emf.len(), [0; 4], [0; 2], true, truncated);
    let bytes = record(0, 0x3D4, 0xF01A, &body);
    let Blip::Emf(meta) = Blip::parse(&bytes, Limits::default()).expect("valid EMF") else {
        panic!("expected EMF")
    };
    assert!(matches!(
        meta.file_data(u32::MAX),
        Err(Error::MalformedImage { .. })
    ));

    let body = meta_body(4, [0; 4], [0; 2], true, b"\x00\x01\x02\x03");
    let bytes = record(0, 0x3D4, 0xF01A, &body);
    let Blip::Emf(meta) = Blip::parse(&bytes, Limits::default()).expect("valid EMF") else {
        panic!("expected EMF")
    };
    assert!(matches!(
        meta.file_data(u32::MAX),
        Err(Error::MalformedImage { .. })
    ));
}

#[test]
fn compressed_pict_gets_its_file_header() {
    let pict = vec![0x11; 64];
    let body = meta_body(pict.len(), [0; 4], [0; 2], true, &zlib(&pict));
    let bytes = record(0, 0x542, 0xF01C, &body);
    let blip = Blip::parse(&bytes, Limits::default()).expect("valid PICT");
    let file = File::new(blip, None, 0, Limits::default());
    let data = file.file_data().expect("decodable PICT");
    assert_eq!(data.len(), 512 + pict.len());
    assert!(data[..512].iter().all(|byte| *byte == 0));
    assert_eq!(&data[512..], pict.as_slice());
}

#[test]
fn a_caller_budget_bounds_metafile_decoding() {
    let emf = vec![9; 4096];
    let body = meta_body(emf.len(), [0; 4], [0; 2], true, &zlib(&emf));
    let bytes = record(0, 0x3D4, 0xF01A, &body);
    let blip = Blip::parse(&bytes, Limits::default()).expect("valid EMF");
    let file = File::new(blip, None, 0, Limits::default());
    assert_eq!(
        file.file_data_within(4096)
            .expect("decodable")
            .expect("fits")
            .len(),
        4096
    );
    assert!(file.file_data_within(4095).expect("decodable").is_none());

    let png = record(0, 0x6E0, 0xF01E, &[vec![0; 17], vec![5; 100]].concat());
    let blip = Blip::parse(&png, Limits::default()).expect("valid PNG");
    let file = File::new(blip, None, 0, Limits::default());
    assert!(file.file_data_within(100).expect("readable").is_some());
    assert!(file.file_data_within(99).expect("readable").is_none());
}

#[test]
fn picture_counts_follow_simple_references_across_drawings() {
    let mut counts = [0; 3];
    let picture = record(3, 1, 0xf00b, &[4, 0x41, 2, 0, 0, 0]);
    let fill = record(3, 1, 0xf121, &[0x86, 0x41, 2, 0, 0, 0]);
    let inline = record(3, 1, 0xf122, &[0x86, 0xc1, 2, 0, 0, 0, 0, 0]);
    let group = record(15, 0, 0xf003, &[fill, inline].concat());
    count_references(&picture, &mut counts).unwrap();
    count_references(&group, &mut counts).unwrap();
    assert_eq!(counts, [0, 0, 2]);
    let truncated = record(3, 2, 0xf00b, &[4, 0x41, 2, 0, 0, 0]);
    assert!(count_references(&truncated, &mut counts).is_err());
}
