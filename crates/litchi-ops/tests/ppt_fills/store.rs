//! Releasing a fill must leave every other picture available on reopen.
use super::{STANDARD, image, value, wire_entries};
use base64::Engine as _;
use std::io::Cursor;

const SHAPE: &str = "/slide[1]/shape[1]";
const INITIAL: &[u8] = include_bytes!("../../../../test-data/equations/x-squared.png");
const NEXT: &[u8] = include_bytes!("../../../../test-data/equations/x-squared-placed.png");

fn read_u32(bytes: &[u8], at: usize) -> usize {
    u32::from_le_bytes(bytes[at..at + 4].try_into().unwrap()) as usize
}

// Make a named FBSE with either storage mode. Slot two belongs to a
// separate picture frame. The shape fill alone uses slot three.
fn fixture(embedded: bool) -> Vec<u8> {
    let src = include_bytes!("../../../../test-data/ole/ppt/ppt_with_png.ppt");
    let bytes = litchi_ops::open_bytes(src.to_vec())
        .unwrap()
        .set(SHAPE, wire_entries([format!("image={}", image()).as_str()]))
        .unwrap()
        .to_bytes()
        .unwrap();
    let mut ole = litchi_cfb::OleFile::open(Cursor::new(bytes), Default::default()).unwrap();
    let current = ole.open_stream(&["Current User"]).unwrap();
    let mut stream = ole.open_stream(&["PowerPoint Document"]).unwrap();
    let mut pictures = ole.open_stream(&["Pictures"]).unwrap();

    // The last save lists the document first in its persist directory.
    // Append a copy and redirect that pointer, leaving slide offsets intact.
    let directory = read_u32(&stream, read_u32(&current, 16) + 20);
    let start = read_u32(&stream, directory + 12);
    let end = start + 8 + read_u32(&stream, start + 4);
    let mut doc = stream[start..end].to_vec();
    let entry = 492;
    let mut extra = vec![b'A', 0, 0, 0];
    doc[entry + 41] = 4;
    if embedded {
        let offset = read_u32(&doc, entry + 36);
        extra.extend_from_slice(&pictures.split_off(offset));
        doc[entry + 36..entry + 40].fill(255);
    }
    // Document, PPDrawingGroup, Dgg, BStore and the final FBSE.
    for (at, kind) in [
        (0, 1000u16),
        (340, 1035),
        (348, 0xf000),
        (396, 0xf001),
        (entry, 0xf007),
    ] {
        assert_eq!(doc[at + 2..at + 4], kind.to_le_bytes());
        let size = read_u32(&doc, at + 4) + extra.len();
        doc[at + 4..at + 8].copy_from_slice(&(size as u32).to_le_bytes());
    }
    doc.splice(entry + 44..entry + 44, extra);
    let offset = stream.len() as u32;
    stream[directory + 12..directory + 16].copy_from_slice(&offset.to_le_bytes());
    stream.extend_from_slice(&doc);
    let mut writer = litchi_cfb::OleWriter::new();
    writer.create_stream(&["Current User"], &current).unwrap();
    writer
        .create_stream(&["PowerPoint Document"], &stream)
        .unwrap();
    writer.create_stream(&["Pictures"], &pictures).unwrap();
    let mut out = Cursor::new(Vec::new());
    writer.write_to(&mut out).unwrap();
    out.into_inner()
}

fn pictures(bytes: &[u8]) -> Vec<Vec<u8>> {
    let package = litchi_ppt::Package::from_bytes(bytes).unwrap();
    let reader = package.presentation().unwrap();
    let images = reader.images().unwrap();
    images
        .iter()
        .map(|image| image.data().unwrap().to_vec())
        .collect()
}

fn edit(before: &[u8], prop: &str) -> Vec<u8> {
    let file = litchi_ops::open_bytes(before.to_vec()).unwrap();
    let commit = file.edit(|e| e.set(SHAPE, wire_entries([prop]))).unwrap();
    let bytes = commit.file().to_bytes().unwrap();
    let saved = litchi_ops::open_bytes(bytes.clone()).unwrap();
    let images = pictures(&bytes);
    assert_eq!(images[0], pictures(before)[0]);
    let restored = commit
        .patch()
        .inverse()
        .apply(&saved)
        .unwrap()
        .to_bytes()
        .unwrap();
    assert!(restored == before);
    assert_eq!(pictures(&restored), pictures(before));
    assert!(
        saved
            .set(SHAPE, wire_entries([prop]))
            .unwrap()
            .to_bytes()
            .unwrap()
            == bytes
    );
    bytes
}

#[test]
fn releasing_the_last_fill_keeps_the_store_readable() {
    let replacement = format!("image=data:image/png;base64,{}", STANDARD.encode(NEXT));
    for embedded in [true, false] {
        let before = fixture(embedded);
        let original = pictures(&before);
        assert_eq!(original.len(), 2);
        assert_eq!(original[1], INITIAL);
        assert!(edit(&before, &format!("image={}", image())) == before);
        for prop in ["image=none", replacement.as_str()] {
            let changed = edit(&before, prop);
            let active = pictures(&changed);
            if prop == replacement {
                assert_eq!(active.len(), 2);
                assert_eq!(active[1], NEXT);
            } else {
                assert_eq!(active.len(), 1);
            }
            let package = litchi_ppt::Package::from_bytes(&changed).unwrap();
            let reader = package.presentation().unwrap();
            assert!(reader.image_at(3).unwrap().is_none());
            let store = reader.image_store().unwrap().unwrap();
            let slot = &store.record().data()[88..];
            assert_eq!(&slot[32..36], &[0; 4]);
            if embedded {
                assert_eq!(&slot[..8], &[2, 0, 7, 240, 36, 0, 0, 0]);
                // PowerPoint marks an empty slot with the tag 0x00FF.
                let mut empty = [0; 36];
                empty[18] = 0xFF;
                assert_eq!(&slot[8..44], &empty);
            } else {
                assert_eq!(&slot[44..48], &[b'A', 0, 0, 0]);
            }
            let second = edit(&changed, "pattern=cross");
            let file = litchi_ops::open_bytes(second.clone()).unwrap();
            assert_eq!(
                value(&file, SHAPE, "pattern").as_deref(),
                Some("lgGrid:#000000:#FFFFFF")
            );
            assert_eq!(pictures(&second).len(), 2);
            let restored = edit(&second, &format!("image={}", image()));
            assert_eq!(pictures(&restored), original);
        }
    }
}

#[cfg(feature = "conversion")]
#[test]
fn conversion_preserves_both_the_frame_and_the_replacement_fill() {
    use std::io::Read as _;
    let replacement = format!("image=data:image/png;base64,{}", STANDARD.encode(NEXT));
    let bytes = edit(&fixture(true), &replacement);
    let expected = pictures(&bytes);
    let file = litchi_ops::open_bytes(bytes).unwrap();
    let output = file
        .convert_to(litchi_core::FileFormat::Pptx)
        .unwrap()
        .output;
    let mut archive = zip::ZipArchive::new(Cursor::new(output)).unwrap();
    let mut media = Vec::new();
    for i in 0..archive.len() {
        let mut part = archive.by_index(i).unwrap();
        if part.name().unwrap().starts_with("ppt/media/") {
            let mut data = Vec::new();
            part.read_to_end(&mut data).unwrap();
            media.push(data);
        }
    }
    assert_eq!(media.len(), 2);
    assert!(expected.iter().all(|data| media.contains(data)));
}
