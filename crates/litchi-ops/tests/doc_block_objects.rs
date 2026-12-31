//! Objects owned by DOC paragraphs and table cells.
#![cfg(feature = "doc")]

use base64::Engine as _;
use litchi_doc::writer::{FloatingPosition, Picture};
use litchi_ops::{File, NewNode, Placement, Props, open_bytes};

#[test]
fn copied_floating_images_are_independently_replaceable() {
    let red = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAIAAACQd1PeAAAAD0lEQVR4AQEEAPv/AP8AAAMBAQCNHeWCAAAAAElFTkSuQmCC";
    let green = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAIAAACQd1PeAAAAD0lEQVR4AQEEAPv/AAD/AAICAQBBFd1CAAAAAElFTkSuQmCC";
    let decode = |s| base64::engine::general_purpose::STANDARD.decode(s).unwrap();
    let mut builder = litchi_doc::Builder::new();
    builder
        .insert_floating_picture(
            Picture::new(decode(red)).unwrap(),
            FloatingPosition::new(120, 720),
        )
        .unwrap();
    let file = open_bytes(builder.build().unwrap().to_bytes().unwrap()).unwrap();
    let copy = file
        .add(
            "/body",
            NewNode::copy_from("/body/p[1]").at(Placement::Start),
        )
        .unwrap()
        .file;
    for n in [1, 2] {
        let path = format!("/body/p[{n}]/picture[1]");
        let src = format!("data:image/png;base64,{green}");
        let changed = copy
            .set(path.as_str(), Props::from_wire([("sRc", src.as_str())]))
            .unwrap();
        let doc = litchi_doc::Package::from_bytes(&changed.to_bytes().unwrap())
            .unwrap()
            .document();
        for (i, p) in doc.paragraphs().unwrap().iter().enumerate() {
            let runs = p.runs().unwrap();
            let image = runs[0].image().unwrap();
            assert_eq!(
                doc.image_data(image).unwrap().data().unwrap(),
                decode(if i + 1 == n { green } else { red })
            );
        }
        let same = changed
            .set(path.as_str(), Props::from_wire([("sRc", src.as_str())]))
            .unwrap();
        assert!(changed.to_bytes().unwrap() == same.to_bytes().unwrap());
    }
}

#[test]
fn incompatible_floating_picture_names_the_requested_source() {
    let image = Picture::new(
        include_bytes!("../../../test-data/officecli/examples/word/pictures-logo.png").to_vec(),
    )
    .unwrap();
    let mut builder = litchi_doc::Builder::new();
    builder
        .insert_floating_picture(image, FloatingPosition::new(120, 720))
        .unwrap();
    let file = open_bytes(builder.build().unwrap().to_bytes().unwrap()).unwrap();
    let src = "data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAIAAACQd1PeAAAAD0lEQVR4AQEEAPv/AP8AAAMBAQCNHeWCAAAAAElFTkSuQmCC";
    let error = file
        .set("/body/p[1]/picture[1]", Props::from_wire([("sRc", src)]))
        .unwrap_err();
    assert_eq!(error.property_wire(), Some("sRc"));
    assert_eq!(error.code(), litchi_ops::Code::UnsupportedProperty);
}
fn workbook(file: &File) -> Option<Vec<u8>> {
    let mut ole = litchi_cfb::OleFile::open(
        std::io::Cursor::new(file.to_bytes().unwrap()),
        litchi_cfb::OleFileLimits::default(),
    )
    .unwrap();
    ole.open_stream(&["ObjectPool", "_1853584064", "Package"])
        .ok()
}

#[test]
fn removing_the_last_owner_erases_the_embedded_workbook() {
    let file = open_bytes(
        include_bytes!("../../../test-data/microsoft-office/word/word-visual-objects.doc").to_vec(),
    )
    .unwrap();
    let path = "/body/p[7]";
    let original = workbook(&file).unwrap();
    assert_eq!(original.len(), 18372);
    let copy = file.add("/body", NewNode::copy_from(path)).unwrap();
    let one = copy.file.remove(path).unwrap();
    assert!(workbook(&one).unwrap() == original);
    let gone = one.remove("/body/p[9]").unwrap();
    assert!(workbook(&gone).is_none());
    let commit = file
        .edit(|tx| {
            tx.remove(path)?;
            Ok(())
        })
        .unwrap();
    assert!(workbook(commit.file()).is_none());
    assert!(
        commit
            .patch()
            .inverse()
            .apply(commit.file())
            .unwrap()
            .to_bytes()
            .unwrap()
            == file.to_bytes().unwrap()
    );
}

#[test]
fn an_unresolved_object_owner_warns_on_the_removal_item() {
    use litchi_ops::{BatchItem, BatchMode, ItemResult};
    let mut bytes =
        include_bytes!("../../../test-data/microsoft-office/word/word-visual-objects.doc").to_vec();
    // Redirect only the workbook's field separator to an absent storage.
    let mut id = vec![3, 0x6a];
    id.extend_from_slice(&1853584064u32.to_le_bytes());
    let at = bytes.windows(id.len()).position(|s| s == id).unwrap();
    bytes[at + 2] ^= 1;
    let file = open_bytes(bytes).unwrap();
    let mut remove = BatchItem::new("remove");
    remove.path = Some("/body/p[7]".into());
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let applied = file.batch(std::slice::from_ref(&remove), mode).unwrap();
        let ItemResult::Applied(item) = &applied.value()[0] else {
            panic!("missing removal")
        };
        assert!(item.changed);
        assert!(
            item.warnings
                .iter()
                .any(|w| w.message().contains("ObjectPool"))
        );
        assert!(workbook(applied.file()).is_some());
    }
}
