//! Change only comment links in native packages. Their headers remain intact.

use super::{File, fixture, open_bytes, property};
use litchi_iwa_archive::{
    Limits, SourceCatalog,
    iwa::{Archive, SnappyStream},
    package::EntryEdit,
};

fn repack(catalog: &SourceCatalog, member: &str, archive: &Archive) -> File {
    let limits = Limits::default();
    let bytes = archive
        .to_bytes(limits.effective_archive_limits().unwrap())
        .unwrap();
    let data = SnappyStream::compress(&bytes, limits.snappy_limits().unwrap()).unwrap();
    let broken = catalog
        .package()
        .reassemble_to_bytes(&[EntryEdit::new(member, &data)], limits)
        .unwrap();
    open_bytes(broken).unwrap()
}

fn alter(source: &str, member: &str, object: u64, field: &[u8], offset: usize, byte: u8) -> File {
    let file = fixture(source);
    assert!(file.validate().unwrap().is_valid());
    let catalog = SourceCatalog::from_bytes(&file.to_bytes().unwrap(), Limits::default()).unwrap();
    let mut archive = catalog.components().get(member).unwrap().archive().clone();
    let data = &mut archive.object_mut(object).unwrap().messages[0].data;
    let start = data.windows(field.len()).position(|b| b == field).unwrap();
    data[start + offset] = byte;
    repack(&catalog, member, &archive)
}

fn finding(file: &File, member: &str, index: u64) {
    let report = file.validate().unwrap();
    let issue = report.errors().next().expect("broken comment reference");
    assert!(issue.message().contains("comment"));
    assert_eq!(issue.locations()[0].part(), Some(member));
    assert_eq!(issue.locations()[0].object_index(), Some(index));
}

#[test]
fn author_must_exist_and_be_an_author() {
    let member = "Index/Tables/DataList-126-2.iwa";
    // Author 129 becomes a missing object or its registry (128).
    for (i, b) in [(4, 0x21), (3, 0x80)] {
        let file = alter(
            "numbers/comment-metadata-native-resaved.numbers",
            member,
            127,
            b"\x1a\x03\x08\x81\x01",
            i,
            b,
        );
        finding(&file, member, 1);
    }
}

#[test]
fn reply_must_exist_and_be_a_comment() {
    let member = "Index/Tables/DataList-1733240-2.iwa";
    // Replace the reply with a missing reference, then with the root's author.
    for byte in [0x98, 0x94] {
        let file = alter(
            "pages/body-table-comment-hidden-native-saved.pages",
            member,
            1_733_526,
            b"\x22\x04\x08\x97\xe7\x69",
            3,
            byte,
        );
        finding(&file, member, 1);
    }
}

#[test]
fn a_reply_can_live_in_another_component() {
    let member = "Index/Slide-2652150.iwa";
    let file = alter(
        "keynote/drawable-comments-cross-component-native/foreign-reply-set.key",
        member,
        2_654_090,
        b"\x22\x05\x08\x8b\xff\xa1\x01",
        3,
        0x87,
    );
    finding(&file, member, 48);
}

#[test]
fn numbers_detects_a_removed_reply() {
    use litchi_numbers::{At, Package};
    let file = Package::from_bytes(&fixture("numbers/basic.numbers").to_bytes().unwrap()).unwrap();
    let at = At::new(1, 1);
    let root = file
        .set_table_cell_comment(0usize, 0usize, at, "root")
        .unwrap();
    let reply = root
        .package()
        .add_table_cell_comment_reply(0usize, 0usize, at, "reply")
        .unwrap();
    let mut bytes = Vec::new();
    reply.package().write_to(&mut bytes).unwrap();
    let catalog = SourceCatalog::from_bytes(&bytes, Limits::default()).unwrap();
    assert!(open_bytes(bytes).unwrap().validate().unwrap().is_valid());
    let has_text = |object: &litchi_iwa_archive::iwa::ArchiveObject, field: &[u8]| {
        object.messages.iter().any(|m| m.data.starts_with(field))
    };
    let is_reply =
        |object: &litchi_iwa_archive::iwa::ArchiveObject| has_text(object, b"\x0a\x05reply");
    let component = catalog
        .components()
        .iter()
        .find(|c| c.archive().objects.iter().any(is_reply))
        .unwrap();
    let mut archive = component.archive().clone();
    archive.objects.retain(|o| !is_reply(o));
    let root = archive
        .objects
        .iter()
        .position(|o| has_text(o, b"\x0a\x04root"))
        .unwrap();
    let broken = repack(&catalog, component.name(), &archive);
    finding(&broken, component.name(), root as u64);
}

#[test]
fn roots_may_share_an_author_or_reply() {
    assert!(
        fixture("numbers/comment-compat-native-multiroot.numbers")
            .validate()
            .unwrap()
            .is_valid()
    );
    // Point the second root at the first one's reply.
    let file = alter(
        "keynote/media-audio-comment-duplicate-native.key",
        "Index/Slide-2652150.iwa",
        2_653_773,
        b"\x22\x05\x08\xce\xfc\xa1\x01",
        3,
        0xc7,
    );
    assert!(file.validate().unwrap().is_valid());
}

#[test]
fn a_missing_author_does_not_hide_another_cells_comment() {
    let file = alter(
        "numbers/comment-compat-native-multiroot.numbers",
        "Index/Tables/DataList.iwa",
        905277,
        b"\x1a\x04\x08\x9b\xa0\x37",
        5,
        0x17,
    );
    assert_eq!(property(&file, "/sheet[1]/table[1]/B2", "comment"), None);
    assert_eq!(
        property(&file, "/sheet[1]/table[1]/B3", "comment").as_deref(),
        Some("Native second root")
    );
}
