//! Exercise disagreements between the layout, drawing and text owners.
#![cfg(feature = "ppt")]

use litchi_ops::{Code, OpenOptions, SourceMode, props::wire_entries};
use litchi_ppt::{Package, slide_order::Position};
use std::io::Cursor;

const MASTERS: &[u8] =
    include_bytes!("../../../test-data/poi/test-data/slideshow/slide_master.ppt");
const BASIC: &[u8] =
    include_bytes!("../../../test-data/poi/test-data/slideshow/basic_test_ppt_file.ppt");
const CENTER: &[u8] = include_bytes!("../../../test-data/govdocs1/ppt/213579.ppt");
const PATH: &str = "/slide[1]";
const TITLE: &str = "One title only";

/// Patches are offsets within the PowerPoint Document stream, independent
/// of the CFB sector layout. Check the original scalar before replacing it.
fn patched(input: &[u8], fields: &[(usize, u32, u32)]) -> Vec<u8> {
    let mut source =
        litchi_cfb::OleFile::open(Cursor::new(input), litchi_cfb::OleFileLimits::default())
            .unwrap();
    let mut writer = litchi_cfb::OleWriter::new();
    for path in source.list_streams() {
        let names = path.iter().map(String::as_str).collect::<Vec<_>>();
        let mut bytes = source.open_stream(&names).unwrap();
        if names == ["PowerPoint Document"] {
            for &(at, old, new) in fields {
                assert_eq!(bytes[at..at + 4], old.to_le_bytes(), "offset {at}");
                bytes[at..at + 4].copy_from_slice(&new.to_le_bytes());
            }
        }
        writer.create_stream(&names, &bytes).unwrap();
    }
    let mut out = Cursor::new(Vec::new());
    writer.write_to(&mut out).unwrap();
    out.into_inner()
}

fn rejected(bytes: Vec<u8>) {
    rejected_with(bytes, Code::UnsupportedCapability);
}

fn rejected_with(bytes: Vec<u8>, expected: Code) {
    let package = Package::from_bytes(&bytes).unwrap();
    let mut edit = package.edit().unwrap();
    let result = edit.set_slide_title(Position::new(0), TITLE);
    assert!(
        matches!(
            result,
            Err(litchi_ppt::package::edit::Error::Native(
                litchi_ppt::slide_order::Error::Refused(_)
            ))
        ),
        "{result:?}"
    );
    assert_eq!(edit.operation_count(), 0);
    assert!(edit.commit().unwrap().patch().is_noop());
    for mode in [SourceMode::Auto, SourceMode::Eager] {
        let file =
            litchi_ops::open_bytes_with(bytes.clone(), &OpenOptions::new().source_mode(mode))
                .unwrap();
        let props = || wire_entries(&["title=One title only"][..]);
        assert_eq!(file.set(PATH, props()).unwrap_err().code(), expected);
        assert!(file.edit(|tx| tx.set(PATH, props())).is_err());
        assert!(file.to_bytes().unwrap() == bytes);
    }
}

#[test]
fn title_requires_matching_layout_master_and_text_roles() {
    // The four bytes here are OEPlaceholderAtom.kind, size and unused bytes.
    rejected(patched(
        MASTERS,
        &[(9247, 0xef000d, 0xef000e), (9369, 0xef000e, 0xef000d)],
    ));
    for field in [
        (9243, 0, 1),                   // title assigned to the body slot
        (9365, 1, 0),                   // another shape claims the title slot
        (9243, 0, u32::MAX),            // no layout position
        (9041, 0x0e0d, 0x0d0e),         // conflicting SlideAtom hints
        (9207, 8194, 8195),             // inherits the body shape
        (9207, 8194, 14338),            // title shape of a different master
        (3724, 0, 1),                   // master title in the wrong slot
        (9157, 0xf00a0012, 0xf00a04b2), // a picture frame
        (9169, 0x220, 0x228),           // deleted shape
        (1339, 0, 1),                   // TextHeaderAtom declares body text
    ] {
        rejected(patched(MASTERS, &[field]));
    }
    rejected(patched(MASTERS, &[(9267, 0, 1), (9389, 1, 0)]));
}

#[test]
fn neither_title_nor_sibling_can_alias_the_others_outline() {
    // Both alias directions matter. The selected header still has a valid
    // title role when only the sibling's reference changes.
    for (source, title, sibling) in [
        (BASIC, 5256, 5378),
        (MASTERS, 9267, 9389),
        (CENTER, 15346, 15482),
    ] {
        rejected(patched(source, &[(title, 0, 1)]));
        rejected(patched(source, &[(sibling, 1, 0)]));
    }
}

#[test]
fn editing_a_centered_title_keeps_the_subtitle_and_its_identity() {
    for source in [BASIC, CENTER] {
        let package = Package::from_bytes(source).unwrap();
        let first = Position::new(0);
        let sibling = |file: &Package| {
            let reader = file.presentation().unwrap();
            let slide = reader.slide_at(0).unwrap().unwrap();
            let body = &slide.outline_text_bodies()[1];
            (slide.shapes().unwrap()[1].id(), body.records().to_vec())
        };
        let mut edit = package.edit().unwrap();
        edit.set_slide_title(first, TITLE).unwrap();
        let after = edit.commit().unwrap().into_package().to_bytes().unwrap();
        let reopened = Package::from_bytes(&after).unwrap();
        assert_eq!(sibling(&reopened), sibling(&package));
        let reader = reopened.presentation().unwrap();
        let page = reader.slide_at(0).unwrap().unwrap();
        assert_eq!(
            page.title_placeholder().unwrap().unwrap().1.text().unwrap(),
            TITLE
        );
        let mut repeat = reopened.edit().unwrap();
        repeat.set_slide_title(first, TITLE).unwrap();
        assert!(repeat.commit().unwrap().patch().is_noop());
    }
}

#[test]
fn a_readable_title_is_not_proof_of_exclusive_ownership() {
    let bytes = patched(MASTERS, &[(9389, 1, 0)]);
    let file = litchi_ops::open_bytes(bytes.clone()).unwrap();
    let shown = file
        .get(PATH)
        .unwrap()
        .view()
        .format()
        .unwrap()
        .find(|prop| prop.key() == "title")
        .unwrap()
        .value()
        .to_string();
    assert_eq!(shown, "Slide Masters");
    let result = file.edit(|tx| {
        tx.set(PATH, wire_entries(&["transition=wipe"][..]))?;
        tx.set(PATH, wire_entries(&["title=Slide Masters"][..]))
    });
    assert!(result.is_err());
    assert!(file.to_bytes().unwrap() == bytes);
}

fn projected(file: &litchi_ops::File, path: &str) -> String {
    file.get(path)
        .unwrap()
        .view()
        .format()
        .unwrap()
        .find(|p| p.key() == "background")
        .unwrap()
        .value()
        .to_string()
}

fn background(input: &[u8], rgb: [u8; 3], changes: bool) {
    background_on(input, 0, rgb, changes);
}

fn background_on(input: &[u8], index: usize, rgb: [u8; 3], changes: bool) {
    let first = Position::new(index);
    let path = format!("/slide[{}]", index + 1);
    let package = Package::from_bytes(input).unwrap();
    let mut edit = package.edit().unwrap();
    edit.set_slide_background(first, rgb).unwrap();
    let result = edit.commit().unwrap();
    assert_eq!(result.patch().is_noop(), !changes);
    let bytes = result.into_package().to_bytes().unwrap();
    assert_eq!(bytes != input, changes);
    let after = Package::from_bytes(&bytes).unwrap();
    let reader = after.presentation().unwrap();
    let slide = reader.slide_at(index).unwrap().unwrap();
    if changes {
        assert!(!slide.layout().unwrap().master_background);
    }
    let [r, g, b] = rgb;
    let hex = format!("#{r:02X}{g:02X}{b:02X}");
    let original = litchi_ops::open_bytes(input.to_vec()).unwrap();
    let reopened = litchi_ops::open_bytes(bytes.clone()).unwrap();
    if changes {
        assert_eq!(projected(&reopened, &path), hex);
    }
    for spelling in [&hex, &hex.to_ascii_lowercase()] {
        let set = format!("background={spelling}");
        for file in [&original, &reopened] {
            let result = file
                .edit(|edit| edit.set(path.as_str(), wire_entries(&[set.as_str()][..])))
                .unwrap();
            assert!(result.file().to_bytes().unwrap() == bytes);
        }
    }
    assert!(original.to_bytes().unwrap() == input);
}

#[test]
fn master_fill_decides_whether_a_local_rgb_assignment_is_a_noop() {
    let file = litchi_ops::open_bytes(MASTERS.to_vec()).unwrap();
    // The established getter exposes the dormant local color.
    assert_eq!(projected(&file, PATH), "#FFFFFF");
    background(MASTERS, [0xff; 3], true);
    background(MASTERS, [0xcc, 0xff, 0xcc], false);
    background(MASTERS, [0x12, 0x34, 0x56], true);
    // The local OfficeArt color is already a direct RGB value. Updating
    // the SlideAtom alone must be sufficient to change the rendered fill.
    let direct = patched(MASTERS, &[(9427, 0x08000000, 0x00ffffcc)]);
    background(&direct, [0xcc, 0xff, 0xff], true);
    background(&direct, [0xcc, 0xff, 0xcc], false);
}

#[test]
fn background_and_scheme_inheritance_are_independent() {
    // Both shapes refer to slot zero. It is blue in the master's scheme
    // and red in the slide's. Check each combination of inheritance flags.
    for flags in [1, 3, 5, 7] {
        let bytes = patched(
            MASTERS,
            &[
                (4772, 0x00ccffcc, 0x08000000),
                (4826, 0x00ffffff, 0x00ff0000),
                (9481, 0x00ffffff, 0x000000ff),
                (9057, 0x300c0007, 0x300c0000 | flags),
            ],
        );
        background(&bytes, [255, 0, 0], flags & 2 != 0);
        background(&bytes, [0, 0, 255], flags & 2 == 0);
    }
}

#[test]
#[ignore = "requires GovDocs1 presentation 209556.ppt in LITCHI_PPT_CORPUS"]
fn an_inherited_color_can_hide_an_already_matching_direct_rgb() {
    let root = std::path::PathBuf::from(std::env::var_os("LITCHI_PPT_CORPUS").unwrap());
    let bytes = std::fs::read(root.join("209556.ppt")).unwrap();
    background(&bytes, [0xcc, 0xff, 0xff], true);
    background(&bytes, [0xcc, 0xff, 0xcc], false);
}

#[test]
fn background_refuses_a_shared_shape_id_or_a_second_background_owner() {
    for patch in [(9409, 7169, 7170), (9169, 0x220, 0x620)] {
        let bytes = patched(MASTERS, &[patch]);
        let file = litchi_ops::open_bytes(bytes.clone()).unwrap();
        assert_eq!(
            file.set(PATH, wire_entries(&["background=#123456"][..]))
                .unwrap_err()
                .code(),
            Code::UnsupportedCapability
        );
        assert!(file.to_bytes().unwrap() == bytes);
    }
}

#[test]
fn master_reassignment_uses_the_new_master_for_color_and_title() {
    for (color, inherit) in [("#CCFFCC", false), ("#CCECFF", true)] {
        let file = litchi_ops::open_bytes(MASTERS.to_vec()).unwrap();
        let background = format!("background={color}");
        let committed = file
            .edit(|edit| {
                edit.set(
                    PATH,
                    wire_entries(&[background.as_str(), "masterId=2147483650"][..]),
                )?;
                edit.set(PATH, wire_entries(&["title=One title only"][..]))
            })
            .unwrap();
        let bytes = committed.file().to_bytes().unwrap();
        let package = Package::from_bytes(&bytes).unwrap();
        let reader = package.presentation().unwrap();
        let page = reader.slide_at(0).unwrap().unwrap();
        let layout = page.layout().unwrap();
        assert_eq!(layout.master_id, 2147483650);
        assert_eq!(layout.master_background, inherit);
        assert_eq!(
            page.title_placeholder().unwrap().unwrap().1.text().unwrap(),
            TITLE
        );
        let reopened = litchi_ops::open_bytes(bytes.clone()).unwrap();
        assert!(
            reopened
                .set(PATH, wire_entries(&[background.as_str()][..]))
                .unwrap()
                .to_bytes()
                .unwrap()
                == bytes
        );
        assert!(
            committed
                .patch()
                .inverse()
                .apply(committed.file())
                .unwrap()
                .to_bytes()
                .unwrap()
                == MASTERS
        );
    }
}

#[test]
fn an_inline_heading_has_no_outline_to_edit() {
    const TEXT: &[u8] =
        include_bytes!("../../../test-data/microsoft-office/powerpoint/powerpoint-text-table.ppt");
    for bytes in [
        TEXT.to_vec(),
        patched(TEXT, &[(57204, 6, 1)]), // inconsistent inline role
        patched(TEXT, &[(57102, u32::MAX, 0)]), // assigned slot on a blank layout
    ] {
        rejected_with(bytes, Code::UnsupportedProperty);
    }
    let package = Package::from_bytes(TEXT).unwrap();
    let mut edit = package.edit().unwrap();
    assert!(
        edit.set_slide_title(Position::new(0), "Native PowerPoint feature fixture")
            .is_err()
    );
    assert_eq!(edit.operation_count(), 0);
    assert!(edit.commit().unwrap().patch().is_noop());
    let file = litchi_ops::open_bytes(TEXT.to_vec()).unwrap();
    for fields in [
        &["title=Native PowerPoint feature fixture"][..],
        &["title=Replacement", "hidden=true"],
        &["hidden=true", "Title=Replacement"],
    ] {
        let err = file.set(PATH, wire_entries(fields)).unwrap_err();
        assert_eq!(err.code(), Code::UnsupportedProperty);
        assert_eq!(
            err.property_wire(),
            Some(if fields[0] == "hidden=true" {
                "Title"
            } else {
                "title"
            })
        );
        assert!(file.to_bytes().unwrap() == TEXT);
    }
}

#[test]
fn a_missing_master_fill_color_defaults_to_white_even_with_a_colored_scheme() {
    const WHITE: &[u8] = include_bytes!("../../../test-data/poi/test-data/slideshow/41246-1.ppt");
    let bytes = patched(WHITE, &[(21520, 0x00ffffff, 0x000000ff)]);
    let package = Package::from_bytes(&bytes).unwrap();
    let mut edit = package.edit().unwrap();
    edit.set_slide_background(Position::new(1), [255; 3])
        .unwrap();
    assert!(edit.commit().unwrap().patch().is_noop());
}

#[test]
fn a_title_master_can_paint_over_the_main_background() {
    // Slide three uses a title master. Its explicit red fill is visible
    // even when the title master's fMasterBackground is set.
    let bytes = patched(
        MASTERS,
        &[
            (7614, 0x300c0000, 0x300c0004),
            (8871, 0x00ffeccc, 0x000000ff),
        ],
    );
    background_on(&bytes, 2, [0xcc, 0xec, 0xff], true);
    background_on(&bytes, 2, [0xff, 0, 0], false);

    for slide in 4..=7 {
        for master in [5, 7] {
            let input = patched(
                MASTERS,
                &[
                    (10347, 0x300c0007, 0x300c0000 | slide),
                    (7614, 0x300c0000, 0x300c0000 | master),
                    (8871, 0x00ffeccc, 0x00907162),
                    (7392, 0x00ffeccc, 0x00614322),
                ],
            );
            background_on(&input, 2, [0x62, 0x71, 0x90], false);
            background_on(&input, 2, [0x22, 0x43, 0x61], true);
        }
    }
}

#[test]
fn a_title_master_scheme_and_its_background_have_independent_owners() {
    for (slide, master, rgb) in [
        (5, 7, [255, 0, 0]),
        (7, 5, [0, 255, 0]),
        (7, 7, [0, 0, 255]),
    ] {
        let input = patched(
            MASTERS,
            &[
                (10347, 0x300c0007, 0x300c0000 | slide),
                (7614, 0x300c0000, 0x300c0000 | master),
                (8871, 0x00ffeccc, 0x08000000),
                (10771, 0x00ffffff, 0x000000ff),
                (8925, 0x00ffffff, 0x0000ff00),
                (7446, 0x00ffffff, 0x00ff0000),
            ],
        );
        background_on(&input, 2, rgb, false);
        background_on(&input, 2, [0xcc, 0xec, 0xff], true);
    }
}

#[test]
fn a_missing_title_master_background_follows_the_main_master_only_when_enabled() {
    // Retype the title master's SpContainer, keeping the drawing's extent.
    let missing_shape = (8839, 0x0048f004, 0x0048f00e);
    let inherited = patched(MASTERS, &[missing_shape, (7614, 0x300c0000, 0x300c0004)]);
    background_on(&inherited, 2, [0xcc, 0xec, 0xff], false);
    background_on(&inherited, 2, [0xff, 0, 0], true);
    let ambiguous = patched(MASTERS, &[missing_shape]);
    let package = Package::from_bytes(&ambiguous).unwrap();
    let mut edit = package.edit().unwrap();
    assert!(
        edit.set_slide_background(Position::new(2), [0xcc, 0xec, 0xff])
            .is_err()
    );
    assert_eq!(edit.operation_count(), 0);
    assert!(edit.commit().unwrap().patch().is_noop());
}

#[test]
fn distinct_but_permuted_outline_references_cannot_target_the_subtitle() {
    // Both shapes have unique references. Swapping the two header
    // instances as well makes the second physical body look like a title.
    let mut fields = vec![
        (5256, 0, 1),
        (5378, 1, 0),
        (9605, 0x0f9f0000, 0x0f9f0010),
        (9645, 0x0f9f0010, 0x0f9f0000),
        (9653, 5, 6),
    ];
    let conflicting = patched(BASIC, &fields);
    let source = Package::from_bytes(&conflicting).unwrap();
    let reader = source.presentation().unwrap();
    let slide = reader.slide_at(0).unwrap().unwrap();
    // The read projection still follows the original outline reference.
    assert_eq!(
        slide
            .title_placeholder()
            .unwrap()
            .unwrap()
            .1
            .text()
            .unwrap(),
        slide.outline_text_bodies()[1].text().unwrap()
    );
    rejected(conflicting);

    // Retype the sibling's placeholder atom as a CString. An ordinary
    // text shape with the other reference cannot resolve the ambiguity.
    fields.push((5348, 0x00080bc3, 0x00080fba));
    rejected(patched(BASIC, &fields));
    // Even giving the first physical body a subtitle role does not fix
    // the disagreement between the physical ordinal and instance.
    fields.push((9613, 6, 5));
    rejected(patched(BASIC, &fields));
}

#[test]
fn a_title_requires_a_unique_complete_outline_directory() {
    for field in [
        (9645, 0x0f9f0010, 0x0f9f0000), // duplicate header instance
        (9645, 0x0f9f0010, 0x0f9f0020), // noncontiguous header instance
        (9653, 5, 6),                   // another title body
        (9593, 2, 3),                   // declared text count disagrees
        (5378, 1, 9),                   // sibling points outside the slide list
    ] {
        rejected(patched(BASIC, &[field]));
    }
    // The other shape claims the heading's master placeholder or text ID.
    rejected(patched(MASTERS, &[(9329, 8195, 8194)]));
    rejected(patched(MASTERS, &[(9311, 0x00ef79b8, 0x00ef78e0)]));
}
#[test]
fn a_malformed_anchor_cannot_publish_a_title_change() {
    let bytes = patched(MASTERS, &[(9169, 0x220, 0x20)]);
    let file = litchi_ops::open_bytes(bytes.clone()).unwrap();
    let error = file
        .set(PATH, wire_entries(&["title=One title only"][..]))
        .unwrap_err();
    assert_eq!(error.code(), Code::CorruptFile);
    assert!(file.to_bytes().unwrap() == bytes);
}

fn reject_background(source: &[u8], position: usize) {
    let package = Package::from_bytes(source).unwrap();
    let file = litchi_ops::open_bytes(source.to_vec()).unwrap();
    let path = format!("/slide[{}]", position + 1);
    for (rgb, prop) in [
        ([255; 3], "background=#FFFFFF"),
        ([18, 52, 86], "background=#123456"),
    ] {
        let mut edit = package.edit().unwrap();
        assert!(matches!(
            edit.set_slide_background(Position::new(position), rgb),
            Err(litchi_ppt::package::edit::Error::Native(
                litchi_ppt::slide_order::Error::Refused(_)
            ))
        ));
        assert_eq!(edit.operation_count(), 0);
        assert!(edit.commit().unwrap().patch().is_noop());
        assert_eq!(
            file.set(path.as_str(), wire_entries(&[prop][..]))
                .unwrap_err()
                .code(),
            Code::UnsupportedCapability
        );
        assert!(file.to_bytes().unwrap() == source);
    }
}

#[test]
fn only_a_rectangle_can_own_a_slide_or_master_background() {
    // Keep the FSP version, record type, ID and fBackground flag intact.
    for (slide, offset) in [(0, 9401), (0, 4746), (2, 8845)] {
        for header in [0xf00a0002, 0xf00a04b2] {
            reject_background(&patched(MASTERS, &[(offset, 0xf00a0012, header)]), slide);
        }
    }
}

#[test]
fn scheme_color_validation_checks_every_bit_at_each_inheritance_level() {
    for color in [
        0x08000100, 0x0800ff00, 0x08000101, 0x08010000, 0x08000008, 0x09000000,
    ] {
        // The first case also covers the dormant local fill, which an
        // override would otherwise silently reinterpret.
        for fields in [
            &[(9427, 0x08000000, color)][..],
            &[(9057, 0x300c0007, 0x300c0001), (9427, 0x08000000, color)],
            &[(4772, 0x00ccffcc, color)],
        ] {
            reject_background(&patched(MASTERS, fields), 0);
        }
        reject_background(&patched(MASTERS, &[(8871, 0x00ffeccc, color)]), 2);
    }
}
