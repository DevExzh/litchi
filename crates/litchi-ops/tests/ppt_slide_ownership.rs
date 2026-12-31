//! Exercise disagreements between the layout, drawing and text owners.
#![cfg(feature = "ppt")]

#[path = "ppt_slide_ownership/notes.rs"]
mod notes;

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
    patch_document(input, |bytes| {
        for &(at, old, new) in fields {
            assert_eq!(bytes[at..at + 4], old.to_le_bytes(), "offset {at}");
            bytes[at..at + 4].copy_from_slice(&new.to_le_bytes());
        }
    })
}

fn swapped(input: &[u8], start: usize, middle: usize, end: usize) -> Vec<u8> {
    patch_document(input, |bytes| {
        for (at, next) in [(start, middle), (middle, end)] {
            let length = u32::from_le_bytes(bytes[at + 4..at + 8].try_into().unwrap()) as usize;
            assert_eq!(at + 8 + length, next);
        }
        bytes[start..end].rotate_left(middle - start);
    })
}

fn patch_document(input: &[u8], mut patch: impl FnMut(&mut [u8])) -> Vec<u8> {
    let mut source =
        litchi_cfb::OleFile::open(Cursor::new(input), litchi_cfb::OleFileLimits::default())
            .unwrap();
    let mut writer = litchi_cfb::OleWriter::new();
    for path in source.list_streams() {
        let names = path.iter().map(String::as_str).collect::<Vec<_>>();
        let mut bytes = source.open_stream(&names).unwrap();
        if names == ["PowerPoint Document"] {
            patch(&mut bytes);
        }
        writer.create_stream(&names, &bytes).unwrap();
    }
    let mut out = Cursor::new(Vec::new());
    writer.write_to(&mut out).unwrap();
    out.into_inner()
}

fn rejected(bytes: Vec<u8>) {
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
        assert_eq!(
            file.set(PATH, props()).unwrap_err().code(),
            Code::UnsupportedProperty
        );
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
            Code::UnsupportedProperty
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
fn an_inline_heading_requires_matching_role_and_position() {
    const TEXT: &[u8] =
        include_bytes!("../../../test-data/microsoft-office/powerpoint/powerpoint-text-table.ppt");
    for bytes in [
        patched(TEXT, &[(57204, 6, 1)]),        // inconsistent inline role
        patched(TEXT, &[(57102, u32::MAX, 0)]), // assigned slot on a blank layout
    ] {
        rejected(bytes);
    }
    let file = litchi_ops::open_bytes(TEXT.to_vec()).unwrap();
    for fields in [
        &["title=Replacement", "hidden=true"][..],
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
    // Remove the direct background, shrinking the DG, drawing and title
    // master in place. Later persist offsets stay unchanged.
    let ambiguous = patch_document(MASTERS, |bytes| {
        for start in [7578, 7618, 7626] {
            let size = &mut bytes[start + 4..start + 8];
            let old = u32::from_le_bytes(size[..].try_into().unwrap());
            size.copy_from_slice(&(old - 80).to_le_bytes());
        }
        bytes.copy_within(8917..9021, 8837);
        bytes[8941..9021].fill(0);
    });
    let inherited = patched(&ambiguous, &[(7614, 0x300c0000, 0x300c0004)]);
    background_on(&inherited, 2, [0xcc, 0xec, 0xff], false);
    background_on(&inherited, 2, [0xff, 0, 0], true);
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
            Code::UnsupportedProperty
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

#[test]
fn a_background_property_table_cannot_precede_its_shape() {
    // Three local shapes, the two main masters and the title master.
    for (page, start) in [
        (0, 9401),
        (1, 10046),
        (2, 10691),
        (0, 4746),
        (1, 7366),
        (2, 8845),
    ] {
        reject_background(&swapped(MASTERS, start, start + 16, start + 72), page);
    }
    // A retyped shape is not an absent background on a title master.
    reject_background(
        &patched(
            MASTERS,
            &[
                (8839, 0x0048f004, 0x0048f00e),
                (7614, 0x300c0000, 0x300c0004),
            ],
        ),
        2,
    );
}

#[test]
fn a_page_requires_ordered_drawing_and_scheme_owners() {
    for (a, b, c) in [
        (9029, 9061, 9473), // SlideAtom and drawing
        (9061, 9473, 9513), // Drawing and active scheme
        (9473, 9513, 9666), // Active scheme and tags
        (9077, 9093, 9393), // Drawing identity and group
        (9093, 9393, 9473), // Patriarch and background
        (9109, 9133, 9149), // Patriarch bounds and shape
        (3518, 4818, 4858), // Master drawing and scheme
    ] {
        reject_background(&swapped(MASTERS, a, b, c), 0);
    }
}

#[test]
fn title_requires_ordered_shape_and_outline_records() {
    for (a, b, c) in [
        (9157, 9173, 9211), // FSP and properties
        (9173, 9211, 9227), // Properties and anchor
        (9211, 9227, 9251), // Anchor and placeholder
        (9227, 9251, 9271), // Placeholder and textbox
        (1343, 1364, 1392), // Text and special information
        (1404, 1699, 1765), // Sibling text and style
    ] {
        rejected(swapped(MASTERS, a, b, c));
    }
}

#[test]
fn slide_writers_refuse_misplaced_records_before_staging() {
    use litchi_ppt::{slide_order::SlideAdvance, text_edit::Target};
    let first = Position::new(0);
    let second = Position::new(1);
    let bytes = swapped(MASTERS, 9157, 9173, 9211);
    let package = Package::from_bytes(&bytes).unwrap();
    let id = package.presentation().unwrap().masters().unwrap().main()[1]
        .identity()
        .master_id();
    let mut edit = package.edit().unwrap();
    assert!(edit.set_slide_layout(first, None, Some(id)).is_err());
    assert!(
        edit.set_shape_order(Target::new(first, first), second)
            .is_err()
    );
    assert!(edit.duplicate_slide(first, second).is_err());
    assert_eq!(edit.operation_count(), 0);
    assert!(edit.commit().unwrap().patch().is_noop());

    // Inserting a timing atom does not interpret any of these shapes.
    let mut edit = package.edit().unwrap();
    edit.insert_slide_timing(first, SlideAdvance::on_click(), None, false)
        .unwrap();
    assert!(!edit.commit().unwrap().patch().is_noop());
}

#[test]
fn copying_requires_the_same_outline_and_drawing_order_as_editing() {
    const SHAPES: &[u8] = include_bytes!("../../../test-data/ole/ppt/text_shapes.ppt");
    let first = Position::new(0);
    let second = Position::new(1);
    let package = Package::from_bytes(SHAPES).unwrap();
    package
        .edit()
        .unwrap()
        .duplicate_slide(first, second)
        .unwrap();
    for (a, b, c) in [(899, 924, 954), (3548, 3564, 4558), (3766, 3834, 3848)] {
        let bytes = swapped(SHAPES, a, b, c);
        let package = Package::from_bytes(&bytes).unwrap();
        let mut edit = package.edit().unwrap();
        assert!(edit.duplicate_slide(first, second).is_err());
        assert_eq!(edit.operation_count(), 0);
        assert!(edit.commit().unwrap().patch().is_noop());
    }
}

#[test]
fn notes_insertion_does_not_reorder_the_slide_or_notes_master() {
    let first = Position::new(0);
    let package = Package::from_bytes(CENTER).unwrap();
    package
        .edit()
        .unwrap()
        .add_notes_page(first, "Speaker")
        .unwrap();
    for (a, b, c) in [(15142, 15158, 15848), (11972, 11988, 13638)] {
        let bytes = swapped(CENTER, a, b, c);
        let package = Package::from_bytes(&bytes).unwrap();
        let mut edit = package.edit().unwrap();
        edit.add_notes_page(first, "Speaker").unwrap();
        let result = edit.commit().unwrap();
        assert!(!result.patch().is_noop());
        assert!(result.patch().after() != bytes);
        assert!(package.to_bytes().unwrap() == bytes);
    }
}

#[test]
fn a_table_cannot_be_resized_with_displaced_group_or_cell_records() {
    use litchi_ppt::{slide_order::TableChange, text_edit::Target};
    const TABLE: &[u8] =
        include_bytes!("../../../test-data/unified-ops/acceptance-fixtures/elements.ppt");
    let first = Position::new(0);
    let target = Target::new(first, Position::new(1));
    let package = Package::from_bytes(TABLE).unwrap();
    package
        .edit()
        .unwrap()
        .change_table(target, TableChange::InsertColumn(first))
        .unwrap();
    for (a, b, c) in [
        (4224, 4248, 4264),
        (4322, 4338, 4362),
        (4362, 4376, 4432),
        (4396, 4406, 4432),
    ] {
        let bytes = swapped(TABLE, a, b, c);
        let package = Package::from_bytes(&bytes).unwrap();
        let mut edit = package.edit().unwrap();
        assert!(
            edit.change_table(target, TableChange::InsertColumn(first))
                .is_err()
        );
        assert_eq!(edit.operation_count(), 0);
        assert!(edit.commit().unwrap().patch().is_noop());
    }
}

/// The digest covers the entire publication, including unaffected streams.
fn assert_legacy_output(result: &litchi_ops::File, expected: &str) {
    let data = result.to_bytes().unwrap();
    assert_eq!(
        litchi_core::validation::EvidenceDigest::of(&data).to_string(),
        expected
    );
    Package::from_bytes(&data).unwrap().presentation().unwrap();
}

#[test]
fn blank_insertion_ignores_unrelated_record_order() {
    let lazy = include_bytes!("../../../test-data/unified-ops/ppt-lazy-native-fixture.ppt");
    for (input, expected) in [
        (
            lazy.to_vec(),
            "e9b003cf64f04496689554acefc5fb42e46fca0c8c77f18605820de0de680daf",
        ),
        (
            swapped(MASTERS, 508, 700, 756),
            "e6928764636c2465b063f78d71d80ad0b57828d9205d397af76328109183d150",
        ),
        (
            swapped(MASTERS, 9401, 9417, 9473),
            "3ef262191a9e4f1d033f642ee88a5e1bb6f087dada19ac6bf5a9aa04b89bfcf8",
        ),
    ] {
        let file = litchi_ops::open_bytes(input.clone()).unwrap();
        let added = file.add("/", litchi_ops::NewNode::wire("slide")).unwrap();
        assert_legacy_output(&added.file, expected);
        assert!(file.to_bytes().unwrap() == input);
    }
}

#[test]
fn timing_and_notes_remain_editable_after_the_drawing_or_scheme() {
    const TIMED: &[u8] =
        include_bytes!("../../../test-data/microsoft-office/powerpoint/powerpoint-text-table.ppt");
    // Move the existing SSSlideInfoAtom, preserving its header and payload.
    // Older writers placed it after the active color scheme.
    for (end, hashes) in [
        (
            57913,
            [
                "bab94990874d31c4a42a017f1fc492b7764e437f0d539c991ab1086f60d6fe05",
                "879adf08ea3ceea8a528c963998ac5cd9b0de8fde5419327be3c518570e59d44",
                "ef9360255b9a55f82029285b9d9c8906c5e55aa0e84b16c2812ab0e527ecfe70",
                "677ab936fd05a7c7d4dbc95c9bc252f9ff7afe51d8ca438c7765214c1bef8b98",
                "6be4230a336cd5e9cc37e74aa0dce0be79909850b9fba0d7aae3106304844537",
            ],
        ),
        (
            57953,
            [
                "1e748d1731a73e6d5f8408426754b970da08d69a15c73834f1db4803d092ff74",
                "b67560e6756326092f9689c95192847b17332c1b4a5fccec8a00752ddc9d7f06",
                "d489b260a4996e9ff8c8bebaffa7a966e6ba33ce84237c14a1b6d36246b39c63",
                "d32a4d245380dfbcdeadd4bcb0278c9cad472364c8d267af67a70de0ad4d8493",
                "caed90e4e3c8236e6976bf7197ef23ae7ce51edd01e4a217b96f59516c0a03b4",
            ],
        ),
    ] {
        let bytes = patch_document(TIMED, |data| {
            assert_eq!(&data[56822..56824], &1017u16.to_le_bytes());
            assert_eq!(&data[56824..56828], &16u32.to_le_bytes());
            data[56820..end].rotate_left(24);
        });
        let file = litchi_ops::open_bytes(bytes.clone()).unwrap();
        for (prop, expected) in [
            "hidden=true",
            "advanceTime=3250",
            "transition=wipe",
            "notes=Compatibility check",
        ]
        .into_iter()
        .zip(hashes)
        {
            let changed = file.set(PATH, wire_entries(&[prop][..])).unwrap();
            assert_legacy_output(&changed, expected);
        }
        let added = file.add("/", litchi_ops::NewNode::wire("slide")).unwrap();
        assert_legacy_output(&added.file, hashes[4]);
        assert!(file.to_bytes().unwrap() == bytes);
    }
}

#[test]
fn replacing_existing_notes_preserves_sibling_order() {
    for (a, b, c, expected) in [
        (
            5574,
            5590,
            6040,
            "fda967d27e02a69e91161ad52334164755890fabe8d6ac454ae989c09b1c6a50",
        ),
        (
            5782,
            5798,
            5836,
            "428280f61c9a168b686606985ff4f4b9d669b850ad6c10129c9e95204fa382f6",
        ),
    ] {
        let bytes = swapped(BASIC, a, b, c);
        let file = litchi_ops::open_bytes(bytes.clone()).unwrap();
        for (path, prop) in [
            (PATH, "notes=Compatibility check"),
            ("/slide[1]/notes", "text=Compatibility check"),
        ] {
            let edited = file.set(path, wire_entries(&[prop][..])).unwrap();
            assert_legacy_output(&edited, expected);
        }
        assert!(file.to_bytes().unwrap() == bytes);
    }
}

#[test]
fn scheme_change_includes_overrides_and_preserves_dormant_slide_bytes() {
    let bytes = patched(
        MASTERS,
        &[
            (9057, 0x300c0007, 0x300c0005),
            (9481, 0x00ffffff, 0xa50000ff),
        ],
    );
    let source = Package::from_bytes(&bytes).unwrap();
    let reader = source.presentation().unwrap();
    assert_eq!(reader.uniform_theme().unwrap().unwrap().color("lt1"), None);
    let file = litchi_ops::open_bytes(bytes).unwrap();
    let changed = file
        .set("/theme", wire_entries(&["lt1=112233"][..]))
        .unwrap();
    let target = Package::from_bytes(&changed.to_bytes().unwrap()).unwrap();
    let after = target.presentation().unwrap();
    assert_eq!(
        after.uniform_theme().unwrap().unwrap().color("lt1"),
        Some([17, 34, 51])
    );
    let slide = |reader: &litchi_ppt::Presentation, n| {
        reader.slide_at(n).unwrap().unwrap().record().data.to_vec()
    };
    let mut expected = slide(&reader, 0);
    expected[9481 - 9029..9484 - 9029].copy_from_slice(&[17, 34, 51]);
    assert_eq!(slide(&after, 0), expected);
    for n in 1..reader.slide_count() {
        assert_eq!(slide(&after, n), slide(&reader, n));
    }
}

#[test]
fn a_broken_master_reference_does_not_create_a_theme_error() {
    // The main master's SlideAtom must not reference another master.
    let bytes = patched(BASIC, &[(1024, 0, 123)]);
    let file = litchi_ops::open_bytes(bytes).unwrap();
    assert_eq!(file.get("/theme").unwrap_err().code(), Code::PathNotFound);
    assert_eq!(file.query("theme").unwrap().count(), 0);
}

#[test]
fn repeated_identical_fill_dimensions_do_not_hide_the_inherited_slides_color() {
    let bytes = patch_document(MASTERS, |doc| {
        // Repeat fillRectRight in place of fillRectBottom in the local FOPT.
        assert_eq!(&doc[9437..9439], &0x0193u16.to_le_bytes());
        assert_eq!(&doc[9443..9445], &0x0194u16.to_le_bytes());
        doc.copy_within(9437..9443, 9443);
    });
    let file = litchi_ops::open_bytes(bytes.clone()).unwrap();
    assert_eq!(projected(&file, PATH), "#FFFFFF");
    assert!(
        file.get(PATH)
            .unwrap()
            .view()
            .format()
            .unwrap()
            .all(|v| v.key() != "background.alpha")
    );
    reject_background(&bytes, 0);
}

#[test]
fn a_missing_master_title_keeps_its_empty_header_before_an_editable_body() {
    use litchi_ops::{Key, NewNode};
    let bytes = Package::new().unwrap().to_bytes().unwrap();
    let source = litchi_ops::open_bytes(patch_document(&bytes, |doc| {
        let atom = [0, 0, 0xc3, 0xb, 8, 0, 0, 0, 0, 0, 0, 0, 1, 1, 0, 0];
        let start = doc.windows(atom.len()).position(|p| p == atom).unwrap();
        doc[start + 8..start + 12].copy_from_slice(&(-1i32).to_le_bytes());
    }))
    .unwrap();
    for layout in ["0", "1", "8"] {
        let added = source
            .add(
                "/",
                NewNode::wire("slide").prop(Key::wire("layout"), layout),
            )
            .unwrap();
        let file = added
            .file
            .set("/slide[1]/shape[1]", wire_entries(&["text=First body"][..]))
            .unwrap();
        let package = Package::from_bytes(&file.to_bytes().unwrap()).unwrap();
        let ppt = package.presentation().unwrap();
        let slide = ppt.slide_at(0).unwrap().unwrap();
        let bodies = slide.outline_text_bodies();
        assert_eq!(bodies.len(), if layout == "8" { 3 } else { 2 });
        assert!(bodies[0].text().unwrap().is_empty());
        assert_eq!(bodies[1].text().unwrap(), "First body");
        for (i, body) in slide.outline_text_bodies().iter().enumerate() {
            assert_eq!(body.text_header_instance() as usize, i);
        }
    }
}

#[test]
fn restoring_the_outline_title_preserves_the_slide_flags_and_subtitle() {
    use litchi_ppt::RecordType;
    let png = include_bytes!("../../../test-data/ole/ppt/ppt_with_png.ppt");
    // The live slide list has two vacant text headers with their styles.
    // A body in the title's place must never be overwritten.
    rejected(patched(png, &[(8462, 6, 1)]));
    let before = patched(png, &[(8438, 4, 0)]);
    let file = litchi_ops::open_bytes(before.clone()).unwrap();
    let edited = file.set(PATH, wire_entries(&["title=New"][..])).unwrap();
    let owners = |bytes: &[u8]| {
        let package = Package::from_bytes(bytes).unwrap();
        let reader = package.presentation().unwrap();
        let list = reader
            .live_document_ref()
            .unwrap()
            .children
            .iter()
            .find(|r| r.record_type == RecordType::SlideListWithText && r.instance == 0)
            .unwrap();
        let slide = reader.slide_at(0).unwrap().unwrap();
        (
            list.children[0].clone(),
            slide.outline_text_bodies()[1].records().to_vec(),
            slide.shapes().unwrap()[0].id(),
        )
    };
    assert_eq!(owners(&before), owners(&edited.to_bytes().unwrap()));
}
