//! Slide destinations in the live document and in stored edits.
use litchi_core::Position;
use litchi_core::patch::{BlobLimits, PatchLimits};
use litchi_ppt::{NamedShows, Package, writer};

const NAV: &[u8] = include_bytes!(
    "../../../test-data/microsoft-office/powerpoint/powerpoint-navigation-review.ppt"
);

fn shows(package: &Package) -> NamedShows {
    let presentation = package.presentation().unwrap();
    NamedShows::parse(presentation.live_document_ref().unwrap())
        .unwrap()
        .unwrap_or_default()
}

#[test]
fn removal_and_replacement_prune_the_wire_ids_and_replay() {
    let source = Package::from_bytes(NAV).unwrap();
    let mut edit = source.edit().unwrap();
    edit.remove_slide(Position::new(5)).unwrap();
    edit.remove_slide(Position::new(3)).unwrap();
    edit.insert_slide(Position::new(4)).unwrap();
    let result = edit.commit().unwrap();
    let mut expected = shows(&source);
    expected.shows[1].slide_ids = Some(vec![256]);
    assert_eq!(shows(result.package()), expected);
    assert_eq!(
        result
            .package()
            .apply(&result.patch().inverse())
            .unwrap()
            .package()
            .to_bytes()
            .unwrap(),
        NAV
    );
    let limits = PatchLimits::new(
        BlobLimits::new(100, 1 << 24, 1 << 26),
        1 << 20,
        64,
        8,
        4096,
        8 << 20,
    );
    let stored = result.patch().to_durable(limits).unwrap();
    let replay = source.apply_durable(&stored).unwrap();
    assert_eq!(
        replay.package().to_bytes().unwrap(),
        result.package().to_bytes().unwrap()
    );
    let restored = replay.package().apply_durable(&stored.inverse()).unwrap();
    assert_eq!(shows(restored.package()), shows(&source));
}

#[test]
fn replacement_after_reopen_is_not_a_show_member() {
    let source = Package::from_bytes(NAV).unwrap();
    let mut edit = source.edit().unwrap();
    edit.remove_slide(Position::new(5)).unwrap();
    let deleted = edit.commit().unwrap().into_package();
    let mut edit = deleted.edit().unwrap();
    edit.insert_slide(Position::new(5)).unwrap();
    let added = edit.commit().unwrap().into_package();
    let view = added.presentation().unwrap();
    assert_eq!(view.custom_shows().unwrap()[1].slide_indices, [3, 0]);
    assert_ne!(view.slide_at(5).unwrap().unwrap().slide_id(), 261);
}

#[test]
fn a_text_link_blocks_only_removal_of_its_destination() {
    let source = Package::from_bytes(NAV).unwrap();
    let mut edit = source.edit().unwrap();
    edit.remove_slide(Position::new(4)).unwrap();
    assert!(matches!(
        edit.commit(),
        Err(litchi_ppt::package::edit::Error::Native(
            litchi_ppt::slide_order::Error::Refused(
                litchi_ppt::slide_order::Refusal::SlideLink { .. }
            )
        ))
    ));
    let mut edit = source.edit().unwrap();
    edit.remove_slide(Position::new(1)).unwrap();
    edit.remove_slide(Position::new(3)).unwrap();
    let deleted = edit.commit().unwrap().into_package();
    assert_eq!(shows(&deleted).shows[0].slide_ids, Some(vec![256]));
}

#[test]
fn an_ordinal_shape_link_follows_a_moved_slide() {
    let mut writer = writer::Builder::new();
    let link = writer.add_hyperlink(writer::Hyperlink::slide(2));
    for title in ["source", "target", "other"] {
        let slide = writer.add_slide().unwrap();
        writer.add_textbox(slide, 10, 10, 200, 40, title).unwrap();
        if title == "source" {
            writer.set_last_shape_hyperlink(slide, link).unwrap();
        }
    }
    let mut bytes = std::io::Cursor::new(Vec::new());
    litchi_ppt::raw::encode(&mut writer, &mut bytes).unwrap();
    let source = Package::from_bytes(bytes.get_ref()).unwrap();
    let mut edit = source.edit().unwrap();
    edit.move_slide(Position::new(1), Position::new(2)).unwrap();
    let moved = edit.commit().unwrap().into_package();
    let links = moved.presentation().unwrap().hyperlinks().unwrap();
    assert_eq!(
        links.hyperlinks[0].location.as_deref(),
        Some("257,3,Slide 2")
    );
    let mut edit = moved.edit().unwrap();
    edit.remove_slide(Position::new(2)).unwrap();
    assert!(edit.commit().is_err());
}

#[test]
fn every_occurrence_is_removed_but_the_show_and_its_order_survive() {
    let mut writer = writer::Builder::new();
    for _ in 0..3 {
        writer.add_slide().unwrap();
    }
    writer.add_custom_show(writer::CustomShow::new("repeated", &[2, 1, 0, 1, 2]));
    writer.add_custom_show(writer::CustomShow::new("empty", &[1, 1]));
    // PowerPoint may retain IDs of previously deleted slides.
    writer.add_custom_show(writer::CustomShow::new("missing", &[3]));
    let mut bytes = std::io::Cursor::new(Vec::new());
    litchi_ppt::raw::encode(&mut writer, &mut bytes).unwrap();
    let source = Package::from_bytes(bytes.get_ref()).unwrap();
    let mut edit = source.edit().unwrap();
    edit.remove_slide(Position::new(1)).unwrap();
    let deleted = edit.commit().unwrap().into_package();
    let named = shows(&deleted);
    assert_eq!(named.shows[0].slide_ids, Some(vec![258, 256, 258]));
    assert_eq!(named.shows[1].name, "empty");
    assert_eq!(named.shows[1].slide_ids, None);
    let mut edit = deleted.edit().unwrap();
    edit.insert_slide(Position::new(2)).unwrap();
    let added = edit.commit().unwrap().into_package();
    let view = added.presentation().unwrap();
    assert_eq!(view.slide_at(2).unwrap().unwrap().slide_id(), 260);
    assert!(view.custom_shows().unwrap()[2].slide_indices.is_empty());
}

#[test]
fn moving_a_link_target_keeps_the_show_order() {
    let source = Package::from_bytes(NAV).unwrap();
    let mut edit = source.edit().unwrap();
    edit.move_slide(Position::new(4), Position::new(1)).unwrap();
    let moved = edit.commit().unwrap().into_package();
    assert_eq!(shows(&moved), shows(&source));
    let view = moved.presentation().unwrap();
    let named = view.custom_shows().unwrap();
    assert_eq!(named[0].slide_indices, [0, 2, 1]);
    assert_eq!(named[1].slide_indices, [5, 4, 0]);
    assert_eq!(
        view.hyperlinks().unwrap(),
        source.presentation().unwrap().hyperlinks().unwrap()
    );
}

#[test]
fn a_duplicate_shares_links_but_not_custom_show_membership() {
    let mut writer = writer::Builder::new();
    let link = writer.add_hyperlink(writer::Hyperlink::slide(2));
    let source = writer.add_slide().unwrap();
    writer
        .add_textbox(source, 10, 10, 200, 40, "Source")
        .unwrap();
    writer.set_last_shape_hyperlink(source, link).unwrap();
    writer.add_slide().unwrap();
    writer.add_custom_show(writer::CustomShow::new("original", &[0, 1]));
    let mut bytes = std::io::Cursor::new(Vec::new());
    litchi_ppt::raw::encode(&mut writer, &mut bytes).unwrap();
    let source = Package::from_bytes(bytes.get_ref()).unwrap();
    let mut edit = source.edit().unwrap();
    edit.duplicate_slide(Position::new(0), Position::new(1))
        .unwrap();
    let copied = edit.commit().unwrap().into_package();
    assert_eq!(shows(&copied), shows(&source));
    let mut edit = copied.edit().unwrap();
    edit.remove_slide(Position::new(0)).unwrap();
    let kept = edit.commit().unwrap().into_package();
    let view = kept.presentation().unwrap();
    let shape = view.slide_at(0).unwrap().unwrap().shapes().unwrap()[0].id();
    assert_eq!(
        view.shape_click(0, shape).unwrap().unwrap().target,
        litchi_ppt::hyperlink::Target::Slide(Position::new(1))
    );
    assert_eq!(view.custom_shows().unwrap()[0].slide_indices, [1]);
}

// PowerPoint stores the same location twice in the document and twice
// in the property cache. Keep the cache in sync unless testing a stale one.
fn with_location(id: &str, first_only: bool) -> Vec<u8> {
    let mut bytes = NAV.to_vec();
    let needle = b"2\x006\x000\x00,\x005\x00,\x00D\x00";
    let mut found = 0;
    while let Some(at) = bytes.windows(needle.len()).position(|b| b == needle) {
        for (unit, byte) in bytes[at..at + 6].chunks_exact_mut(2).zip(id.bytes()) {
            unit[0] = byte;
        }
        found += 1;
        if first_only {
            break;
        }
    }
    assert_eq!(found, if first_only { 1 } else { 4 });
    bytes
}

#[test]
fn dangling_and_unknown_subaddresses_do_not_follow_ordinals() {
    use litchi_ppt::{Interaction, InteractionAction, InteractionLinkTarget, InteractionTrigger};
    let mut action = Interaction::new(
        InteractionTrigger::Click,
        InteractionAction::Hyperlink,
        InteractionLinkTarget::SlideNumber,
    );
    action.hyperlink_id = 31;
    for id in ["262", "foo", "000"] {
        let source = Package::from_bytes(&with_location(id, false)).unwrap();
        let view = source.presentation().unwrap();
        assert!(view.resolve_click(&action).unwrap().is_none(), "{id}");
        let mut edit = source.edit().unwrap();
        edit.insert_slide(Position::new(6)).unwrap();
        edit.move_slide(Position::new(4), Position::new(0)).unwrap();
        let moved = edit.commit().unwrap().into_package();
        let result = moved.presentation().unwrap();
        assert_eq!(view.hyperlinks().unwrap(), result.hyperlinks().unwrap());
        assert!(result.resolve_click(&action).unwrap().is_none());
        let mut edit = moved.edit().unwrap();
        edit.remove_slide(Position::new(0)).unwrap();
        edit.commit().unwrap();
    }
}

fn after_move(bytes: &[u8]) -> Package {
    let source = Package::from_bytes(bytes).unwrap();
    let mut edit = source.edit().unwrap();
    edit.move_slide(Position::new(4), Position::new(0)).unwrap();
    edit.commit().unwrap().into_package()
}

#[test]
fn unused_ordinal_definition_and_stale_cache_are_opaque() {
    let bytes = with_location("001", true);
    let source = Package::from_bytes(&bytes).unwrap();
    let moved = after_move(&bytes);
    assert_eq!(
        moved.presentation().unwrap().hyperlinks().unwrap(),
        source.presentation().unwrap().hyperlinks().unwrap()
    );
}

#[test]
fn named_show_flag_or_non_slide_action_excludes_a_numeric_location() {
    for flag in [false, true] {
        let mut bytes = with_location("001", false);
        // The active text link is definition 31. Change either its action
        // target or its PowerPoint 9 named-show bit, independently.
        let key: &[u8] = if flag {
            &[
                0, 0, 211, 15, 4, 0, 0, 0, 31, 0, 0, 0, 0, 0, 24, 16, 4, 0, 0, 0,
            ]
        } else {
            &[
                0, 0, 243, 15, 16, 0, 0, 0, 0, 0, 0, 0, 31, 0, 0, 0, 4, 0, 0, 0,
            ]
        };
        let at = bytes.windows(key.len()).position(|b| b == key).unwrap() + key.len();
        bytes[at] = if flag { 3 } else { 6 };
        let source = Package::from_bytes(&bytes).unwrap();
        let moved = after_move(&bytes);
        assert_eq!(
            moved.presentation().unwrap().hyperlinks().unwrap(),
            source.presentation().unwrap().hyperlinks().unwrap()
        );
        let mut edit = source.edit().unwrap();
        edit.remove_slide(Position::new(4)).unwrap();
        edit.commit().unwrap();
    }
}

fn beta_list(bytes: &mut [u8]) -> &mut [u8] {
    let needle = [0, 0, 18, 4, 12, 0, 0, 0, 5, 1, 0, 0, 3, 1, 0, 0, 0, 1, 0, 0];
    let at = bytes
        .windows(needle.len())
        .position(|b| b == needle)
        .unwrap();
    &mut bytes[at..at + needle.len()]
}

#[test]
fn damaged_show_does_not_hide_a_healthy_sibling() {
    for size in [11, 16] {
        let mut bytes = NAV.to_vec();
        let damaged = beta_list(&mut bytes);
        damaged[4] = size;
        let expected = damaged.to_vec();
        let source = Package::from_bytes(&bytes).unwrap();
        let mut edit = source.edit().unwrap();
        edit.insert_slide(Position::new(6)).unwrap();
        edit.remove_slide(Position::new(1)).unwrap();
        let changed = edit.commit().unwrap().into_package();
        let view = changed.presentation().unwrap();
        let doc = view.live_document_ref().unwrap();
        let data = &doc
            .children
            .iter()
            .find(|r| r.record_type == litchi_ppt::RecordType::NamedShows)
            .unwrap()
            .data;
        assert!(data.ends_with(&expected));
        assert!(
            data.windows(16)
                .any(|b| b == [0, 0, 18, 4, 8, 0, 0, 0, 0, 1, 0, 0, 4, 1, 0, 0])
        );
    }
}

fn last_id(p: &Package) -> u32 {
    p.presentation()
        .unwrap()
        .slide_directory()
        .entries()
        .last()
        .unwrap()
        .slide_id()
}

#[test]
fn old_notes_and_links_reserve_their_ids_without_shows() {
    let bytes =
        include_bytes!("../../../test-data/microsoft-office/powerpoint/powerpoint-text-table.ppt");
    for notes in [false, true] {
        let source = Package::from_bytes(bytes).unwrap();
        let index = Position::new(source.presentation().unwrap().slide_count());
        let mut edit = source.edit().unwrap();
        edit.insert_slide(index).unwrap();
        let added = edit.commit().unwrap().into_package();
        let mut edit = added.edit().unwrap();
        if notes {
            edit.add_notes_page(index, "Note").unwrap();
        } else {
            use litchi_ppt::hyperlink::{Click, Target};
            let first = Position::new(0);
            edit.set_shape_hyperlink(
                litchi_ppt::text_edit::Target::new(first, first),
                Some(&Click {
                    target: Target::Slide(index),
                    tooltip: None,
                }),
            )
            .unwrap();
        }
        let linked = edit.commit().unwrap().into_package();
        let mut edit = linked.edit().unwrap();
        edit.remove_slide(index).unwrap();
        if !notes {
            edit.remove_slide(Position::new(0)).unwrap();
        }
        let deleted = edit.commit().unwrap().into_package();
        let mut edit = deleted.edit().unwrap();
        edit.insert_slide(Position::new(deleted.presentation().unwrap().slide_count()))
            .unwrap();
        let replacement = edit.commit().unwrap().into_package();
        assert_eq!(
            last_id(&replacement),
            last_id(&added) + 1,
            "notes = {notes}"
        );
    }
}

#[test]
fn grouped_slides_use_each_free_id_in_order() {
    use litchi_ppt::package::edit::NewSlide;
    use litchi_ppt::writer::spec::SlideLayoutType;
    let mut bytes = NAV.to_vec();
    beta_list(&mut bytes)[8..12].copy_from_slice(&263u32.to_le_bytes());
    let source = Package::from_bytes(&bytes).unwrap();
    let slide = NewSlide {
        layout: SlideLayoutType::Blank,
        name: None,
        title: None,
        body: None,
        hidden: false,
    };
    let mut edit = source.edit().unwrap();
    edit.insert_slides(Position::new(6), [slide, slide].into_iter())
        .unwrap();
    let result = edit.commit().unwrap();
    let view = result.package().presentation().unwrap();
    assert_eq!(view.slide_at(6).unwrap().unwrap().slide_id(), 262);
    assert_eq!(last_id(result.package()), 264);
    let limits = PatchLimits::new(
        BlobLimits::new(100, 1 << 24, 1 << 26),
        1 << 20,
        64,
        8,
        4096,
        8 << 20,
    );
    let stored = result.patch().to_durable(limits).unwrap();
    let replay = source.apply_durable(&stored).unwrap();
    assert_eq!(
        replay.package().to_bytes().unwrap(),
        result.package().to_bytes().unwrap()
    );
}

#[test]
fn only_the_active_slide_range_blocks_removal() {
    let mut bytes = include_bytes!("../../../test-data/poi/test-data/slideshow/45543.ppt").to_vec();
    let at = bytes
        .windows(8)
        .position(|h| h == [1, 0, 1, 4, 80, 0, 0, 0])
        .unwrap()
        + 8;
    bytes[at + 8..at + 12].copy_from_slice(&[2, 0, 3, 0]);
    bytes[at + 76] |= 4;
    let source = Package::from_bytes(&bytes).unwrap();
    for n in [1, 4, 2, 3] {
        let mut edit = source.edit().unwrap();
        edit.remove_slide(Position::new(n - 1)).unwrap();
        match n {
            2 | 3 => {
                let err = edit.commit().unwrap_err();
                assert!(err.to_string().contains("range 2–3"), "{err}");
            },
            _ => {
                edit.commit().unwrap();
            },
        }
    }
}

#[test]
fn removal_names_the_blocking_slide_and_link() {
    let source = Package::from_bytes(NAV).unwrap();
    let mut edit = source.edit().unwrap();
    edit.remove_slide(Position::new(4)).unwrap();
    let msg = edit.commit().unwrap_err().to_string();
    for field in ["slide 5", "slide 2", "hyperlink 31"] {
        assert!(msg.contains(field), "{msg}");
    }
}

#[test]
fn stale_cache_cannot_block_a_live_ordinal_rewrite() {
    let mut bytes = with_location("001", true);
    // Change the live definition too, leaving both cached strings alone.
    let at = bytes
        .windows(10)
        .position(|b| b == b"2\x006\x000\x00,\x005\x00")
        .unwrap();
    bytes[at..at + 6].copy_from_slice(b"0\x000\x001\x00");
    let moved = after_move(&bytes);
    let links = moved.presentation().unwrap().hyperlinks().unwrap();
    assert_eq!(
        links.get(14).unwrap().location.as_deref(),
        Some("001,5,DESTINATION_003")
    );
    assert_eq!(
        links.get(31).unwrap().location.as_deref(),
        Some("260,1,DESTINATION_003")
    );
}

fn objects(pkg: &Package) -> Vec<u8> {
    pkg.presentation()
        .unwrap()
        .live_document_ref()
        .unwrap()
        .children
        .iter()
        .find(|r| r.record_type == litchi_ppt::RecordType::ExObjList)
        .unwrap()
        .data
        .to_vec()
}

#[test]
fn unknown_hyperlink_variant_survives_an_unrelated_move() {
    let mut bytes = with_location("001", false);
    let header = [
        15, 0, 215, 15, 100, 0, 0, 0, 0, 0, 211, 15, 4, 0, 0, 0, 31, 0, 0, 0,
    ];
    let at = bytes
        .windows(header.len())
        .position(|b| b == header)
        .unwrap();
    bytes[at] = 31;
    let source = Package::from_bytes(&bytes).unwrap();
    assert_eq!(objects(&after_move(&bytes)), objects(&source));
}

#[test]
fn unknown_extension_flags_leave_the_corresponding_location_opaque() {
    let mut bytes = with_location("001", false);
    let key = [
        0, 0, 211, 15, 4, 0, 0, 0, 31, 0, 0, 0, 0, 0, 24, 16, 4, 0, 0, 0,
    ];
    let at = bytes.windows(key.len()).position(|b| b == key).unwrap() + key.len();
    bytes[at] = 0x83;
    let before = objects(&Package::from_bytes(&bytes).unwrap());
    let after = objects(&after_move(&bytes));
    assert!(before == after);
}

#[test]
fn an_unknown_show_container_is_not_a_membership_list() {
    let mut bytes = NAV.to_vec();
    let header = [15, 0, 17, 4, 54, 0, 0, 0];
    let at = bytes
        .windows(header.len())
        .position(|b| b == header)
        .unwrap();
    bytes[at] = 31;
    let old = bytes[at..at + 62].to_vec();
    let source = Package::from_bytes(&bytes).unwrap();
    let mut edit = source.edit().unwrap();
    edit.remove_slide(Position::new(3)).unwrap();
    let changed = edit.commit().unwrap().into_package();
    let view = changed.presentation().unwrap();
    let doc = view.live_document_ref().unwrap();
    let data = &doc
        .children
        .iter()
        .find(|r| r.record_type == litchi_ppt::RecordType::NamedShows)
        .unwrap()
        .data;
    assert!(data.ends_with(&old));
}

#[test]
fn an_unreadable_unused_definition_does_not_block_an_ordinal_rewrite() {
    let mut bytes = with_location("001", false);
    let header = [
        15, 0, 215, 15, 100, 0, 0, 0, 0, 0, 211, 15, 4, 0, 0, 0, 14, 0, 0, 0,
    ];
    let at = bytes
        .windows(header.len())
        .position(|b| b == header)
        .unwrap();
    bytes[at] = 31;
    let original = objects(&Package::from_bytes(&bytes).unwrap());
    let moved = objects(&after_move(&bytes));
    let start = original
        .windows(header.len())
        .position(|b| b == &bytes[at..at + header.len()])
        .unwrap();
    assert_eq!(&original[start..start + 108], &moved[start..start + 108]);
    let expected = "260,1,DESTINATION_003"
        .encode_utf16()
        .flat_map(u16::to_le_bytes)
        .collect::<Vec<_>>();
    assert!(moved.windows(expected.len()).any(|s| s == expected));
}

#[test]
fn unknown_interaction_headers_do_not_own_slide_destinations() {
    for (offset, value) in [(0, 47), (0, 0), (8, 32), (8, 1)] {
        let mut bytes = with_location("001", false);
        let key = [
            15, 0, 242, 15, 24, 0, 0, 0, 0, 0, 243, 15, 16, 0, 0, 0, 0, 0, 0, 0, 31, 0, 0, 0,
        ];
        let at = bytes.windows(key.len()).position(|s| s == key).unwrap();
        bytes[at + offset] = value;
        let source = Package::from_bytes(&bytes).unwrap();
        assert!(
            objects(&after_move(&bytes)) == objects(&source),
            "header byte {offset} = {value}"
        );
        let mut edit = source.edit().unwrap();
        edit.remove_slide(Position::new(4)).unwrap();
        edit.commit().unwrap();
    }
}

#[test]
fn an_insertion_cannot_reactivate_an_unresolved_ordinal() {
    let mut writer = writer::Builder::new();
    let link = writer.add_hyperlink(writer::Hyperlink::slide(3));
    let at = writer.add_slide().unwrap();
    writer.add_textbox(at, 10, 10, 200, 40, "Owner").unwrap();
    writer.set_last_shape_hyperlink(at, link).unwrap();
    writer.add_slide().unwrap();
    let mut bytes = std::io::Cursor::new(Vec::new());
    litchi_ppt::raw::encode(&mut writer, &mut bytes).unwrap();
    let source = Package::from_bytes(bytes.get_ref()).unwrap();
    for copy in [false, true] {
        let mut edit = source.edit().unwrap();
        if copy {
            edit.duplicate_slide(Position::new(0), Position::new(1))
                .unwrap();
        } else {
            edit.insert_slide(Position::new(2)).unwrap();
        }
        let refusal = edit.commit().unwrap_err().to_string();
        assert!(
            refusal.contains("hyperlink 1") && refusal.contains("slide 3"),
            "{refusal}"
        );
    }
    let mut edit = source.edit().unwrap();
    edit.move_slide(Position::new(0), Position::new(1)).unwrap();
    let moved = edit.commit().unwrap().into_package();
    assert_eq!(objects(&moved), objects(&source));
}

#[test]
fn a_batch_diagnostic_uses_the_order_at_the_failed_deletion() {
    use litchi_ppt::hyperlink::{Click, Target};
    use litchi_ppt::package::edit::SlideRemovals;
    let source = Package::from_bytes(NAV).unwrap();
    let mut edit = source.edit().unwrap();
    edit.set_shape_hyperlink(
        litchi_ppt::text_edit::Target::new(Position::new(3), Position::new(0)),
        Some(&Click {
            target: Target::Slide(Position::new(2)),
            tooltip: None,
        }),
    )
    .unwrap();
    let linked = edit.commit().unwrap().into_package();
    let mut pending = SlideRemovals::default();
    let mut edit = linked.edit().unwrap();
    edit.remove_slide(Position::new(2)).unwrap();
    let after = pending.stage(edit, 1).unwrap().into_package();
    let mut edit = after.edit().unwrap();
    edit.move_slide(Position::new(2), Position::new(0)).unwrap();
    let moved = edit.commit().unwrap().into_package();
    let (item, reason) = pending.check(&moved.presentation().unwrap()).unwrap_err();
    assert_eq!(item, 1);
    assert!(
        reason
            .to_string()
            .contains("on slide 4 before deleting slide 3"),
        "{reason}"
    );
}
