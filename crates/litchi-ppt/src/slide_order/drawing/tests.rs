use super::*;

#[test]
fn master_and_notes_placeholders_use_the_same_name_field() {
    use crate::odraw::ShapeExt;
    use crate::slide_order::{Snapshot, records};
    use crate::{PlaceholderContext as Context, RecordType};

    let bytes = include_bytes!("../../../../../test-data/ole/ppt/SampleShow.ppt");
    let source = Snapshot::from_bytes(bytes.to_vec()).unwrap();
    let package = crate::Package::from_bytes(bytes).unwrap();
    let reader = package.presentation().unwrap();
    let masters = reader.masters().unwrap();
    let slide = reader.slide_at(0).unwrap().unwrap();
    let notes = slide.speaker_notes().unwrap().unwrap();
    let limits = Limits::default();
    for (persist, context) in [
        (masters.main()[0].persist().id(), Context::MainMaster),
        (
            masters.notes().unwrap().persist().id(),
            Context::NotesMaster,
        ),
        (notes.persist_id(), Context::NotesSlide),
    ] {
        let owner = records::Owner::Persist(persist);
        let before = records::owner_record(&source, owner).unwrap();
        let inspect = |bytes: &[u8]| {
            let (record, _) = crate::Record::parse(bytes, 0, &reader.source_limits()).unwrap();
            let drawing = record.find_child(RecordType::PPDrawing).unwrap();
            let shapes = crate::odraw::parse(&drawing.data, &limits).unwrap();
            let shape = &shapes[0];
            (
                shape.id(),
                shape.placeholder_atom(context).unwrap().unwrap(),
                crate::odraw::shape_labels(shape).0,
            )
        };
        let (id, atom, name) = inspect(&before);
        assert!(name.is_some());
        let change = DrawingChange::Name("見出し".into());
        let after = crate::hyperlink::edit::rewrite_slide_shape(&before, id, &mut |bytes| {
            rewrite(
                bytes,
                std::slice::from_ref(&change),
                limits,
                &Default::default(),
                false,
            )
        })
        .unwrap();
        let update = records::Rewrite {
            owner,
            before: before.into(),
            after: after.into(),
        };
        let published = records::publish(&source, &[update]).unwrap();
        let reopened = records::owner_record(&published, owner).unwrap();
        assert_eq!(inspect(&reopened), (id, atom, Some("見出し".into())));
    }
}

#[test]
fn empty_name_descriptor_becomes_complex_and_keeps_its_bid_bit() {
    for flags in [0, 0x4000] {
        let mut fields = Fields::default();
        fields.set(Id::GroupName, 0).unwrap();
        fields.0.get_mut(&Id::GroupName.raw()).unwrap().flags = flags;
        fields.label(Id::GroupName, "A").unwrap();
        let name = &fields.0[&Id::GroupName.raw()];
        assert_eq!(name.flags, flags | 0x8000);
        assert_eq!(name.data.as_ref(), b"A\0\0\0");
    }
}

fn shape_with_fill_flags(other: u32) -> Vec<u8> {
    let flags = |ty: RecordKind, value: u32| {
        let mut payload = 0x01bfu16.to_le_bytes().to_vec();
        payload.extend_from_slice(&value.to_le_bytes());
        wire::encode(ty.raw(), 3, 1, &payload).unwrap()
    };
    wire::container(
        RecordKind::SpContainer.raw(),
        0,
        &[
            wire::encode(RecordKind::Sp.raw(), 2, 1, &[0; 8]).unwrap(),
            flags(RecordKind::Opt, 0x0010_0000),
            flags(RecordKind::TertiaryOpt, other),
        ],
    )
    .unwrap()
}

#[test]
fn solid_paint_overrides_only_an_inherited_pattern() {
    let mut fields = Fields::default();
    let mut defaults =
        DrawingDefaults::read(Some(0), &Default::default(), Limits::default()).unwrap();
    defaults.values.insert(Id::FillType.raw(), 7);
    let change = DrawingChange::Fill(Some([255, 170, 0]));
    fields.apply(&change, &defaults).unwrap();
    assert_eq!(fields.get(Id::FillType).unwrap(), Some(0));
    assert_eq!(defaults.scalar(Id::FillType), Some(7));
    fields.set(Id::FillType, 7).unwrap();
    assert!(fields.apply(&change, &defaults).is_err());
}

#[test]
fn only_competing_boolean_bits_block_the_change() {
    let paint = DrawingChange::Fill(Some([2, 4, 6]));
    let change = std::slice::from_ref(&paint);
    let different = shape_with_fill_flags(0x0060_0000);
    let result = rewrite(
        &different,
        change,
        Limits::default(),
        &Default::default(),
        false,
    )
    .unwrap();
    assert_eq!(
        wire::child_list(&different).unwrap().last(),
        wire::child_list(&result).unwrap().last()
    );
    let competing = shape_with_fill_flags(0x0010_0000);
    assert!(matches!(
        rewrite(
            &competing,
            change,
            Limits::default(),
            &Default::default(),
            false
        ),
        Err(Error::Refused(Refusal::UnsupportedElement { .. }))
    ));
    assert!(
        rewrite(
            &competing,
            &[DrawingChange::Name("Fresh".into())],
            Limits::default(),
            &Default::default(),
            false
        )
        .is_ok()
    );
}
