use super::*;

fn fixture(two: bool) -> Edit {
    let mut builder = crate::Builder::new();
    let sheet = builder.add_worksheet("Data").unwrap();
    builder.write_number(sheet, 0, 0, 1.25).unwrap();
    builder.write_number(sheet, 0, 1, 3.25).unwrap();
    builder.write_formula(sheet, 1, 0, "A1+1").unwrap();
    builder
        .write_string(sheet, 2, 0, &"漢".repeat(9000))
        .unwrap();
    if two {
        let other = builder.add_worksheet("Other").unwrap();
        builder.write_number(other, 0, 0, 42.0).unwrap();
    }
    let mut edit = builder.build().unwrap().edit_sheet_features().unwrap();
    edit.ensure_ready().unwrap();
    edit
}

fn change() -> CellAppearance {
    let mut change = CellAppearance::default();
    change.font.bold = Some(true);
    change.font.name = Some("New Font".into());
    change.number_format = Some("0.000".into());
    change
}

fn target() -> (usize, Reference) {
    (0, Reference::new(0, 0).unwrap())
}

fn refused_unchanged(edit: &mut Edit) {
    let bytes = edit.stream.clone();
    let result = edit.set_cell_appearance(&[target()], &change());
    assert!(matches!(result, Err(Error::Refused(_))), "{result:?}");
    assert_eq!(edit.stream, bytes);
    assert_eq!(edit.operations, 0);
}

#[test]
fn repeated_or_continued_targets_and_shared_tabs_are_not_rewritten() {
    for kind in [stream::CONTINUE, stream::CONTINUE_FRT12, 0x0203] {
        let mut edit = fixture(false);
        let (_, sheet) = edit.sheet(0).unwrap();
        let first = sheet
            .records
            .iter()
            .find(|r| matches!(r.kind, 0x0203 | 0x027e | 0x00bd))
            .unwrap();
        edit.stream.splice(
            first.end..first.end,
            stream::record(kind, &[0; 14]).unwrap(),
        );
        refused_unchanged(&mut edit);
    }
    let mut edit = fixture(true);
    refused_unchanged(&mut edit);
    let globals = globals(&edit.stream).unwrap();
    let at = globals.bounds[1].record.start + 4;
    edit.stream[at..at + 4].copy_from_slice(&(globals.bounds[0].position as u32).to_le_bytes());
    refused_unchanged(&mut edit);
}

#[test]
fn private_resources_preserve_continue_and_unknown_bytes() {
    let mut edit = fixture(false);
    let (_, sheet) = edit.sheet(0).unwrap();
    let at = sheet.records[sheet.eof()].start;
    let opaque = [
        stream::record(0x7ffa, b"opaque").unwrap(),
        stream::record(stream::CONTINUE, b"more").unwrap(),
    ]
    .concat();
    edit.stream.splice(at..at, opaque.clone());
    let preserved = |bytes: &[u8]| {
        globals(bytes)
            .unwrap()
            .records
            .iter()
            .filter(|r| matches!(r.kind, SST | stream::CONTINUE))
            .flat_map(|r| r.bytes(bytes).iter().copied())
            .collect::<Vec<_>>()
    };
    let shared = preserved(&edit.stream);
    assert!(shared.len() > 8224);
    let before = Styles::read(&edit.stream, &globals(&edit.stream).unwrap()).unwrap();
    let targets = [
        target(),
        (0, Reference::new(1, 0).unwrap()),
        (0, Reference::new(2, 0).unwrap()),
    ];
    edit.set_cell_appearance(&targets, &change()).unwrap();
    let after = Styles::read(&edit.stream, &globals(&edit.stream).unwrap()).unwrap();
    assert_eq!(before.fonts, after.fonts[..before.fonts.len()]);
    assert_eq!(before.xfs, after.xfs[..before.xfs.len()]);
    assert_eq!(after.fonts.len(), before.fonts.len() + 1);
    assert_eq!(after.xfs.len(), before.xfs.len() + 1);
    assert_eq!(preserved(&edit.stream), shared);
    assert!(edit.stream.windows(opaque.len()).any(|w| w == opaque));
    let bytes = edit.stream.clone();
    edit.set_cell_appearance(&targets, &change()).unwrap();
    assert_eq!(bytes, edit.stream);
}

#[test]
fn a_single_packed_member_changes_only_its_xf() {
    for (kind, stride) in [(0x00bd, 6), (0x00be, 2)] {
        let mut edit = fixture(false);
        let (_, sheet) = edit.sheet(0).unwrap();
        let mut members = sheet
            .records
            .iter()
            .filter(|r| matches!(r.kind, 0x0203 | 0x027e | 0x00bd));
        let first = members.next().unwrap();
        let end = if first.kind == 0x00bd {
            first.end
        } else {
            members.next().unwrap().end
        };
        let mut p = vec![0u8; 6 + stride * 2];
        p[4] = 15;
        p[4 + stride] = 15;
        p[4 + stride * 2] = 1;
        stream::splice(
            &mut edit.stream,
            first.start,
            end,
            &stream::record(kind, &p).unwrap(),
        )
        .unwrap();
        edit.set_cell_appearance(&[target()], &change()).unwrap();
        let (_, sheet) = edit.sheet(0).unwrap();
        let after = sheet.records[sheet.find(kind).unwrap()].payload(&edit.stream);
        assert_ne!(u16_at(after, 4), 15);
        assert_eq!(&after[..4], &p[..4]);
        assert_eq!(&after[6..], &p[6..]);
    }
}

#[test]
fn an_unindexed_neighbor_keeps_its_exact_bytes_when_the_globals_grow() {
    let mut edit = fixture(true);
    let (_, layout) = edit.sheet(1).unwrap();
    let index = layout.records[layout.find(INDEX).unwrap()];
    edit.stream.drain(index.start..index.end);
    let neighbor = |edit: &Edit| {
        let (globals, layout) = edit.sheet(1).unwrap();
        edit.stream[globals.worksheet(1).unwrap()..layout.records[layout.eof()].end].to_vec()
    };
    let before = neighbor(&edit);
    edit.set_cell_appearance(&[target()], &change()).unwrap();
    assert_eq!(neighbor(&edit), before);
}

#[test]
fn an_extended_or_continued_resource_is_never_copied() {
    let mut edit = fixture(false);
    let g = globals(&edit.stream).unwrap();
    let pos = table(&g, XF).unwrap()[15].start;
    edit.stream[pos + 4 + 17] |= 2;
    refused_unchanged(&mut edit);
    for kind in [FONT, FORMAT, XF] {
        let mut edit = fixture(false);
        let g = globals(&edit.stream).unwrap();
        let end = table(&g, kind).unwrap().last().unwrap().end;
        stream::splice(
            &mut edit.stream,
            end,
            end,
            &stream::record(stream::CONTINUE, b"suffix").unwrap(),
        )
        .unwrap();
        refused_unchanged(&mut edit);
    }
}
