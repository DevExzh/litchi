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
fn built_in_codes_reuse_their_id_without_growing_the_format_table() {
    let edit = fixture(false);
    let mut styles = Styles::read(&edit.stream, &globals(&edit.stream).unwrap()).unwrap();
    for (code, id) in [("0.00", 2), ("0%", 9), ("@", 49)] {
        assert_eq!(styles.number_format(code).unwrap(), id);
    }
    assert!(styles.new_formats.is_empty());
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

#[test]
fn appending_a_font_cannot_activate_unrelated_string_runs() {
    let mut builder = crate::Builder::new();
    let data = builder.add_worksheet("Data").unwrap();
    builder.write_number(data, 0, 0, 7.0).unwrap();
    builder.write_string(data, 1, 0, "A").unwrap();
    let package = builder.build().unwrap();
    for phonetic in [false, true] {
        for id in [0_u16, 5, 6] {
            let mut edit = package.edit_sheet_features().unwrap();
            edit.ensure_ready().unwrap();
            let g = globals(&edit.stream).unwrap();
            let record = g.records[g.first(SST).unwrap()];
            let mut payload = vec![1, 0, 0, 0, 1, 0, 0, 0, 1, 0];
            if phonetic {
                payload.extend([4, 16, 0, 0, 0, b'A']);
                for value in [1, 12, id, 0, 0, 1, 1, 0x3042] {
                    payload.extend(value.to_le_bytes());
                }
            } else {
                payload.extend([8, 1, 0, b'A', 0, 0]);
                payload.extend(id.to_le_bytes());
            }
            stream::splice(
                &mut edit.stream,
                record.start,
                record.end,
                &stream::record(SST, &payload).unwrap(),
            )
            .unwrap();
            if id == 5 {
                refused_unchanged(&mut edit);
                let mut reuse = CellAppearance::default();
                reuse.font.bold = Some(true);
                edit.set_cell_appearance(&[target()], &reuse).unwrap();
            } else {
                edit.set_cell_appearance(&[target()], &change()).unwrap();
            }
            let g = globals(&edit.stream).unwrap();
            assert_eq!(
                g.records[g.first(SST).unwrap()].payload(&edit.stream),
                payload
            );
            assert_eq!(table(&g, FONT).unwrap().len(), if id == 5 { 4 } else { 5 });
        }
    }
}

#[test]
fn worksheet_phonetic_and_drawing_text_fonts_also_reserve_their_slots() {
    let mut txo = vec![0u8; 18];
    txo[10] = 1;
    txo[12] = 16;
    let mut runs = vec![0u8; 16];
    runs[2] = 5;
    runs[8] = 1;
    let drawing = [
        stream::record(stream::TXO, &txo).unwrap(),
        stream::record(stream::CONTINUE, &[0, b'A']).unwrap(),
        stream::record(stream::CONTINUE, &runs).unwrap(),
    ]
    .concat();
    for extra in [
        stream::record(
            crate::phonetic_info::PHONETIC_INFO_RECORD_TYPE,
            &[5, 0, 0, 0, 0, 0],
        )
        .unwrap(),
        drawing,
    ] {
        let mut edit = fixture(false);
        let (_, sheet) = edit.sheet(0).unwrap();
        let at = sheet.records[sheet.eof()].start;
        edit.stream.splice(at..at, extra);
        refused_unchanged(&mut edit);
    }
}

#[test]
fn style_growth_relocates_index_fields_and_keeps_neighbor_records() {
    let mut edit = fixture(true);
    let (before, neighbor) = edit.sheet(1).unwrap();
    let original = edit.stream.clone();
    edit.set_cell_appearance(&[target()], &change()).unwrap();
    let (after, relocated) = edit.sheet(1).unwrap();
    let delta = edit.stream.len() - original.len();
    assert!(delta > 0);
    for (a, b) in before.bounds.iter().zip(&after.bounds) {
        assert_eq!(a.position + delta, b.position);
    }
    assert_eq!(neighbor.records.len(), relocated.records.len());
    let mut pointers = 0;
    for (a, b) in neighbor.records.iter().zip(&relocated.records) {
        assert_eq!(a.start + delta, b.start);
        if a.kind == INDEX {
            let old = a.payload(&original);
            let new = b.payload(&edit.stream);
            assert_eq!(old[..12], new[..12]);
            for at in (12..old.len()).step_by(4) {
                let pos = u32_at(old, at) as usize;
                assert_eq!(u32_at(new, at) as usize, pos + delta);
                assert_eq!(
                    u16_at(&edit.stream, pos + delta),
                    if at == 12 { 0x55 } else { 0xd7 }
                );
                pointers += 1;
            }
        } else {
            assert_eq!(a.bytes(&original), b.bytes(&edit.stream));
        }
    }
    assert!(pointers >= 2);
    let mut corrupt = fixture(true);
    let index = neighbor.records[neighbor.find(INDEX).unwrap()];
    corrupt.stream[index.start + 16..index.start + 20].copy_from_slice(&1u32.to_le_bytes());
    refused_unchanged(&mut corrupt);
}

#[test]
fn a_dangling_font_x_in_a_real_chart_blocks_only_the_colliding_slot() {
    let package = crate::Package::from_bytes(include_bytes!(
        "../../../../../../test-data/ole/xls/SimpleChart.xls"
    ))
    .unwrap();
    for collision in [false, true] {
        let mut edit = package.edit_sheet_features().unwrap();
        edit.ensure_ready().unwrap();
        let (globals, sheet) = edit.sheet(0).unwrap();
        let next = logical_font_index(table(&globals, FONT).unwrap().len()).unwrap();
        let chart = sheet
            .records
            .iter()
            .skip(1)
            .find(|r| r.kind == stream::BOF)
            .unwrap();
        let inner = stream::substream(&edit.stream, chart.start).unwrap();
        let font = inner.iter().find(|r| r.kind == 0x1026).unwrap();
        let index = if collision { next } else { next + 1 };
        edit.stream[font.start + 4..font.end].copy_from_slice(&index.to_le_bytes());
        if collision {
            refused_unchanged(&mut edit);
        } else {
            let original = chart.bytes(&edit.stream).to_vec();
            edit.set_cell_appearance(&[target()], &change()).unwrap();
            let (_, sheet) = edit.sheet(0).unwrap();
            let after = sheet
                .records
                .iter()
                .skip(1)
                .find(|r| r.kind == stream::BOF)
                .unwrap();
            assert_eq!(after.bytes(&edit.stream), original);
        }
    }
}

fn chart_with(records: &[Vec<u8>]) -> Edit {
    let mut edit = fixture(true);
    let (_, sheet) = edit.sheet(1).unwrap();
    let at = sheet.records[sheet.eof()].start;
    let mut bof = [0u8; 16];
    bof[..4].copy_from_slice(&[0, 6, 0x20, 0]);
    let mut chart = stream::record(stream::BOF, &bof).unwrap();
    chart.extend(stream::record(0x1002, &[0; 16]).unwrap());
    chart.extend(stream::record(0x1033, &[]).unwrap());
    for record in records {
        chart.extend_from_slice(record);
    }
    chart.extend(stream::record(0x1034, &[]).unwrap());
    chart.extend(stream::record(stream::EOF, &[]).unwrap());
    edit.stream.splice(at..at, chart);
    edit
}

#[test]
fn embedded_chart_text_reserves_fonts_across_worksheets() {
    for id in [5_u8, 6] {
        let basis = [120, 0, 80, 0, 200, 0, 0, 0, id, 0];
        let mut txo = [0; 18];
        txo[10] = 1;
        txo[12] = 16;
        let mut runs = [0; 16];
        runs[2] = id;
        runs[8] = 1;
        for record in [
            stream::record(0x1026, &[id, 0]).unwrap(),
            stream::record(0x1050, &[2, 0, 0, 0, 1, 0, 1, 0, id, 0]).unwrap(),
            stream::record(0x1060, &basis).unwrap(),
            stream::record(0x1068, &basis).unwrap(),
            stream::record(0x085a, &[0x5a, 8, 0, 0, 9, 0, 1, 0, 1, 0, id, 0]).unwrap(),
            stream::record(0x0851, &[0x51, 8, 0, 0, 0x26, 0x10, 2, 0, id, 0, 0, 0]).unwrap(),
            [
                stream::record(stream::TXO, &txo).unwrap(),
                stream::record(stream::CONTINUE, &[0, b'X']).unwrap(),
                stream::record(stream::CONTINUE, &runs).unwrap(),
            ]
            .concat(),
        ] {
            let mut edit = chart_with(&[record]);
            if id == 5 {
                refused_unchanged(&mut edit);
            } else {
                edit.set_cell_appearance(&[target()], &change()).unwrap();
            }
        }
    }
}

#[test]
fn ambiguous_chart_records_refuse_font_growth_but_allow_reuse() {
    for (kind, data) in [
        (0x1026, vec![0]),
        (0x1060, vec![0; 9]),
        (0x1050, vec![2, 0, 0, 0, 1, 0]),
        (0x085a, vec![0x5a, 8, 0, 0, 9, 0, 1, 0]),
        (0x0851, vec![0; 6]),
        (0x1033, vec![]),
        (FONT, vec![0; 20]),
        (0x7777, vec![5, 0]),
    ] {
        let mut edit = chart_with(&[stream::record(kind, &data).unwrap()]);
        refused_unchanged(&mut edit);
        let mut reuse = CellAppearance::default();
        reuse.font.bold = Some(true);
        edit.set_cell_appearance(&[target()], &reuse).unwrap();
    }
}

fn with_chart_tabs() -> Edit {
    let bytes =
        include_bytes!("../../../../../../test-data/poi/test-data/spreadsheet/44010-TwoCharts.xls");
    let package = crate::Package::from_bytes(bytes).unwrap();
    let mut edit = package.edit_sheet_features().unwrap();
    edit.ensure_ready().unwrap();
    edit
}

#[test]
fn chart_tabs_move_intact_and_never_supply_cell_targets() {
    let mut edit = with_chart_tabs();
    let before = edit.stream.clone();
    let g = globals(&before).unwrap();
    let c3 = Reference::new(2, 2).unwrap();
    for sheet in [1, 2] {
        assert!(matches!(
            edit.set_cell_appearance(&[(0, c3), (sheet, target().1)], &change()),
            Err(Error::Refused(_))
        ));
        assert_eq!(edit.stream, before);
    }
    edit.set_cell_appearance(&[(0, c3)], &change()).unwrap();
    let commit = edit.commit().unwrap();
    let after = commit.package().workbook_stream().unwrap();
    let updated = globals(&after).unwrap();
    let delta = after.len() - before.len();
    assert!(delta > 0);
    for sheet in [1, 2] {
        let start = g.bounds[sheet].position;
        let end = stream::chart_sheet_end(&before, start).unwrap();
        assert_eq!(updated.bounds[sheet].position, start + delta);
        assert_eq!(before[start..end], after[start + delta..end + delta]);
    }
}

#[test]
fn chart_sheet_fonts_and_boundaries_are_checked_before_publication() {
    let c3 = (0, Reference::new(2, 2).unwrap());
    for defect in ["font", "bof", "overlap", "window"] {
        let mut edit = with_chart_tabs();
        let g = globals(&edit.stream).unwrap();
        let start = g.bounds[2].position;
        let records = stream::substream(&edit.stream, start).unwrap();
        let field = |kind| records.iter().find(|r| r.kind == kind).unwrap().start + 4;
        match defect {
            "font" => {
                let id = logical_font_index(table(&g, FONT).unwrap().len()).unwrap();
                let pos = field(0x1026);
                edit.stream[pos..pos + 2].copy_from_slice(&id.to_le_bytes());
            },
            "bof" => edit.stream[start + 6] = 0x10,
            "overlap" => {
                let pos = g.bounds[2].record.start + 4;
                edit.stream[pos..pos + 4]
                    .copy_from_slice(&(g.bounds[1].position as u32).to_le_bytes());
            },
            _ => {
                let pos = field(stream::WINDOW2);
                edit.stream[pos - 2..pos].copy_from_slice(&9u16.to_le_bytes());
                edit.stream.remove(pos + 9);
            },
        }
        let before = edit.stream.clone();
        assert!(
            matches!(
                edit.set_cell_appearance(&[c3], &change()),
                Err(Error::Refused(_))
            ),
            "{defect}"
        );
        assert_eq!(edit.stream, before);
        assert_eq!(edit.operations, 0);
    }
}

#[test]
fn legend_exception_leaves_the_following_font_visible_to_the_scanner() {
    let legend = |font| {
        chart_with(&[
            stream::record(0x1043, &[0, 0, 2, 0]).unwrap(),
            stream::record(0x1033, &[]).unwrap(),
            stream::record(0x1025, &[0; 32]).unwrap(),
            stream::record(0x1033, &[]).unwrap(),
            stream::record(0x104f, &[0; 20]).unwrap(),
            stream::record(0x1026, &[font, 0]).unwrap(),
            stream::record(0x1051, &[0; 8]).unwrap(),
            stream::record(0x1034, &[]).unwrap(),
            stream::record(0x1034, &[]).unwrap(),
        ])
    };
    let mut safe = legend(1);
    safe.set_cell_appearance(&[target()], &change()).unwrap();
    refused_unchanged(&mut legend(5));
    for length in [3, 5] {
        refused_unchanged(&mut chart_with(&[
            stream::record(0x1043, &vec![0; length]).unwrap()
        ]));
    }
}

#[test]
fn only_a_proven_terminal_chart_run_can_release_its_font_slot() {
    let bytes = include_bytes!("../../../../../../test-data/ole/xls/WithFormattedGraphTitle.xls");
    let package = crate::Package::from_bytes(bytes).unwrap();
    for (run, linked, allowed) in [
        (0, false, false),
        (1, false, false),
        (2, true, false),
        (2, false, true),
    ] {
        let mut edit = package.edit_sheet_features().unwrap();
        edit.ensure_ready().unwrap();
        let (g, sheet) = edit.sheet(0).unwrap();
        let next = logical_font_index(table(&g, FONT).unwrap().len()).unwrap();
        let chart = sheet
            .records
            .iter()
            .skip(1)
            .find(|r| r.kind == stream::BOF)
            .unwrap();
        let inner = stream::substream(&edit.stream, chart.start).unwrap();
        let runs = inner.iter().position(|r| r.kind == 0x1050).unwrap();
        assert_eq!(u16_at(inner[runs].payload(&edit.stream), 10), 15);
        let field = inner[runs].start + 8 + 4 * run;
        edit.stream[field..field + 2].copy_from_slice(&next.to_le_bytes());
        if linked {
            let source = inner[runs + 1];
            assert_eq!(source.kind, 0x1051);
            edit.stream[source.start + 5] = 2;
        }
        if !allowed {
            refused_unchanged(&mut edit);
            continue;
        }
        let original = chart.bytes(&edit.stream).to_vec();
        edit.set_cell_appearance(&[target()], &change()).unwrap();
        let (_, sheet) = edit.sheet(0).unwrap();
        let after = sheet
            .records
            .iter()
            .skip(1)
            .find(|r| r.kind == stream::BOF)
            .unwrap();
        assert_eq!(after.bytes(&edit.stream), original);
        assert_eq!(
            table(&globals(&edit.stream).unwrap(), FONT).unwrap().len(),
            usize::from(next)
        );
    }
}

#[test]
fn terminal_runs_use_utf16_units_and_require_an_unambiguous_label() {
    let chart = |start: u8, duplicate: bool| {
        let text = stream::record(0x100d, &[0, 0, 3, 1, b'A', 0, 0x3d, 0xd8, 0x00, 0xde]).unwrap();
        let mut label = vec![
            stream::record(0x1025, &[0; 32]).unwrap(),
            stream::record(0x1033, &[]).unwrap(),
            stream::record(0x104f, &[0; 20]).unwrap(),
            stream::record(0x1050, &[2, 0, 0, 0, 1, 0, start, 0, 5, 0]).unwrap(),
            stream::record(0x1051, &[0, 1, 0, 0, 0, 0, 0, 0]).unwrap(),
            text.clone(),
        ];
        if duplicate {
            label.push(text);
        }
        label.push(stream::record(0x1034, &[]).unwrap());
        chart_with(&label)
    };
    chart(3, false)
        .set_cell_appearance(&[target()], &change())
        .unwrap();
    refused_unchanged(&mut chart(2, false));
    refused_unchanged(&mut chart(3, true));
    refused_unchanged(&mut chart(4, false));
}

fn with_legacy_ext_sst() -> Edit {
    let mut edit = fixture(false);
    let g = globals(&edit.stream).unwrap();
    let sst = g.first(SST).unwrap();
    let start = g.records[sst].start;
    let end = g.records[sst + 1..]
        .iter()
        .find(|r| r.kind != stream::CONTINUE)
        .unwrap()
        .start;
    let mut strings = vec![9, 0, 0, 0, 9, 0, 0, 0];
    for letter in b'A'..=b'H' {
        strings.extend([1, 0, 0, letter]);
    }
    let mut group = stream::record(SST, &strings).unwrap();
    let next = start + group.len();
    group.extend(stream::record(stream::CONTINUE, &[1, 0, 0, b'I']).unwrap());
    let mut ext = 8u16.to_le_bytes().to_vec();
    for (record, offset) in [(start, 12u16), (next, 4)] {
        ext.extend(((record + usize::from(offset)) as u32).to_le_bytes());
        ext.extend(offset.to_le_bytes());
        ext.extend([0x47, 0xa3]);
    }
    // One plausible pointer and one that would overflow on relocation.
    ext.extend_from_within(2..10);
    ext.extend([0xff; 8]);
    group.extend(stream::record(EXT_SST, &ext).unwrap());
    stream::splice(&mut edit.stream, start, end, &group).unwrap();
    edit
}

#[test]
fn legacy_ext_sst_moves_only_live_buckets_and_preserves_reserved_bytes() {
    for font in [false, true] {
        let mut edit = with_legacy_ext_sst();
        let index = |data: &[u8]| {
            let g = globals(data).unwrap();
            g.records[g.first(EXT_SST).unwrap()].payload(data).to_vec()
        };
        let mut expected = index(&edit.stream);
        let before = edit.stream.len();
        let mut style = change();
        if !font {
            style.font = FontChange::default();
        }
        edit.set_cell_appearance(&[target()], &style).unwrap();
        let delta = (edit.stream.len() - before) as u32;
        assert!(delta > 0);
        for field in [2, 10] {
            let shifted = u32_at(&expected, field) + delta;
            expected[field..field + 4].copy_from_slice(&shifted.to_le_bytes());
        }
        assert_eq!(index(&edit.stream), expected);
        edit.commit().unwrap();
    }
}

#[test]
fn malformed_live_ext_sst_buckets_refuse_atomically() {
    for defect in ["zero stride", "short prefix", "offset", "end", "underflow"] {
        let mut edit = with_legacy_ext_sst();
        let g = globals(&edit.stream).unwrap();
        let ext = g.records[g.first(EXT_SST).unwrap()];
        let at = ext.start + 4;
        let data = &mut edit.stream[at..ext.end];
        match defect {
            "zero stride" => data[..2].fill(0),
            "short prefix" => data[0] = 1,
            "offset" => data[14] = 5,
            "end" => {
                data[10..14].copy_from_slice(&(ext.start as u32).to_le_bytes());
                data[14] = 8;
            },
            _ => data[10..14].fill(0),
        }
        refused_unchanged(&mut edit);
    }
}

#[test]
fn empty_merge_list_is_inert_only_when_complete() {
    for data in [&[0, 0][..], &[0], &[0, 0, 1], &[1, 0]] {
        let mut edit = fixture(false);
        let (_, sheet) = edit.sheet(0).unwrap();
        let at = sheet.records[sheet.eof()].start;
        let record = stream::record(crate::merged_cells::RECORD_TYPE, data).unwrap();
        edit.stream.splice(at..at, record.clone());
        if data == [0, 0] {
            edit.set_cell_appearance(&[target()], &change()).unwrap();
            let (_, sheet) = edit.sheet(0).unwrap();
            assert_eq!(sheet.records[sheet.eof() - 1].bytes(&edit.stream), record);
        } else {
            refused_unchanged(&mut edit);
        }
    }
}

#[test]
fn empty_chart_label_keeps_the_placeholder_font_reserved() {
    let mut edit = chart_with(&[
        stream::record(0x1025, &[0; 32]).unwrap(),
        stream::record(0x1033, &[]).unwrap(),
        stream::record(0x104f, &[0; 20]).unwrap(),
        stream::record(0x1050, &[1, 0, 0, 0, 5, 0]).unwrap(),
        stream::record(0x1051, &[0, 1, 0, 0, 0, 0, 0, 0]).unwrap(),
        stream::record(0x100d, &[0, 0, 0, 0]).unwrap(),
        stream::record(0x1034, &[]).unwrap(),
    ]);
    refused_unchanged(&mut edit);
}

#[test]
fn large_cached_chart_series_still_protect_late_font_references() {
    let cache = stream::record(0x0203, &[0; 14]).unwrap().repeat(9000);
    for font in [1, 5] {
        let mut edit = chart_with(&[cache.clone(), stream::record(0x1026, &[font, 0]).unwrap()]);
        if font == 5 {
            refused_unchanged(&mut edit);
        } else {
            edit.set_cell_appearance(&[target()], &change()).unwrap();
        }
    }
}

#[test]
fn font_free_chart_records_do_not_hide_later_references() {
    let mut records = Vec::new();
    for (kind, size) in [
        (0x01ba, 9),
        (0x1063, 2),
        (0x0862, 20),
        (0x00ed, 28),
        (0x0205, 8),
        (0x0801, 32),
        (0x0013, 2),
        (0x0063, 2),
        (0x00dd, 2),
        (0x0857, 16),
        (0x01aa, 64),
        (0x01ab, 2),
        (0x103c, 14),
    ] {
        records.push(stream::record(kind, &vec![0; size]).unwrap());
    }
    for kind in [0x004d, 0x1066] {
        records.push(stream::record(kind, &[0; 8]).unwrap());
        for _ in 0..2 {
            records.push(stream::record(stream::CONTINUE, &[5, 0]).unwrap());
        }
    }
    for low in [0x33, 0x34] {
        records
            .push(stream::record(0x0851, &[0x51, 8, 0, 0, low, 0x10, 0, 0, 0, 0, 0, 0]).unwrap());
    }
    chart_with(&records)
        .set_cell_appearance(&[target()], &change())
        .unwrap();
    records.push(stream::record(0x1026, &[5, 0]).unwrap());
    refused_unchanged(&mut chart_with(&records));
    for kind in [0x1063, 0x01ba] {
        refused_unchanged(&mut chart_with(&[
            stream::record(kind, &[0; 2]).unwrap(),
            stream::record(stream::CONTINUE, &[5, 0]).unwrap(),
        ]));
    }
}

#[test]
fn nested_chart_sheet_fonts_and_boundaries_are_independent() {
    let c3 = (0, Reference::new(2, 2).unwrap());
    for defect in ["none", "font", "local", "bof", "eof", "group"] {
        let mut edit = with_chart_tabs();
        let g = globals(&edit.stream).unwrap();
        let start = g.bounds[2].position;
        let at = stream::chart_sheet_end(&edit.stream, start).unwrap() - 4;
        let next = logical_font_index(table(&g, FONT).unwrap().len()).unwrap();
        let mut header = [0; 16];
        header[..4].copy_from_slice(&[0, 6, 0x20, 0]);
        if defect == "bof" {
            header[2] = 0x10;
        }
        let mut inner = stream::record(stream::BOF, &header).unwrap();
        inner.extend(stream::record(0x1002, &[0; 16]).unwrap());
        inner.extend(stream::record(0x1033, &[]).unwrap());
        let id = if defect == "font" { next } else { 1 };
        inner.extend(stream::record(0x1026, &id.to_le_bytes()).unwrap());
        if defect == "local" {
            inner.extend(stream::record(FONT, &[0; 20]).unwrap());
        }
        if defect != "group" {
            inner.extend(stream::record(0x1034, &[]).unwrap());
        }
        let eof: &[u8] = if defect == "eof" { &[0, 0] } else { &[] };
        inner.extend(stream::record(stream::EOF, eof).unwrap());
        edit.stream.splice(at..at, inner.iter().copied());
        let before = edit.stream.clone();
        let result = edit.set_cell_appearance(&[c3], &change());
        if defect == "none" {
            result.unwrap();
            let delta = edit.stream.len() - before.len();
            assert_eq!(&edit.stream[at + delta..at + delta + inner.len()], inner);
            edit.commit().unwrap();
        } else {
            assert!(matches!(result, Err(Error::Refused(_))), "{defect}");
            assert_eq!(before, edit.stream);
            assert_eq!(edit.operations, 0);
        }
    }
}

#[test]
fn unpadded_chart_wrappers_are_limited_to_empty_group_markers() {
    let wrapped = |kind, len| stream::record(0x0851, &[0x51, 8, 0, 0, kind, 0x10, len, 0]).unwrap();
    chart_with(&[wrapped(0x33, 0), wrapped(0x34, 0)])
        .set_cell_appearance(&[target()], &change())
        .unwrap();
    for bad in [wrapped(0x33, 1), wrapped(0x26, 0), wrapped(0x26, 2)] {
        refused_unchanged(&mut chart_with(&[bad]));
    }
    refused_unchanged(&mut chart_with(&[
        wrapped(0x33, 0),
        stream::record(0x0851, &[0x51, 8, 0, 0, 0x26, 0x10, 2, 0, 5, 0, 0, 0]).unwrap(),
        wrapped(0x34, 0),
    ]));
}

#[test]
fn pivot_ranges_and_secondary_pie_masks_are_font_free() {
    let mut records = vec![
        stream::record(0x1048, &[0; 8]).unwrap(),
        stream::record(0x1067, &[4, 0, 6]).unwrap(),
        stream::record(0x1067, &[8, 0, 5, 0]).unwrap(),
    ];
    chart_with(&records)
        .set_cell_appearance(&[target()], &change())
        .unwrap();
    records.push(stream::record(0x1026, &[5, 0]).unwrap());
    refused_unchanged(&mut chart_with(&records));
    for bad in [
        stream::record(0x1048, &[0; 7]),
        stream::record(0x1067, &[8, 0, 0]),
    ] {
        refused_unchanged(&mut chart_with(&[bad.unwrap()]));
    }
}

#[test]
fn null_index_placeholders_still_allow_unrelated_defined_names() {
    let bytes = include_bytes!("../../../../../../test-data/workbook-display/formatted-sheets.xls");
    let package = crate::Package::from_bytes(bytes).unwrap();
    let mut edit = package.edit_sheet_features().unwrap();
    edit.ensure_ready().unwrap();
    refused_unchanged(&mut edit);
    let index = |data: &[u8]| {
        let g = globals(data).unwrap();
        g.records[g.first(EXT_SST).unwrap()].payload(data).to_vec()
    };
    let before = index(&edit.stream);
    assert!(before[2..].iter().all(|&b| b == 0));
    edit.add_defined_name("Totals", "Summary!$A$1:$B$4", None)
        .unwrap();
    assert_eq!(before, index(&edit.stream));
    let saved = edit.commit().unwrap().into_package();
    assert_eq!(saved.reader_ref().unwrap().defined_names().len(), 1);
}

fn with_stub_index() -> Edit {
    let mut builder = crate::Builder::new();
    let sheet = builder.add_worksheet("Data").unwrap();
    for row in 0..24 {
        builder
            .write_string(sheet, row, 0, &format!("text{row}"))
            .unwrap();
    }
    let mut edit = builder.build().unwrap().edit_sheet_features().unwrap();
    edit.ensure_ready().unwrap();
    let g = globals(&edit.stream).unwrap();
    let sst = g.records[g.first(SST).unwrap()];
    assert_eq!(u32_at(sst.payload(&edit.stream), 4), 24);
    // Excel 97 can leave two stale entries even when three or more are required.
    let mut stub = 8u16.to_le_bytes().to_vec();
    for (position, offset) in [(0x07a2u32, 12u16), (0x081d, 135)] {
        stub.extend(position.to_le_bytes());
        stub.extend(offset.to_le_bytes());
        stub.extend([0, 0]);
    }
    stream::splice(
        &mut edit.stream,
        sst.end,
        sst.end,
        &stream::record(EXT_SST, &stub).unwrap(),
    )
    .unwrap();
    edit
}

#[test]
fn stub_ext_sst_allows_notes_filters_and_defined_names() {
    use crate::sheet_features::{Area, FeatureSet};
    let area = Area::new(0, 0, 2, 1);
    for feature in ["comment", "filter", "name"] {
        let mut edit = with_stub_index();
        let g = globals(&edit.stream).unwrap();
        let sst = g.records[g.first(SST).unwrap()];
        let mut expected = g.records[g.first(EXT_SST).unwrap()]
            .payload(&edit.stream)
            .to_vec();
        match feature {
            "comment" => {
                edit.add_note(0, 1, 1, "x", "hi").unwrap().unwrap();
            },
            "filter" => edit.set_auto_filter(0, Some(area)).unwrap(),
            _ => edit
                .add_defined_name("Totals", "Data!$A$1:$B$2", None)
                .unwrap(),
        }
        let saved = edit.commit().unwrap().into_package();
        let reopened = crate::Package::from_bytes(&saved.to_bytes().unwrap()).unwrap();
        let bytes = reopened.workbook_stream().unwrap();
        let g = globals(&bytes).unwrap();
        let delta = (g.records[g.first(SST).unwrap()].start - sst.start) as u32;
        assert!(delta > 0, "{feature}");
        for field in [2, 10] {
            let shifted = u32_at(&expected, field) + delta;
            expected[field..field + 4].copy_from_slice(&shifted.to_le_bytes());
        }
        assert_eq!(
            g.records[g.first(EXT_SST).unwrap()].payload(&bytes),
            expected
        );
        match feature {
            "comment" => assert_eq!(
                reopened.sheet_features(0, FeatureSet::NOTES).unwrap().notes[0].text,
                "hi"
            ),
            "filter" => assert_eq!(
                reopened
                    .sheet_features(0, FeatureSet::AUTO_FILTER)
                    .unwrap()
                    .auto_filter
                    .unwrap()
                    .area,
                Some(area)
            ),
            _ => assert_eq!(reopened.reader_ref().unwrap().defined_names().len(), 1),
        }
    }
}

#[test]
fn invalid_index_cannot_overflow_an_unrelated_splice() {
    let mut edit = with_stub_index();
    let g = globals(&edit.stream).unwrap();
    let ext = g.records[g.first(EXT_SST).unwrap()];
    edit.stream[ext.start + 6..ext.start + 10].fill(0xff);
    let at = g.records[g.first(SST).unwrap()].start;
    let extra = stream::record(0x7ffa, b"opaque").unwrap();
    stream::splice(&mut edit.stream, at, at, &extra).unwrap();
    let after = &edit.stream[ext.start + 4 + extra.len()..ext.end + extra.len()];
    assert_eq!(u32_at(after, 2), u32::MAX);
    assert_eq!(u32_at(after, 10), 0x081d + extra.len() as u32);
    refused_unchanged(&mut edit);
}

#[test]
fn run_fonts_skip_four_and_reuse_slots_even_at_capacity() {
    let mut edit = with_legacy_ext_sst();
    let cell = Reference::new(2, 0).unwrap();
    let font = change().font;
    let add = |e: &mut Edit| {
        e.edit_text_run(
            0,
            cell,
            RunEdit::Insert {
                index: None,
                text: "b",
                font: &font,
            },
        )
    };
    add(&mut edit).unwrap();
    let g = globals(&edit.stream).unwrap();
    let fonts = table(&g, FONT).unwrap();
    assert_eq!(fonts.len(), 5);
    let strings = shared_strings(&edit.stream, &g, &mut FontReferences::default()).unwrap();
    assert_eq!(strings.strings.len(), 9);
    assert_eq!(
        strings.properties[0].as_ref().unwrap().formatting_runs[1].font_index,
        5
    );
    let at = fonts.last().unwrap().end;
    let padding = fonts[0].bytes(&edit.stream).repeat(510 - fonts.len());
    stream::splice(&mut edit.stream, at, at, &padding).unwrap();
    add(&mut edit).unwrap();
    let before = edit.stream.clone();
    let mut other = font;
    other.name = Some("Another font".into());
    assert!(
        edit.edit_text_run(
            0,
            cell,
            RunEdit::Set {
                index: 1,
                text: None,
                font: &other
            }
        )
        .is_err()
    );
    assert_eq!(edit.stream, before);
    edit.commit().unwrap();
}

#[test]
fn private_run_edits_keep_the_sst_slot_and_the_following_bucket() {
    let mut edit = with_legacy_ext_sst();
    let cell = Reference::new(2, 0).unwrap();
    let font = FontChange::default();
    edit.edit_text_run(
        0,
        cell,
        RunEdit::Insert {
            index: None,
            text: "x",
            font: &font,
        },
    )
    .unwrap();
    for part in ["漢".repeat(6000), "short".into(), "😀".repeat(5000)] {
        edit.edit_text_run(
            0,
            cell,
            RunEdit::Set {
                index: 1,
                text: Some(&part),
                font: &font,
            },
        )
        .unwrap();
        let g = globals(&edit.stream).unwrap();
        let strings = shared_strings(&edit.stream, &g, &mut FontReferences::default()).unwrap();
        assert_eq!(strings.strings[0], format!("A{part}"));
        assert_eq!(
            strings.strings[1..],
            ["B", "C", "D", "E", "F", "G", "H", "I"]
        );
        let ext = g.records[g.first(EXT_SST).unwrap()].payload(&edit.stream);
        let at = u32_at(ext, 10) as usize;
        assert_eq!(&edit.stream[at..at + 4], &[1, 0, 0, b'I']);
    }
    edit.commit().unwrap();
}

#[test]
fn full_xf_table_still_allows_reuse() {
    let edit = fixture(false);
    let globals = globals(&edit.stream).unwrap();
    let mut styles = Styles::read(&edit.stream, &globals).unwrap();
    let mut change = CellAppearance::default();
    change.format.text_rotation = Some(255);
    let index = styles.change(15, &change, None).unwrap();
    styles.xfs.resize(
        crate::writer::formatting::MAX_XF_RECORDS_WITH_XFCRC,
        styles.xfs[15].clone(),
    );
    assert_eq!(styles.change(15, &change, None).unwrap(), index);
    change.format.text_rotation = Some(45);
    assert!(matches!(
        styles.change(15, &change, None),
        Err(Error::Records(crate::Error::TooMany { .. }))
    ));
}

#[test]
fn mixed_format_changes_reuse_a_private_extended_xf() {
    let bytes = include_bytes!(
        "../../../../../../test-data/microsoft-office/excel/excel-formula-owners.xls"
    );
    let package = crate::Package::from_bytes(bytes).unwrap();
    let mut edit = package.edit_sheet_features().unwrap();
    edit.ensure_ready().unwrap();
    let read = |edit: &Edit| Styles::read(&edit.stream, &globals(&edit.stream).unwrap()).unwrap();
    let before = read(&edit);
    let change = CellAppearance {
        number_format: Some("0.00".into()),
        format: FormatChange {
            text_rotation: Some(90),
            border_all: Some(crate::BorderStyle::Medium),
            ..Default::default()
        },
        ..Default::default()
    };
    for col in [2, 3] {
        edit.set_cell_appearance(&[(0, Reference::new(2, col).unwrap())], &change)
            .unwrap();
    }
    let after = read(&edit);
    let count = before.xfs.len();
    assert_eq!(after.xfs.len(), count + 1);
    assert_eq!(after.xfs[..count], before.xfs);
    let (new, original) = after.formatting.xf_extensions().split_last().unwrap();
    assert_eq!(original, before.formatting.xf_extensions());
    assert_eq!(new.xf_index() as usize, count);
    assert_eq!(
        new.properties(),
        original
            .iter()
            .find(|e| e.xf_index() == 15)
            .unwrap()
            .properties()
    );
    edit.commit().unwrap();
}
