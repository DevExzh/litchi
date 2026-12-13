//! Generated insertion, replacement and deletion across inline and tiled graphs.
use super::*;

#[test]
fn mixed_tile_references_and_execution_bounds_survive_reopen() {
    for seed in 0..720 {
        scenario(seed, false);
    }
}

#[test]
fn interleaved_cell_tiles_preserve_sidecars_and_fit_their_decode_depth() {
    for seed in 0..768 {
        scenario(seed, true);
    }
}

fn scenario(seed: usize, interleaved: bool) {
    let mut x = if interleaved {
        seed as u64 * 91273841 + 315143
    } else {
        seed as u64 * 73737373 + 137
    };
    let mut rnd = |span: usize| {
        x ^= x << 13;
        x ^= x >> 7;
        x ^= x << 17;
        x as usize % span
    };
    let o = 1 + rnd(10);
    let k = if interleaved {
        2 + rnd(23)
    } else {
        match seed % 7 {
            0 => 0,
            1 => 1,
            2 => 1 + rnd(5),
            3 => 6 + rnd(24),
            4 => 16 + rnd(64),
            _ => rnd(16),
        }
    };
    let owneridx = rnd(o);
    let owner = 10 + owneridx as u32;
    let rtiles = seed.is_multiple_of(3) != interleaved;
    let lim = Limits {
        max_source_bytes: 1 << 25,
        max_output_bytes: 1 << 25,
        max_fields: 100_000_000,
        max_work_bytes: 500_000_000,
        max_references: 10_000,
        max_messages: 5000,
        max_hosts: 5000,
        max_precedents: 200_000,
        max_ranges: 25_000,
        max_retained_bytes: 1 << 27,
        max_scratch_bytes: 1 << 27,
        max_allocations: 1_000_000,
        recursion_limit: 64,
    };
    let refs: Vec<u64> = (100..100 + o as u64).collect();
    let mut tracker = Vec::new();
    append_varint(&mut tracker, 5, 0);
    for id in &refs {
        let mut rf = Vec::new();
        append_varint(&mut rf, 1, *id);
        append_message(&mut tracker, 6, &rf).unwrap();
    }
    let mut engine = vec![];
    append_message(&mut engine, 2, &tracker).unwrap();
    let mut owners: Vec<_> = (0..o)
        .map(|index| owner_payload(10 + index as u32, 7))
        .collect();
    let mut ids = if interleaved { vec![6000] } else { vec![] };
    let mut rt = vec![];
    let mut rids = vec![];
    let mut ct = vec![vec![]; k];
    let cid = [256, 16380, 1 << 25, 1 << 55, 1 << 63][rnd(5)];
    if rtiles {
        let mut ref_list = vec![];
        for j in 0..o {
            let id = 1000 + j as u64;
            let mut refer = vec![];
            append_varint(&mut refer, 1, id);
            append_message(&mut ref_list, 1, &refer).unwrap();
            let mut tile = vec![];
            append_varint(&mut tile, 1, 10 + j as u64);
            rt.push(tile);
            rids.push(id);
            ids.push(id);
            if interleaved {
                ids.push(8000 + j as u64);
            }
        }
        append_message(&mut owners[owneridx], 15, &ref_list).unwrap();
    }
    let mut present = vec![false; k];
    let scale = if interleaved {
        let origin = [0, 128, 16_384, 1 << 19, 1 << 25, 1 << 29][rnd(6)];
        let mut links = vec![];
        let mut references = vec![4001];
        for (i, tile) in ct.iter_mut().enumerate() {
            if i == 0 || i >= 2 && rnd(2) == 0 {
                present[i] = true;
                let mut reference = vec![];
                let id = cid + i as u64;
                append_varint(&mut reference, 1, id);
                append_message(&mut links, 1, &reference).unwrap();
                references.extend([id, 4500 + i as u64]);
                *tile = encode_empty_cell_tile(owner, 0, origin + i as u32 * 128, lim).unwrap();
            }
        }
        references.append(&mut ids);
        ids = references;
        append_message(&mut owners[owneridx], 13, &links).unwrap();
        origin
    } else {
        [0, 128, 16_384, 65536, 262144][rnd(5)]
    };
    let original = ids.clone();
    let count = k.max(1) * (1 + rnd(3));
    let keys: Vec<_> = (0..count)
        .map(|j| HostKey {
            owner,
            row: scale + 128 * (j % k.max(1)) as u32 + (j / k.max(1)) as u32,
            column: 15,
        })
        .collect();
    let mut existing = vec![];
    for iter in 0..4 {
        let tag = format!(
            "seed={seed} iter={iter} owners={o} idx={owneridx} tiles={k} tiled_ranges={rtiles} count={count}"
        );
        let cell_src: Vec<_> = ct
            .iter()
            .enumerate()
            .map(|(i, b)| CellTileSource {
                message: SourceMessage {
                    object_id: cid + i as u64,
                    payload: b,
                    object_references: &[],
                },
                source_present: iter != 0 || present[i],
                tile_row_begin: scale + i as u32 * 128,
                tile_column_begin: 0,
            })
            .collect();
        let range_src: Vec<_> = rt
            .iter()
            .enumerate()
            .map(|(i, b)| RangeTileSource {
                message: SourceMessage {
                    object_id: rids[i],
                    payload: b,
                    object_references: &[],
                },
                target_owner: 10 + i as u32,
            })
            .collect();
        let os: Vec<_> = owners
            .iter()
            .enumerate()
            .map(|(i, b)| SourceOwner {
                message: SourceMessage {
                    object_id: refs[i],
                    payload: b,
                    object_references: if i == owneridx { &ids } else { &[] },
                },
                internal_owner: 10 + i as u32,
                uid_lower: 10 + i as u64,
                uid_upper: 11 + i as u64,
                cell_tiles: if i == owneridx { &cell_src } else { &[] },
                range_tiles: if i == owneridx { &range_src } else { &[] },
            })
            .collect();
        let mut psets = vec![];
        let mut rsets = vec![];
        for j in 0..count {
            let mode = if seed % 6 == 0 && iter == 0 {
                0
            } else {
                rnd(6)
            };
            let pc = if interleaved && mode >= 2 {
                rnd(35)
            } else if !interleaved && mode >= 3 {
                rnd(22)
            } else {
                0
            };
            let rc = if mode == 1 || mode == 4 {
                rnd(if count < 5 { 180 } else { 9 })
            } else {
                0
            };
            let mut pp: Vec<_> = (0..pc)
                .map(|i| Precedent {
                    target_owner: 10 + rnd(o) as u32,
                    row: scale + (i * 31 + j) as u32,
                    column: rnd(256) as u32,
                })
                .collect();
            let mut rs: Vec<_> = (0..rc)
                .map(|i| {
                    let x = scale + (i * 67 + j) as u32;
                    let y = rnd(220) as u32;
                    Range {
                        target_owner: 10 + rnd(o) as u32,
                        top: x,
                        left: y,
                        bottom: x + 1 + rnd(500) as u32,
                        right: y + 1 + rnd(32) as u32,
                    }
                })
                .collect();
            pp.sort();
            rs.sort();
            psets.push(pp);
            rsets.push(rs);
        }
        let mut next = vec![];
        let mut changes = vec![];
        for (i, key) in keys.iter().enumerate() {
            let old = (existing.binary_search(key).is_ok()).then_some(*key);
            if old.is_some() && iter != 3 && rnd(5) == 0 {
                next.push(*key);
                continue;
            }
            let delete = iter == 3 || (iter == 2 && rnd(3) == 0);
            if !delete {
                next.push(*key);
            }
            if old.is_none() && delete {
                continue;
            }
            changes.push(HostChange {
                old,
                new: (!delete).then(|| {
                    FormulaHost::authored(owner, key.row, key.column, &psets[i], &rsets[i])
                }),
                cell_tile_object_id: (k > 0 && !delete).then(|| cid + (i % k) as u64),
            });
        }
        changes.sort_by_key(|c| {
            c.old.unwrap_or_else(|| {
                let h = c.new.unwrap();
                HostKey {
                    owner: h.owner,
                    row: h.row,
                    column: h.column,
                }
            })
        });
        next.sort();
        let graph = SourceGraph {
            engine: SourceMessage {
                object_id: 1,
                payload: &engine,
                object_references: &refs,
            },
            owners: &os,
            table_owner: owner,
            existing_formula_hosts: &existing,
            changes: &changes,
        };
        let p = prepare_graph(graph, lim)
            .unwrap_or_else(|error| panic!("{tag} preparation: {error:?}"));
        assert_eq!(p.logical_view().formula_count, next.len() as u64);
        let b = p.prepare_report();
        let a = p.execution_requirements();
        let exact = Limits {
            max_source_bytes: b.source_bytes,
            max_output_bytes: a.output_bytes,
            max_fields: a.fields,
            max_work_bytes: a.work_bytes,
            max_references: a.references,
            max_messages: a.objects,
            max_hosts: a.hosts,
            max_precedents: a.precedents,
            max_ranges: a.ranges,
            max_retained_bytes: a.retained_bytes,
            max_scratch_bytes: a.peak_scratch_bytes,
            max_allocations: a.allocations,
            recursion_limit: a.max_depth,
        };
        if interleaved {
            let low = Limits {
                recursion_limit: a.max_depth - 1,
                ..exact
            };
            assert!(matches!(
                prepare_graph(graph, lim).unwrap().execute(low),
                Err(Error::Limit {
                    kind: LimitKind::Depth,
                    ..
                })
            ));
        }
        let data = p
            .execute(exact)
            .unwrap_or_else(|error| panic!("{tag} execution: {error:?}"));
        let y = data.report;
        let ok = y.source_bytes <= b.source_bytes
            && y.fields <= a.fields
            && y.output_bytes <= a.output_bytes
            && y.strict_work_bytes + y.graph_work_bytes <= a.work_bytes
            && y.references <= a.references
            && y.allocations <= a.allocations
            && y.peak_scratch_bytes <= a.peak_scratch_bytes
            && y.retained_bytes <= a.retained_bytes
            && y.retained_elements <= a.retained_elements
            && y.objects <= a.objects
            && y.changed_messages <= a.message_edits
            && y.hosts <= a.hosts
            && y.precedents <= a.precedents
            && y.ranges <= a.ranges
            && y.max_depth <= a.max_depth;
        assert!(ok, "{tag} {y:?} {a:?}");
        if let Some(b) = data.engine.payload {
            engine = b
        };
        ids = data.owners[owneridx].object_references.clone();
        let expected = cell_src
            .iter()
            .map(|tile| tile.message.object_id)
            .chain(rids.iter().copied())
            .collect::<Vec<_>>();
        assert!(
            ids.iter().filter(|id| expected.contains(id)).eq(&expected),
            "{tag}"
        );
        assert!(
            ids.iter().filter(|id| original.contains(id)).eq(&original),
            "{tag}"
        );
        for (dst, out) in owners.iter_mut().zip(data.owners) {
            if let Some(v) = out.payload {
                *dst = v
            }
        }
        for (dst, out) in ct.iter_mut().zip(data.cell_tiles) {
            if let Some(v) = out.payload {
                *dst = v
            }
        }
        for (dst, out) in rt.iter_mut().zip(data.range_tiles) {
            if let Some(v) = out.payload {
                *dst = v
            }
        }
        existing = next;
    }
}
