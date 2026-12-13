//! Exercise the exact execution allowances across insertion and two replacements.
use super::*;

#[test]
fn generated_graphs_fit_their_preflight() {
    for owners in [1, 2, 4, 16] {
        for tiles in [0, 1, 2, 4, 5, 6, 8, 16, 32] {
            for (precedents, ranges) in [(0, 0), (1, 0), (0, 1), (5, 5), (50, 0), (0, 40), (256, 4)]
            {
                check_graph(owners, tiles, precedents, ranges);
            }
        }
    }
}

#[test]
fn range_hosts_fit_their_preflight() {
    for ranges in 2..=220 {
        check_graph(1, 1, 0, ranges);
    }
}

fn check_graph(owner_count: usize, tile_count: usize, precedents: usize, ranges: usize) {
    let limits = Limits {
        max_source_bytes: 1 << 25,
        max_output_bytes: 1 << 25,
        max_fields: 100_000_000,
        max_work_bytes: 500_000_000,
        max_references: 10_000,
        max_messages: 50_000,
        // One old and one final declaration per coordinate. Range
        // records share these hosts after coalescing.
        max_hosts: 2 * tile_count.max(1),
        max_precedents: 50_000,
        max_ranges: ranges * tile_count.max(1),
        max_retained_bytes: 1 << 27,
        max_scratch_bytes: 1 << 27,
        max_allocations: 1_000_000,
        recursion_limit: 64,
    };
    let owner_ids: Vec<_> = (100..100 + owner_count as u64).collect();
    let mut tracker = Vec::new();
    append_varint(&mut tracker, 5, 0);
    for id in &owner_ids {
        let mut reference = Vec::new();
        append_varint(&mut reference, 1, *id);
        append_message(&mut tracker, 6, &reference).unwrap();
    }
    let mut engine = Vec::new();
    append_message(&mut engine, 2, &tracker).unwrap();
    let mut owners: Vec<_> = (0..owner_count)
        .map(|i| owner_payload(10 + i as u32, 7))
        .collect();
    let mut ids = Vec::new();
    let mut tiles = vec![vec![]; tile_count];
    let hosts: Vec<_> = (0..tile_count.max(1))
        .map(|j| HostKey {
            owner: 10,
            row: j as u32 * 128 + 2,
            column: 7,
        })
        .collect();
    for round in 0..3 {
        let sources: Vec<_> = tiles
            .iter()
            .enumerate()
            .map(|(i, data)| CellTileSource {
                message: SourceMessage {
                    object_id: 500 + i as u64,
                    payload: data,
                    object_references: &[],
                },
                source_present: round > 0,
                tile_column_begin: 0,
                tile_row_begin: 128 * i as u32,
            })
            .collect();
        let routes: Vec<_> = owners
            .iter()
            .enumerate()
            .map(|(i, b)| SourceOwner {
                message: SourceMessage {
                    object_id: owner_ids[i],
                    payload: b,
                    object_references: if i == 0 { &ids } else { &[] },
                },
                internal_owner: 10 + i as u32,
                uid_lower: 10 + i as u64,
                uid_upper: 11 + i as u64,
                cell_tiles: if i == 0 { &sources } else { &[] },
                range_tiles: &[],
            })
            .collect();
        let mut edges: Vec<_> = (0..precedents)
            .map(|j| Precedent {
                target_owner: 10 + (j % owner_count) as u32,
                row: (j + round) as u32,
                column: 1,
            })
            .collect();
        edges.sort_unstable();
        let mut spans: Vec<_> = (0..ranges)
            .map(|j| Range {
                target_owner: 10 + (j % owner_count) as u32,
                top: (j + round) as u32,
                left: 2,
                bottom: (j + round + 2) as u32,
                right: 3,
            })
            .collect();
        spans.sort_unstable();
        let changes: Vec<_> = hosts
            .iter()
            .enumerate()
            .map(|(j, host)| HostChange {
                old: (round > 0).then_some(*host),
                new: Some(FormulaHost::authored(
                    host.owner,
                    host.row,
                    host.column,
                    &edges,
                    &spans,
                )),
                cell_tile_object_id: (tile_count > 0).then_some(500 + j as u64),
            })
            .collect();
        let graph = SourceGraph {
            engine: SourceMessage {
                object_id: 1,
                payload: &engine,
                object_references: &owner_ids,
            },
            owners: &routes,
            table_owner: 10,
            existing_formula_hosts: if round == 0 { &[] } else { &hosts },
            changes: &changes,
        };
        let prepared = prepare_graph(graph, limits).unwrap();
        let bound = prepared.execution_requirements();
        let exact = Limits {
            recursion_limit: bound.max_depth,
            max_output_bytes: bound.output_bytes,
            max_fields: bound.fields,
            max_work_bytes: bound.work_bytes,
            max_references: bound.references,
            max_messages: bound.objects,
            max_hosts: bound.hosts,
            max_precedents: bound.precedents,
            max_ranges: bound.ranges,
            max_retained_bytes: bound.retained_bytes,
            max_scratch_bytes: bound.peak_scratch_bytes,
            max_allocations: bound.allocations,
            ..limits
        };
        if round == 0 && tile_count == 0 {
            let expected = if ranges > 0 {
                5
            } else if precedents > 0 {
                4
            } else {
                3
            };
            assert_eq!(bound.max_depth, expected);
            let low = Limits {
                recursion_limit: expected - 1,
                ..limits
            };
            assert!(prepare_graph(graph, low).is_err());
            assert!(matches!(
                prepare_graph(graph, limits).unwrap().execute(low),
                Err(Error::Limit {
                    kind: LimitKind::Depth,
                    ..
                })
            ));
        }
        if bound.references > 0 {
            let low = Limits {
                max_references: bound.references - 1,
                ..exact
            };
            assert!(matches!(
                prepare_graph(graph, limits).unwrap().execute(low),
                Err(Error::Limit {
                    kind: LimitKind::References,
                    ..
                })
            ));
        }
        let result = prepared.execute(exact).unwrap_or_else(|error| {
            panic!(
                "owners {owner_count}, tiles {tile_count}, precedents {precedents}, ranges {ranges}, round {round}: {error:?}"
            )
        });
        let actual = result.report;
        assert!(actual.max_depth <= bound.max_depth);
        assert_eq!(actual.references, bound.references);
        assert_eq!(actual.retained_elements, bound.retained_elements);
        assert!(actual.output_bytes <= bound.output_bytes);
        assert!(actual.retained_bytes <= bound.retained_bytes);
        assert!(actual.fields <= bound.fields);
        assert!(actual.strict_work_bytes + actual.graph_work_bytes <= bound.work_bytes);
        assert!(actual.peak_scratch_bytes <= bound.peak_scratch_bytes);
        assert!(actual.allocations <= bound.allocations);
        assert!(actual.objects <= bound.objects);
        assert!(actual.hosts <= bound.hosts);
        assert!(actual.precedents <= bound.precedents);
        assert!(actual.ranges <= bound.ranges);
        if let Some(payload) = result.engine.payload {
            engine = payload;
        }
        ids = result.owners[0].object_references.clone();
        for (slot, edit) in owners.iter_mut().zip(result.owners) {
            if let Some(payload) = edit.payload {
                *slot = payload;
            }
        }
        for (slot, edit) in tiles.iter_mut().zip(result.cell_tiles) {
            if let Some(payload) = edit.payload {
                *slot = payload;
            }
        }
    }
}

#[test]
fn limits_follow_the_emitted_inline_or_tiled_range() {
    let mut tracker = Vec::new();
    append_varint(&mut tracker, 5, 0);
    let mut owner_ref = Vec::new();
    append_varint(&mut owner_ref, 1, 100);
    append_message(&mut tracker, 6, &owner_ref).unwrap();
    let mut engine = Vec::new();
    append_message(&mut engine, 2, &tracker).unwrap();
    let mut tile = Vec::new();
    append_varint(&mut tile, 1, 10);
    let ranges = [Range {
        target_owner: 10,
        top: 0,
        left: 0,
        bottom: 1,
        right: 0,
    }];
    let cells = [Precedent {
        target_owner: 10,
        row: 0,
        column: 0,
    }];
    for tiled in [false, true] {
        let mut owner = owner_payload(10, 7);
        let mut tiles = Vec::new();
        let mut references = Vec::new();
        if tiled {
            references.push(1000);
            append_message(
                &mut owner,
                15,
                &encode_reference_list(&references, generous_limits()).unwrap(),
            )
            .unwrap();
            tiles.push(RangeTileSource {
                message: SourceMessage {
                    object_id: 1000,
                    payload: &tile,
                    object_references: &[],
                },
                target_owner: 10,
            });
        }
        let owners = [SourceOwner {
            message: SourceMessage {
                object_id: 100,
                payload: &owner,
                object_references: &references,
            },
            internal_owner: 10,
            uid_lower: 10,
            uid_upper: 11,
            cell_tiles: &[],
            range_tiles: &tiles,
        }];
        for (n_cells, n_ranges) in [(0, 0), (1, 0), (0, 1), (1, 1)] {
            let expected = if n_ranges != 0 && !tiled {
                5
            } else if n_cells + n_ranges != 0 {
                4
            } else {
                3
            };
            let changes = [HostChange {
                old: None,
                new: Some(FormulaHost::authored(
                    10,
                    0,
                    1,
                    &cells[..n_cells],
                    &ranges[..n_ranges],
                )),
                cell_tile_object_id: None,
            }];
            let graph = SourceGraph {
                engine: SourceMessage {
                    object_id: 1,
                    payload: &engine,
                    object_references: &[100],
                },
                owners: &owners,
                table_owner: 10,
                existing_formula_hosts: &[],
                changes: &changes,
            };
            for depth in 3..=5 {
                let limits = Limits {
                    recursion_limit: depth,
                    ..generous_limits()
                };
                let plan = prepare_graph(graph, limits);
                if depth < expected {
                    assert!(matches!(
                        plan,
                        Err(Error::Limit {
                            kind: LimitKind::Depth,
                            ..
                        })
                    ));
                } else {
                    let plan = plan.unwrap();
                    assert_eq!(plan.execution_requirements().max_depth, expected);
                    assert_eq!(plan.execute(limits).unwrap().report.max_depth, expected);
                }
            }
        }
    }
}
