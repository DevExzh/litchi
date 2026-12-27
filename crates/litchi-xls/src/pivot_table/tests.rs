//! PivotTable codec and aggregate tests.

use super::*;

#[cfg(test)]
mod worksheet_view_record_tests {
    use super::*;

    fn view_payload() -> Vec<u8> {
        let mut data = vec![0u8; 44];
        data[2..4].copy_from_slice(&1u16.to_le_bytes());
        data[6..8].copy_from_slice(&1u16.to_le_bytes());
        data[10..12].copy_from_slice(&1u16.to_le_bytes());
        data[12..14].copy_from_slice(&1u16.to_le_bytes());
        data[36..38].copy_from_slice(&0x020Bu16.to_le_bytes());
        data[38..40].copy_from_slice(&1u16.to_le_bytes());
        data[40..42].copy_from_slice(&1u16.to_le_bytes());
        data[42..44].copy_from_slice(&1u16.to_le_bytes());
        data.extend_from_slice(&[0, b'P', 0, b'V']);
        data
    }

    fn sxex_payload() -> Vec<u8> {
        let mut data = Vec::new();
        data.extend_from_slice(&0u16.to_le_bytes());
        for _ in 0..3 {
            data.extend_from_slice(&u16::MAX.to_le_bytes());
        }
        data.extend_from_slice(&0u16.to_le_bytes());
        data.extend_from_slice(&0u16.to_le_bytes());
        data.extend_from_slice(&0u16.to_le_bytes());
        data.extend_from_slice(&0x004F_0200u32.to_le_bytes());
        for _ in 0..3 {
            data.extend_from_slice(&u16::MAX.to_le_bytes());
        }
        data
    }

    #[test]
    fn parses_current_sxview_layout_and_cache_index() {
        let mut payload = view_payload();
        payload[14..16].copy_from_slice(&7u16.to_le_bytes());
        let view = parse_sxview(&payload).unwrap();
        assert_eq!(view.cache_index, 7);
        assert_eq!(view.name, "P");
        assert_eq!(view.data_field_name, "V");
    }

    #[test]
    fn reads_the_variants_excel_and_libreoffice_accept() {
        // A nonzero SXView reserved field is ignored.
        let mut payload = view_payload();
        payload[16..18].copy_from_slice(&3u16.to_le_bytes());
        assert!(parse_sxview(&payload).is_ok());
        // Excel 97's 10-byte SXVDEx reads without a subtotal name.
        let short = [0x1e, 0x14, 0x00, 0x0a, 0xff, 0xff, 0xff, 0xff, 0x00, 0x00];
        let extension = parse_sxvdex(&short).unwrap();
        assert_eq!(extension.flags, 0x0a00_141e);
        assert_eq!(extension.subtotal_name, None);
        assert!(parse_sxvdex(&short[..9]).is_err());
        // An empty cache string reads as the empty string.
        assert!(PivotCacheItem::String(String::new()).validate().is_ok());
    }

    #[test]
    fn sxview_default_data_axis_never_combines_the_data_bit() {
        for (bits, axis) in [
            (0x0u16, PivotAxis::None),
            (0x1, PivotAxis::Row),
            (0x2, PivotAxis::Column),
            (0x4, PivotAxis::Page),
            (0x8, PivotAxis::Data),
        ] {
            let mut payload = view_payload();
            payload[18..20].copy_from_slice(&bits.to_le_bytes());
            assert_eq!(parse_sxview(&payload).unwrap().data_axis, axis);
        }
        for bits in [0x3u16, 0x9, 0xA, 0xC, 0x10] {
            let mut payload = view_payload();
            payload[18..20].copy_from_slice(&bits.to_le_bytes());
            assert!(parse_sxview(&payload).is_err(), "{bits:#x}");
        }
    }

    #[test]
    fn damaged_headers_retain_the_readable_name_or_location() {
        for field in [0, 40] {
            let mut bytes = view_payload();
            bytes[field..field + 2].fill(255);
            let mut views = PivotTableCollector::new();
            assert!(views.feed_record(SXVIEW_TYPE, &bytes).is_err());
            let [ViewSlot::Binding(view)] = views.order.as_slice() else {
                panic!("expected the readable part of the view");
            };
            if field == 0 {
                assert_eq!(view.name, "P");
            } else {
                assert_eq!((view.first_row, view.last_row), (0, 1));
                assert!(view.name.is_empty());
            }
        }
    }

    #[test]
    fn the_item_limit_abandons_one_view_and_the_next_is_collected() {
        let mut collector = PivotTableCollector::new();
        let mut header = view_payload();
        header[22..24].copy_from_slice(&17u16.to_le_bytes());
        collector.feed_record(SXVIEW_TYPE, &header).unwrap();
        // Sixteen fields of 65,535 items leave room for sixteen more items.
        for index in 0..17 {
            let count = if index == 16 { 17 } else { u16::MAX };
            let [low, high] = count.to_le_bytes();
            let field = [0, 0, 0, 0, 0, 0, low, high, 255, 255];
            collector.feed_record(SXVD_TYPE, &field).unwrap();
            for item in 0..count {
                let result = collector.feed_record(SXVI_TYPE, &[0, 0, 0, 0, 0, 0, 255, 255]);
                if index == 16 && item == 16 {
                    assert!(matches!(
                        result,
                        Err(crate::Error::ReaderLimit {
                            limit: 1_048_576,
                            ..
                        })
                    ));
                    collector.abandon();
                } else {
                    assert!(result.unwrap());
                }
            }
            if index < 16 {
                let extension = [0x1e, 0x14, 0, 0x0a, 255, 255, 255, 255, 0, 0];
                collector.feed_record(SXVDEX_TYPE, &extension).unwrap();
            }
        }
        assert!(matches!(
            collector.order.as_slice(),
            [ViewSlot::Binding(view)] if view.name == "P" && view.last_row == 1
        ));
        collector.feed_record(SXVIEW_TYPE, &view_payload()).unwrap();
        collector.feed_record(SXEX_TYPE, &sxex_payload()).unwrap();
        collector.push_current().unwrap();
        assert_eq!(collector.completed.len(), 1);
    }

    #[test]
    fn a_query_tables_sxaddl_is_not_a_pivottable_record() {
        let mut collector = PivotTableCollector::new();
        for class in [0x05, 0x06] {
            let payload = [0x64, 0x08, 0, 0, class, 0x00, 0x0c, 0, 0, 0];
            assert!(!collector.feed_record(SXADDL_TYPE, &payload).unwrap());
        }
        // Any other class with no open view stays an orphan.
        let payload = [0x64, 0x08, 0, 0, 0x00, 0x00, 0x0c, 0, 0, 0];
        assert!(collector.feed_record(SXADDL_TYPE, &payload).is_err());
    }

    #[test]
    fn rejects_out_of_order_and_duplicate_singletons() {
        let mut collector = PivotTableCollector::new();
        collector.feed_record(SXVIEW_TYPE, &view_payload()).unwrap();
        assert!(collector.feed_record(SXLI_TYPE, &[]).is_err());

        let mut collector = PivotTableCollector::new();
        collector.feed_record(SXVIEW_TYPE, &view_payload()).unwrap();
        collector.feed_record(SXEX_TYPE, &sxex_payload()).unwrap();
        assert!(collector.feed_record(SXEX_TYPE, &sxex_payload()).is_err());
    }

    #[test]
    fn preserves_sxaddl_payload_exactly_and_rejects_bad_lengths() {
        let mut collector = PivotTableCollector::new();
        collector.feed_record(SXVIEW_TYPE, &view_payload()).unwrap();
        collector.feed_record(SXEX_TYPE, &sxex_payload()).unwrap();
        let payload = [0x64, 0x08, 0, 0, 0, 2, 0xAA, 0xBB, 0xCC];
        collector.feed_record(SXADDL_TYPE, &payload).unwrap();
        collector.push_current().unwrap();
        let tables = collector.completed;
        assert_eq!(
            tables[0].additional_extensions[0].payload,
            [0xAA, 0xBB, 0xCC]
        );
        assert!(parse_sxaddl(&payload[..5]).is_err());
        assert!(parse_sxivd(&[0]).is_err());
        assert!(parse_sxpi(&[0; 5]).is_err());
    }
}

#[cfg(test)]
mod parse_tests {
    use super::*;

    #[test]
    fn test_parse_sxvs() {
        let data = 0x0001u16.to_le_bytes();
        assert_eq!(parse_sxvs(&data).unwrap(), PivotSourceType::Worksheet);
    }

    #[test]
    fn test_parse_sxpi_two_entries() {
        let mut data = Vec::new();
        // Entry 1
        data.extend_from_slice(&0u16.to_le_bytes()); // isxvd
        data.extend_from_slice(&1u16.to_le_bytes()); // isxvi
        data.extend_from_slice(&0u16.to_le_bytes()); // idObj
        // Entry 2
        data.extend_from_slice(&1u16.to_le_bytes());
        data.extend_from_slice(&2u16.to_le_bytes());
        data.extend_from_slice(&0u16.to_le_bytes());

        let entries = parse_sxpi(&data).unwrap();
        assert_eq!(entries.len(), 2);
        assert_eq!(entries[0].item_index, 1);
        assert_eq!(entries[1].field_index, 1);
    }

    #[test]
    fn test_parse_sxvd_no_name() {
        let mut data = Vec::new();
        data.extend_from_slice(&0x0001u16.to_le_bytes()); // axis = Row
        data.extend_from_slice(&0u16.to_le_bytes()); // cSub
        data.extend_from_slice(&0u16.to_le_bytes()); // grbitSub
        data.extend_from_slice(&5u16.to_le_bytes()); // cItm
        data.extend_from_slice(&0xFFFFu16.to_le_bytes()); // cchName = not present

        let field = parse_sxvd(&data).unwrap();
        assert_eq!(field.axis, PivotAxis::Row);
        assert_eq!(field.item_count, 5);
        assert!(field.name.is_none());
    }

    #[test]
    fn test_parse_sxvi_data_item() {
        let mut data = Vec::new();
        data.extend_from_slice(&0x0000u16.to_le_bytes()); // itmType = Data
        data.extend_from_slice(&0u16.to_le_bytes()); // flags
        data.extend_from_slice(&3u16.to_le_bytes()); // iCache
        data.extend_from_slice(&0xFFFFu16.to_le_bytes()); // no name

        let item = parse_sxvi(&data).unwrap();
        assert_eq!(item.item_type, PivotItemType::Data);
        assert_eq!(item.cache_index, 3);
        assert!(item.name.is_none());
    }

    #[test]
    fn sxvi_item_codes_follow_biff_item_types_not_aggregation_codes() {
        use PivotItemType::*;
        // MS-XLS SXVI/SXLI item types: COUNT precedes AVERAGE, unlike
        // the independent SXDI aggregation-function enumeration.
        for (code, expected) in [
            Data, Default, Sum, CountA, Count, Average, Max, Min, Product, StdDev, StdDevP, Var,
            VarP, Grand, Blank,
        ]
        .into_iter()
        .enumerate()
        {
            let code = u16::try_from(code).unwrap();
            let mut payload = code.to_le_bytes().to_vec();
            payload.extend_from_slice(&[0, 0, 0, 0, 0xff, 0xff]);
            let parsed = parse_sxvi(&payload).unwrap();
            assert_eq!(parsed.item_type, expected);
            assert_eq!(parsed.item_type.code(), code);
        }
        for code in [0x000f, 0x00fe, 0x00ff, 0xffff] {
            assert_eq!(PivotItemType::from_u16(code), Unknown(code));
            assert_eq!(Unknown(code).code(), code);
        }
    }

    #[test]
    fn sxvd_axis_reads_the_data_bit_combined_with_one_placement() {
        let sxvd = |bits: u16| {
            let mut data = bits.to_le_bytes().to_vec();
            data.extend_from_slice(&[0, 0, 0, 0, 0, 0, 0xff, 0xff]);
            parse_sxvd(&data)
        };
        for (bits, axis, placement, data) in [
            (0x0, PivotAxis::None, PivotAxis::None, false),
            (0x1, PivotAxis::Row, PivotAxis::Row, false),
            (0x2, PivotAxis::Column, PivotAxis::Column, false),
            (0x4, PivotAxis::Page, PivotAxis::Page, false),
            (0x8, PivotAxis::Data, PivotAxis::None, true),
            (0x9, PivotAxis::RowAndData, PivotAxis::Row, true),
            (0xA, PivotAxis::ColumnAndData, PivotAxis::Column, true),
            (0xC, PivotAxis::PageAndData, PivotAxis::Page, true),
        ] {
            let field = sxvd(bits).unwrap();
            assert_eq!(field.axis, axis);
            assert_eq!(axis.code(), bits);
            assert_eq!(axis.placement(), placement);
            assert_eq!(axis.is_data(), data);
        }
        // A field is on at most one of the row, column and page axes, and
        // the reserved bits are zero.
        for bits in [0x3, 0x5, 0x6, 0x7, 0xB, 0xD, 0xE, 0xF, 0x10, 0x18, 0x8001] {
            assert!(sxvd(bits).is_err(), "{bits:#x}");
        }
    }
}

#[test]
fn continued_layout_preserves_a_split_item_and_the_following_record() {
    let line = [0, 0, 0, 0, 1, 0, 0, 0, 7, 0];
    let tail = [0x3c, 0, 1, 0, 0, 0xf1, 0, 0, 0];
    let mut records = litchi_biff::Records::new(&tail, litchi_biff::Limits::default()).unwrap();
    let joined = layout_payload(&line[..9], &mut records).unwrap();
    assert_eq!(parse_sxli(&joined, 1, 1).unwrap()[0].item_indices, [7]);
    assert_eq!(records.next().unwrap().unwrap().kind().get(), 0xf1);
}

fn cache_record(bytes: &mut Vec<u8>, kind: u16, payload: &[u8]) {
    bytes.extend_from_slice(&kind.to_le_bytes());
    bytes.extend_from_slice(&(payload.len() as u16).to_le_bytes());
    bytes.extend_from_slice(payload);
}

fn inline_cache(flags: u16, row_count: u32) -> Vec<u8> {
    let mut bytes = Vec::new();
    let mut header = [0u8; 20];
    header[..4].copy_from_slice(&row_count.to_le_bytes());
    header[4..6].copy_from_slice(&1u16.to_le_bytes());
    header[6..8].copy_from_slice(&flags.to_le_bytes());
    header[10..12].copy_from_slice(&1u16.to_le_bytes());
    header[12..14].copy_from_slice(&1u16.to_le_bytes());
    cache_record(&mut bytes, 0xc6, &header);
    let mut field = vec![0; 14];
    field.extend_from_slice(&[1, 0, 0, b'X']);
    cache_record(&mut bytes, 0xc7, &field);
    cache_record(&mut bytes, 0x1bb, &[0, 0]);
    bytes
}

#[test]
fn all_inline_cache_rows_can_omit_sxdbb() {
    let mut bytes = inline_cache(1, 2);
    cache_record(&mut bytes, 0xc9, &3.5f64.to_le_bytes());
    cache_record(&mut bytes, 0xcd, &[1, 0, 0, b'Y']);
    cache_record(&mut bytes, 0xa, &[]);
    let cache = parse_pivot_cache_stream(&bytes).unwrap();
    assert_eq!(
        cache.rows(),
        [
            vec![PivotCacheItem::Number(3.5)],
            vec![PivotCacheItem::from("Y")]
        ]
    );
}

#[test]
fn a_missing_invalid_cache_body_is_unsaved_but_a_partial_rowset_is_rejected() {
    let mut bytes = inline_cache(3, 2);
    let mut missing = bytes.clone();
    cache_record(&mut missing, 0xa, &[]);
    assert!(
        !parse_pivot_cache_stream(&missing)
            .unwrap()
            .has_saved_records()
    );
    cache_record(&mut bytes, 0xc9, &1.0f64.to_le_bytes());
    cache_record(&mut bytes, 0xa, &[]);
    assert!(parse_pivot_cache_stream(&bytes).is_err());
}

#[test]
fn calculated_cache_formulas_keep_their_operands_and_item_rules() {
    let mut field = inline_cache(0, 0);
    let mut formula = Vec::new();
    cache_record(&mut formula, 0xf9, &[6, 0, 1, 0, 0x18, 0x1d, 0, 0, 0, 0]);
    cache_record(&mut formula, 0xf6, &[0, 0, 0, 0, 0xff, 0xff, 0, 0]);
    field.extend_from_slice(&formula);
    cache_record(&mut field, 0xa, &[]);
    assert_eq!(
        parse_pivot_cache_stream(&field).unwrap().fields()[0].formula_records(),
        formula
    );

    let decoded = parse_pivot_cache_stream(&field).unwrap();
    let expr = decoded.fields()[0]
        .formula_expression(&decoded)
        .unwrap()
        .unwrap();
    assert!(matches!(&expr, litchi_sheet::formula::Expr::Name(n) if n.name == "X"));
    let mut item = inline_cache(0, 0);
    let directory = item.split_off(24);
    let mut ext = [0; 12];
    ext[8] = 1;
    cache_record(&mut item, 0x122, &ext);
    let mut rule = Vec::new();
    cache_record(&mut rule, 0xf9, &[3, 0, 0, 0, 0x1e, 1, 0]);
    cache_record(&mut rule, 0xf0, &[0, 0, 0, 0, 0, 0, 1, 0]);
    cache_record(&mut rule, 0xf2, &[0, 0, 0, 0, 0, 0, 1, 0]);
    cache_record(&mut rule, 0xf5, &[0, 0]);
    cache_record(&mut rule, 0x103, &[0, 0, 0xff, 0xff]);
    item.extend_from_slice(&rule);
    item.extend_from_slice(&directory);
    cache_record(&mut item, 0xa, &[]);
    assert_eq!(
        parse_pivot_cache_stream(&item).unwrap().calculated_items(),
        [rule]
    );
    // The formula declares a named operand but its next record is SxRule.
    item[44 + 2] = 1;
    assert!(parse_pivot_cache_stream(&item).is_err());
}

#[test]
fn sxdtr_day_zero_can_have_a_time_of_day() {
    let time = PivotCacheDateTime::try_new(1900, 1, 0, 7, 30, 15).unwrap();
    assert_eq!(
        (time.day(), time.hour(), time.minute(), time.second()),
        (0, 7, 30, 15)
    );
    assert!(PivotCacheDateTime::try_new(1900, 2, 0, 7, 30, 15).is_err());
    assert!(PivotCacheDateTime::try_new(1900, 1, 0, 24, 0, 0).is_err());
}
