use super::{RECT, source, value, wire_entries};
use litchi_ppt::slide_order::DrawingChange;

#[test]
fn office_tiles_and_grid_aliases_round_trip() {
    let original = source();
    for (name, bits) in [
        ("diagCross", 0x8142_2418_1824_4281_u64),
        ("smCheck", 0x9966_6699_9966_6699),
        ("lgCheck", 0xf0f0_f0f0_0f0f_0f0f),
        ("smGrid", 0xff88_8888_ff88_8888),
        ("lgGrid", 0xff80_8080_8080_8080),
        ("cross", 0xff80_8080_8080_8080),
        ("openDmnd", 0x8244_2810_2844_8201),
        ("solidDmnd", 0x1038_7cfe_7c38_1000),
        ("dotGrid", 0xaa00_8000_8000_8000),
        ("dotDmnd", 0x8000_2200_0800_2200),
        ("shingle", 0x0384_4830_0c02_0101),
        ("sphere", 0x7789_8f8f_7798_f8f8),
        ("trellis", 0xff66_ff99_ff66_ff99),
    ] {
        let mask = bits.to_be_bytes();
        let canonical = if name == "cross" { "lgGrid" } else { name };
        assert_eq!(DrawingChange::pattern_mask(name), Some(mask), "{name}");
        assert_eq!(DrawingChange::pattern_name(mask), Some(canonical));

        let prop = format!("pattern={name}");
        let saved = original
            .set(RECT, wire_entries([prop.as_str()]))
            .unwrap()
            .to_bytes()
            .unwrap();
        let file = litchi_ops::open_bytes(saved.clone()).unwrap();
        let printed = value(&file, RECT, "pattern").unwrap();
        assert_eq!(printed, format!("{canonical}:#000000:#FFFFFF"));
        let again = format!("pattern={printed}");
        assert!(
            file.set(RECT, wire_entries([again.as_str()]))
                .unwrap()
                .to_bytes()
                .unwrap()
                == saved
        );
        super::bitmap::inspect(&file, RECT, |props, _, dib| {
            assert_eq!(dib.len(), 80);
            for (row, expected) in dib[48..].chunks_exact(4).zip(mask.iter().rev()) {
                assert_eq!(row[0], !expected);
            }
            if matches!(name, "cross" | "lgGrid" | "smGrid") {
                let label = props
                    .get_binary(litchi_ppt::odraw::prop::Id::FillBlipName)
                    .unwrap();
                let expected = if name == "smGrid" {
                    "Small grid"
                } else {
                    "Large grid"
                };
                let name: Vec<u8> = expected
                    .encode_utf16()
                    .chain([0])
                    .flat_map(u16::to_le_bytes)
                    .collect();
                assert_eq!(label, name);
            }
        });
    }
}

#[test]
fn previous_tiles_remain_addressable_by_mask() {
    for mask in ["8855225588552255", "FFAAFFAAFFAAFFAA", "1028448244281000"] {
        let value_text = format!("mask={mask}:#123456:#FFFFFF");
        let prop = format!("pattern={value_text}");
        let file = source().set(RECT, wire_entries([prop.as_str()])).unwrap();
        assert_eq!(
            value(&file, RECT, "pattern").as_deref(),
            Some(value_text.as_str())
        );
        assert!(
            file.set(RECT, wire_entries([prop.as_str()]))
                .unwrap()
                .to_bytes()
                .unwrap()
                == file.to_bytes().unwrap()
        );
    }
}
