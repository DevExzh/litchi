//! Physical size before scaling. RTF crops are twips of source image,
//! whereas the unified picture crop is a fraction of each source edge.

fn long(data: &[u8]) -> Option<u32> {
    Some(u32::from_be_bytes(data.first_chunk().copied()?))
}

fn short(data: &[u8]) -> Option<u16> {
    Some(u16::from_be_bytes(data.first_chunk().copied()?))
}

fn dimension(pixels: u32, density: u32, units_per_inch: f64) -> Option<i32> {
    let dpi = if density == 0 {
        96.0
    } else {
        f64::from(density) / units_per_inch
    };
    let twips = (f64::from(pixels) * 1440.0 / dpi).round();
    (1.0..=f64::from(i32::MAX))
        .contains(&twips)
        .then_some(twips as i32)
}

// Only inspect the header. Missing density uses 96 pixels per inch.
pub(super) fn twips(data: &[u8]) -> Option<[i32; 2]> {
    let mut density = (0, 0, 1.0);
    let (width, height) = if let Some(mut chunks) = data.strip_prefix(b"\x89PNG\r\n\x1a\n") {
        let header = chunks.strip_prefix(b"\0\0\0\rIHDR")?;
        let size = (long(header)?, long(header.get(4..)?)?);
        while let Some(name) = chunks.get(4..8) {
            let len = usize::try_from(long(chunks)?).ok()?;
            if name == b"IDAT" {
                break;
            }
            if name == b"pHYs" && len == 9 && chunks.get(16) == Some(&1) {
                density = (long(chunks.get(8..)?)?, long(chunks.get(12..)?)?, 0.0254);
                break;
            }
            chunks = chunks.get(len.checked_add(12)?..)?;
        }
        size
    } else {
        let mut rest = data.strip_prefix(b"\xff\xd8")?;
        loop {
            let [0xff, marker, body @ ..] = rest else {
                return None;
            };
            if *marker == 0xff {
                rest = rest.get(1..)?;
                continue;
            }
            let len = usize::from(short(body)?);
            let segment = body.get(2..len)?;
            match marker {
                0xe0 if segment.starts_with(b"JFIF\0") => {
                    if let Some(unit @ (1 | 2)) = segment.get(7) {
                        density = (
                            short(segment.get(8..)?)?.into(),
                            short(segment.get(10..)?)?.into(),
                            if *unit == 1 { 1.0 } else { 2.54 },
                        );
                    }
                },
                0xc0..=0xc3 | 0xc5..=0xc7 | 0xc9..=0xcb | 0xcd..=0xcf => {
                    break (
                        short(segment.get(3..)?)?.into(),
                        short(segment.get(1..)?)?.into(),
                    );
                },
                0xda | 0xd9 => return None,
                _ => {},
            }
            rest = body.get(len..)?;
        }
    };
    Some([
        dimension(width, density.0, density.2)?,
        dimension(height, density.1, density.2)?,
    ])
}
