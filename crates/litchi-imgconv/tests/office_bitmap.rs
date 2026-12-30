//! Word cannot render every DIB that its binary picture records can store.
use litchi_imgconv::frame::office_bitmap;

// A one-pixel-wide column with a red top row and a blue bottom row.
// Both scanlines occupy four bytes, including padding at 24 bpp.
fn bitmap(header: usize, bits: u16, top_down: bool) -> Vec<u8> {
    let mut bmp = vec![0; 14 + header];
    bmp[..2].copy_from_slice(b"BM");
    bmp[2..6].copy_from_slice(&(22 + header as u32).to_le_bytes());
    bmp[10..14].copy_from_slice(&(14 + header as u32).to_le_bytes());
    bmp[14..18].copy_from_slice(&(header as u32).to_le_bytes());
    bmp[18] = 1;
    bmp[22..26].copy_from_slice(&if top_down { -2i32 } else { 2 }.to_le_bytes());
    bmp[26] = 1;
    bmp[28..30].copy_from_slice(&bits.to_le_bytes());
    if header == 124 {
        bmp[30] = 3;
        for i in [56, 59, 62, 69] {
            bmp[i] = 255;
        }
        bmp[70..74].copy_from_slice(b"BGRs");
    }
    let red = [0, 0, 255, 0];
    let blue = [255, 0, 0, 128];
    for row in if top_down { [red, blue] } else { [blue, red] } {
        bmp.extend(row);
    }
    bmp
}

fn check_png(bmp: &[u8], alpha: [u8; 2]) {
    for data in [bmp, &bmp[14..]] {
        let bytes = office_bitmap(data, 2048).unwrap();
        let image = image::load_from_memory_with_format(&bytes, image::ImageFormat::Png)
            .unwrap()
            .into_rgba8();
        assert_eq!(image.dimensions(), (1, 2));
        assert_eq!(image.get_pixel(0, 0).0, [255, 0, 0, alpha[0]]);
        assert_eq!(image.get_pixel(0, 1).0, [0, 0, 255, alpha[1]]);
    }
}

#[test]
fn rgb32_ignores_reserved_bytes() {
    check_png(&bitmap(40, 32, false), [255, 255]);
}

#[test]
fn v5_keeps_explicit_alpha() {
    check_png(&bitmap(124, 32, false), [0, 128]);
}

#[test]
fn top_down_keeps_scanline_order() {
    check_png(&bitmap(40, 24, true), [255, 255]);
    check_png(&bitmap(40, 32, true), [255, 255]);
    let normal = bitmap(40, 24, false);
    assert_eq!(&*office_bitmap(&normal, 1024).unwrap(), &normal[14..]);
}

#[test]
fn png_needs_decodable_rows_matching_its_header() {
    let mut output = std::io::Cursor::new(Vec::new());
    image::DynamicImage::new_rgb8(2, 2)
        .write_to(&mut output, image::ImageFormat::Png)
        .unwrap();
    let mut png = output.into_inner();
    assert_eq!(&*office_bitmap(&png, 1024).unwrap(), &png);
    // Claim more rows and repair the checksum. Framing alone passes.
    png[23] = 3;
    let mut crc = flate2::Crc::new();
    crc.update(&png[12..29]);
    png[29..33].copy_from_slice(&crc.sum().to_be_bytes());
    assert!(litchi_imgconv::frame::complete(&png));
    assert!(office_bitmap(&png, 1024).is_none());
}

// Two scanlines, red above blue. Indexed pixels use the first two
// palette entries. Every DIB is also checked without the BMP file header.
fn column(header: usize, depth: u16) -> Vec<u8> {
    let entries = if depth <= 8 { 1 << depth } else { 0 };
    let stride = if header == 12 { 3 } else { 4 };
    let offset = 14 + header + entries * stride;
    let mut bmp = vec![0; offset + 8];
    bmp[..2].copy_from_slice(b"BM");
    bmp[2..6].copy_from_slice(&(offset as u32 + 8).to_le_bytes());
    bmp[10..14].copy_from_slice(&(offset as u32).to_le_bytes());
    bmp[14] = header as u8;
    bmp[18] = 1;
    if header == 12 {
        bmp[20] = 2;
        bmp[22] = 1;
        bmp[24] = depth as u8;
    } else {
        bmp[22] = 2;
        bmp[26] = 1;
        bmp[28] = depth as u8;
        bmp[34] = 8;
    }
    match depth {
        1 | 4 | 8 => {
            bmp[14 + header + 2] = 255;
            bmp[14 + header + stride] = 255;
            bmp[offset] = 1 << (8 - depth);
        },
        16 => {
            bmp[offset] = 31;
            bmp[offset + 5] = 0x7c;
        },
        24 | 32 => {
            bmp[offset] = 255;
            bmp[offset + 6] = 255;
        },
        _ => unreachable!(),
    }
    bmp
}

fn check_header(header: usize, depths: &[u16]) {
    for &depth in depths {
        let bmp = column(header, depth);
        if header == 40 && depth <= 24 {
            for data in [&bmp[..], &bmp[14..]] {
                assert_eq!(office_bitmap(data, 2048).unwrap().as_ref(), &bmp[14..]);
            }
        } else {
            check_png(&bmp, [255, 255]);
        }
    }
}

#[test]
fn core_header_to_png() {
    check_header(12, &[1, 4, 8, 24]);
}

#[test]
fn info_header_keeps_only_compatible_depths() {
    check_header(40, &[1, 4, 8, 16, 24, 32]);
}

#[test]
fn v2_header_to_png() {
    check_header(52, &[1, 4, 8, 16, 24, 32]);
}

#[test]
fn v3_header_to_png() {
    check_header(56, &[1, 4, 8, 16, 24, 32]);
    let mut bmp = column(56, 32);
    bmp[30] = 3;
    for i in [56, 59, 62, 69] {
        bmp[i] = 255;
    }
    bmp[73] = 128;
    check_png(&bmp, [0, 128]);
}

#[test]
fn os2_header_to_png() {
    check_header(64, &[1, 4, 8, 24]);
}

#[test]
fn v4_header_to_png() {
    check_header(108, &[1, 4, 8, 16, 24, 32]);
}

#[test]
fn v5_header_to_png() {
    check_header(124, &[1, 4, 8, 16, 24, 32]);
}

#[test]
fn unused_alpha_mask_keeps_the_picture_visible() {
    for header in [56, 108, 124] {
        let mut bmp = column(header, 32);
        bmp[30] = 3;
        for i in [56, 59, 62, 69] {
            bmp[i] = 255;
        }
        check_png(&bmp, [255, 255]);
        bmp[14 + header + 3] = 96;
        check_png(&bmp, [0, 96]);
    }
}

#[test]
fn rle4_runs_and_absolute_pixels_become_png() {
    for row in [&[4, 0x10][..], &[0, 4, 0x10, 0x10]] {
        let mut bmp = column(40, 4);
        let offset = bmp.len() - 8;
        bmp.truncate(offset);
        bmp[18] = 4;
        bmp[22] = 1;
        bmp[30] = 2;
        bmp.extend(row);
        bmp.extend([0, 1]);
        bmp[34] = (row.len() + 2) as u8;
        bmp[2] = bmp.len() as u8;
        for data in [&bmp[..], &bmp[14..]] {
            let png = office_bitmap(data, 2048).unwrap();
            let rgb = image::load_from_memory_with_format(&png, image::ImageFormat::Png)
                .unwrap()
                .into_rgb8();
            assert_eq!(rgb.as_raw(), &[0, 0, 255, 255, 0, 0].repeat(2));
        }
    }
}

#[test]
fn bitmap_pixel_offset_skips_a_gap_but_never_header_or_palette_bytes() {
    for (header, depth) in [(40, 24), (40, 4), (56, 24), (124, 8)] {
        let mut bmp = column(header, depth);
        let start = bmp.len() - 8;
        bmp.splice(start..start, [0xaa; 10]);
        let len = bmp.len() as u32;
        bmp[2..6].copy_from_slice(&len.to_le_bytes());
        bmp[10..14].copy_from_slice(&(len - 8).to_le_bytes());
        let png = office_bitmap(&bmp, 2048).unwrap();
        let rgb = image::load_from_memory_with_format(&png, image::ImageFormat::Png)
            .unwrap()
            .into_rgb8();
        assert_eq!(rgb.as_raw(), &[255, 0, 0, 0, 0, 255]);
        for offset in [start as u32 - 1, len - 7, u32::MAX] {
            bmp[10..14].copy_from_slice(&offset.to_le_bytes());
            assert!(office_bitmap(&bmp, 2048).is_none());
        }
    }
}
