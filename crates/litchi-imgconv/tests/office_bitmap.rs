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
        let bytes = office_bitmap(data, 1024).unwrap();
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
