//! Structural validation of PNG pictures.

/// Check chunk framing and checksums without inflating untrusted pixels.
#[must_use]
pub fn png_frame(data: &[u8]) -> bool {
    let Some(mut rest) = data.strip_prefix(b"\x89PNG\r\n\x1a\n") else {
        return false;
    };
    let mut first = true;
    let mut pixels = false;
    while rest.len() >= 12 {
        let number = |p: &[u8]| u32::from_be_bytes([p[0], p[1], p[2], p[3]]);
        let len = number(rest) as usize;
        if len > rest.len() - 12 {
            return false;
        }
        let chunk = &rest[4..8 + len];
        let mut crc = u32::MAX;
        for &byte in chunk {
            crc ^= u32::from(byte);
            for _ in 0..8 {
                crc = (crc >> 1) ^ ((crc & 1).wrapping_neg() & 0xedb88320);
            }
        }
        if !crc != number(&rest[8 + len..]) {
            return false;
        }
        rest = &rest[12 + len..];
        match &chunk[..4] {
            b"IHDR"
                if first && len == 13 && number(&chunk[4..]) != 0 && number(&chunk[8..]) != 0 =>
            {
                first = false
            },
            _ if first => return false,
            b"IHDR" => return false,
            b"IDAT" => pixels |= len != 0,
            b"IEND" => return len == 0 && pixels && rest.is_empty(),
            _ => {},
        }
    }
    false
}
