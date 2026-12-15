//! Fixed-width XOR operations. The bounds checks precede every write.

/// XOR 16 source bytes with a key and write the result to `dst`.
///
/// # Panics
///
/// Panics unless both slices contain exactly 16 bytes.
#[inline]
pub fn xor_16_bytes(dst: &mut [u8], src: &[u8], key: &[u8; 16]) {
    assert_eq!(dst.len(), 16, "destination must contain exactly 16 bytes");
    assert_eq!(src.len(), 16, "source must contain exactly 16 bytes");
    for i in 0..16 {
        dst[i] = src[i] ^ key[i];
    }
}

/// XOR 32 bytes in place with a repeated 16-byte key.
///
/// # Panics
///
/// Panics unless `data` contains exactly 32 bytes.
#[inline]
pub fn xor_32_bytes_inplace(data: &mut [u8], key: &[u8; 16]) {
    assert_eq!(data.len(), 32, "data must contain exactly 32 bytes");
    for (i, byte) in data.iter_mut().enumerate() {
        *byte ^= key[i % 16];
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn test_xor_16_bytes() {
        let src = [
            0x01, 0x02, 0x03, 0x04, 0x05, 0x06, 0x07, 0x08, 0x09, 0x0A, 0x0B, 0x0C, 0x0D, 0x0E,
            0x0F, 0x10,
        ];
        let key = [
            0xFF, 0xFE, 0xFD, 0xFC, 0xFB, 0xFA, 0xF9, 0xF8, 0xF7, 0xF6, 0xF5, 0xF4, 0xF3, 0xF2,
            0xF1, 0xF0,
        ];
        let mut dst = [0u8; 16];
        let mut scalar_dst = [0u8; 16];

        xor_16_bytes(&mut dst, &src, &key);
        for (i, byte) in scalar_dst.iter_mut().enumerate() {
            *byte = src[i] ^ key[i];
        }

        assert_eq!(dst, scalar_dst);
    }

    #[test]
    #[should_panic(expected = "destination must contain exactly 16 bytes")]
    fn test_xor_16_bytes_rejects_short_destination() {
        xor_16_bytes(&mut [0u8; 15], &[0u8; 16], &[0u8; 16]);
    }

    #[test]
    #[should_panic(expected = "source must contain exactly 16 bytes")]
    fn test_xor_16_bytes_rejects_short_source() {
        xor_16_bytes(&mut [0u8; 16], &[0u8; 15], &[0u8; 16]);
    }

    #[test]
    fn test_xor_32_bytes_inplace() {
        let mut data = [
            0x01, 0x02, 0x03, 0x04, 0x05, 0x06, 0x07, 0x08, 0x09, 0x0A, 0x0B, 0x0C, 0x0D, 0x0E,
            0x0F, 0x10, 0x11, 0x12, 0x13, 0x14, 0x15, 0x16, 0x17, 0x18, 0x19, 0x1A, 0x1B, 0x1C,
            0x1D, 0x1E, 0x1F, 0x20,
        ];
        let key = [
            0xFF, 0xFE, 0xFD, 0xFC, 0xFB, 0xFA, 0xF9, 0xF8, 0xF7, 0xF6, 0xF5, 0xF4, 0xF3, 0xF2,
            0xF1, 0xF0,
        ];
        let original = data;
        let mut scalar_data = original;

        xor_32_bytes_inplace(&mut data, &key);
        for (byte, k) in scalar_data.iter_mut().zip(key.iter().cycle()) {
            *byte ^= k;
        }

        assert_eq!(data, scalar_data);

        // XOR again should restore original (XOR is reversible)
        xor_32_bytes_inplace(&mut data, &key);
        assert_eq!(data, original);
    }

    #[test]
    #[should_panic(expected = "data must contain exactly 32 bytes")]
    fn test_xor_32_bytes_inplace_rejects_short_input() {
        xor_32_bytes_inplace(&mut [0u8; 31], &[0u8; 16]);
    }

    #[test]
    fn test_xor_reversibility() {
        let mut data = [0xAAu8; 32];
        let key = [0x55u8; 16];
        let original = data;

        xor_32_bytes_inplace(&mut data, &key);
        assert_ne!(data, original);

        xor_32_bytes_inplace(&mut data, &key);
        assert_eq!(data, original);
    }
}
