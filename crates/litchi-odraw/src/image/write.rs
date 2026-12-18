//! Streaming `OfficeArt` BLIP copying and digest helpers.

use std::io::{self, Write};

use super::{Blip, Limits, Uid};
use crate::write::{self as record_write, Atom};

/// Copies a parsed BLIP while retaining its exact record type and instance.
///
/// # Errors
///
/// Returns an error if the record kind is not a known BLIP atom, or if the
/// writer fails.
pub fn copy<W: Write>(writer: &mut W, blip: &Blip<'_>, limits: Limits) -> io::Result<()> {
    let record = blip.record();
    bounded_blip_len(record.len(), limits)?;
    let atom = match record.raw_kind() {
        0xF01A => Atom::BlipEmf,
        0xF01B => Atom::BlipWmf,
        0xF01C => Atom::BlipPict,
        0xF01D => Atom::BlipJpeg,
        0xF01E => Atom::BlipPng,
        0xF01F => Atom::BlipDib,
        0xF029 => Atom::BlipTiff,
        0xF02A => Atom::BlipJpeg2,
        raw => Atom::unknown(raw, record.version())?,
    };
    record_write::atom_header(
        writer,
        record.instance(),
        atom,
        record.len(),
        limits.records,
    )?;
    writer.write_all(record.data())
}

pub(crate) fn bounded_record_len(
    body_len: u32,
    limits: Limits,
    label: &'static str,
) -> io::Result<u32> {
    if body_len > limits.records.max_record_bytes {
        return Err(invalid(match label {
            "BStore body" => "BStore body exceeds the configured record limit",
            _ => "OfficeArt record body exceeds the configured record limit",
        }));
    }
    Ok(body_len)
}

pub(crate) fn bounded_blip_len(body_len: u32, limits: Limits) -> io::Result<u32> {
    bounded_record_len(body_len, limits, "BLIP body")?;
    if body_len > limits.max_blip_bytes {
        return Err(invalid("BLIP body exceeds the configured image limit"));
    }
    Ok(body_len)
}

/// Computes the RFC 1320 MD4 digest used for `OfficeArt` image UIDs.
// Keep the block loop and padding in one place across the image writers.
#[inline(never)]
#[must_use]
pub fn digest(data: &[u8]) -> Uid {
    let mut state = [0x6745_2301, 0xEFCD_AB89, 0x98BA_DCFE, 0x1032_5476];
    let (chunks, remainder) = data.as_chunks::<64>();
    for chunk in chunks {
        compress(&mut state, chunk);
    }

    let mut tail = [0; 128];
    tail[..remainder.len()].copy_from_slice(remainder);
    tail[remainder.len()] = 0x80;
    let padded = if remainder.len() < 56 { 64 } else { 128 };
    let bit_len = (data.len() as u64).wrapping_mul(8);
    tail[padded - 8..padded].copy_from_slice(&bit_len.to_le_bytes());
    for chunk in tail[..padded].as_chunks::<64>().0 {
        compress(&mut state, chunk);
    }

    let mut digest = [0; 16];
    for (bytes, word) in digest.as_chunks_mut::<4>().0.iter_mut().zip(state) {
        bytes.copy_from_slice(&word.to_le_bytes());
    }
    Uid::new(digest)
}

fn compress(state: &mut [u32; 4], block: &[u8; 64]) {
    let words = block.as_chunks::<4>().0;
    let [mut a, mut b, mut c, mut d] = *state;

    // Each group of four steps updates A, D, C, B in turn. Expand the
    // schedule so both the word offsets and rotate counts are constants.
    macro_rules! round {
        ($f:expr, $k:expr, [$s0:literal, $s1:literal, $s2:literal, $s3:literal],
         $([$i:literal, $j:literal, $m:literal, $n:literal]),+ $(,)?) => {{
            let step = |w: u32, x, y, z, index: usize, shift| {
                w.wrapping_add($f(x, y, z))
                    .wrapping_add(u32::from_le_bytes(words[index]))
                    .wrapping_add($k)
                    .rotate_left(shift)
            };
            $(
                a = step(a, b, c, d, $i, $s0);
                d = step(d, a, b, c, $j, $s1);
                c = step(c, d, a, b, $m, $s2);
                b = step(b, c, d, a, $n, $s3);
            )+
        }};
    }
    round!(
        |x: u32, y, z| z ^ (x & (y ^ z)),
        0,
        [3, 7, 11, 19],
        [0, 1, 2, 3],
        [4, 5, 6, 7],
        [8, 9, 10, 11],
        [12, 13, 14, 15],
    );
    round!(
        |x: u32, y, z| (x & y) | ((x | y) & z),
        0x5A82_7999,
        [3, 5, 9, 13],
        [0, 4, 8, 12],
        [1, 5, 9, 13],
        [2, 6, 10, 14],
        [3, 7, 11, 15],
    );
    round!(
        |x: u32, y, z| x ^ y ^ z,
        0x6ED9_EBA1,
        [3, 9, 11, 15],
        [0, 8, 4, 12],
        [2, 10, 6, 14],
        [1, 9, 5, 13],
        [3, 11, 7, 15],
    );
    state[0] = state[0].wrapping_add(a);
    state[1] = state[1].wrapping_add(b);
    state[2] = state[2].wrapping_add(c);
    state[3] = state[3].wrapping_add(d);
}

pub(crate) fn invalid(error: impl Into<String>) -> io::Error {
    io::Error::new(io::ErrorKind::InvalidInput, error.into())
}

#[cfg(test)]
mod tests {
    use super::super::builder::{BlipBuilder, StoreBuilder};
    use super::*;
    use crate::image::{Blip, Compression, Context, Delay, JpegFlavor, Kind, Point, Rect, Store};

    #[test]
    fn md4_matches_rfc_vectors() {
        for (input, expected) in [
            ("", 0x31d6cfe0d16ae931b73c59d7e0c089c0_u128),
            ("a", 0xbde52cb31de33e46245e05fbdbd6fb24),
            ("abc", 0xa448017aaf21d8525fc10ae87aa6729d),
            ("message digest", 0xd9130a8164549fe818874806e1c7014b),
            (
                "abcdefghijklmnopqrstuvwxyz",
                0xd79e1c308aa5bbcdeea8ed63df412da9,
            ),
            (
                "ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789",
                0x043f8582f241db351ce627e153e7f0e4,
            ),
            (
                "12345678901234567890123456789012345678901234567890123456789012345678901234567890",
                0xe33b4ddc9c38f2199c3e7b164fcc0536,
            ),
        ] {
            assert_eq!(
                digest(input.as_bytes()).bytes(),
                expected.to_be_bytes(),
                "{input}"
            );
        }
    }

    #[test]
    fn md4_padding_and_block_boundaries() {
        for (len, expected) in [
            (55, 0xc889c81dd86c4d2e025778944ea02881_u128),
            (56, 0xd5f9a9e9257077a5f08b0b92f348b0ad),
            (63, 0x7ea3da77432d44c323671097d1348fc8),
            (64, 0x52f5076fabd22680234a3fa9f9dc5732),
            (65, 0x330e377bf231f3cacfecc2c182fe7e5b),
            (119, 0xe65dd227ccef97fa1d34d70189120f76),
            (120, 0xb03ddbd470b47c013e0c7ab2ddd763db),
            (128, 0xcb4a20a561558e29460190c91dced59f),
        ] {
            assert_eq!(
                digest(&[b'a'; 128][..len]).bytes(),
                expected.to_be_bytes(),
                "{len}"
            );
        }
    }

    #[test]
    fn borrowed_blip_shares_the_payload_and_retains_the_wire_format() {
        let jpeg = BlipBuilder::bitmap(Kind::Jpeg, b"jpeg".to_vec())
            .unwrap()
            .jpeg_flavor(JpegFlavor::Alternate)
            .unwrap()
            .tag(12)
            .two_uids();
        let emf = BlipBuilder::meta(
            Kind::Emf,
            b"emf".to_vec(),
            Rect {
                left: 5,
                top: 7,
                right: 10,
                bottom: 13,
            },
            Point { x: 20, y: 30 },
        )
        .unwrap();
        for blip in [jpeg, emf] {
            let borrowed = blip.as_borrowed();
            assert!(std::ptr::eq(borrowed.data(), blip.data()));
            assert_eq!(borrowed.uid(), blip.uid());
            let mut original = Vec::new();
            let mut copy = Vec::new();
            blip.write(&mut original, Limits::default()).unwrap();
            borrowed.write(&mut copy, Limits::default()).unwrap();
            assert_eq!(copy, original);
        }
    }

    #[test]
    fn metafile_writer_marks_raw_data_uncompressed() {
        let blip = BlipBuilder::meta(
            Kind::Wmf,
            b"wmf".as_slice(),
            Rect::default(),
            Point { x: 10, y: 20 },
        )
        .unwrap();
        let mut bytes = Vec::new();
        blip.write(&mut bytes, Limits::default()).unwrap();
        let Blip::Wmf(parsed) = Blip::parse(&bytes, Default::default()).unwrap() else {
            panic!("expected WMF")
        };
        assert_eq!(parsed.header().compression, Compression::None);
        assert_eq!(parsed.header().size, 3);
        assert_eq!(parsed.uids().effective(), digest(b"wmf"));
    }

    #[test]
    fn writes_two_uid_alternate_jpeg_losslessly() {
        let blip = BlipBuilder::bitmap(Kind::Jpeg, b"jpeg".as_slice())
            .unwrap()
            .jpeg_flavor(JpegFlavor::Alternate)
            .unwrap()
            .two_uids();
        let mut bytes = Vec::new();
        blip.write(&mut bytes, Limits::default()).unwrap();
        let Blip::Jpeg(parsed) = Blip::parse(&bytes, Default::default()).unwrap() else {
            panic!("expected JPEG")
        };
        assert_eq!(parsed.jpeg_flavor(), Some(JpegFlavor::Alternate));
        assert_eq!(parsed.uids().second(), Some(digest(b"jpeg")));
    }

    #[test]
    fn store_writer_resolves_embedded_and_delayed_payloads() {
        let mut builder = StoreBuilder::new();
        let embedded = builder
            .add_embedded(BlipBuilder::bitmap(Kind::Png, b"one".as_slice()).unwrap())
            .unwrap();
        let delayed = builder
            .add_delayed(BlipBuilder::bitmap(Kind::Png, Vec::from(&b"two"[..])).unwrap())
            .unwrap();
        let mut store_bytes = Vec::new();
        let mut delay_bytes = Vec::new();
        builder
            .write_store(&mut store_bytes, Limits::default())
            .unwrap();
        builder
            .write_delay(&mut delay_bytes, Limits::default())
            .unwrap();

        let store = Store::parse(&store_bytes, Default::default()).unwrap();
        assert!(matches!(
            store.resolve(embedded, Context::new()).unwrap(),
            Some(Blip::Png(_))
        ));
        assert!(matches!(
            store
                .resolve(
                    delayed,
                    Context::new().with_delay(Delay::new(&delay_bytes, Default::default()))
                )
                .unwrap(),
            Some(Blip::Png(_))
        ));
    }
}
