#![no_main]

//! Encrypted OOXML containers through `inspect` and `open`.
//!
//! An input that starts with the compound-file signature is read as given.
//! Any other input edits a cached package, encrypted once per mode, at the
//! offsets it names before reading it. Either way the reader returns a
//! result or a typed error.

use std::sync::OnceLock;

use libfuzzer_sys::fuzz_target;
use litchi_crypto::ooxml::{self, Limits, Mode};

const PASSWORD: &str = "abc";
const SIGNATURE: &[u8] = b"\xD0\xCF\x11\xE0\xA1\xB1\x1A\xE1";

fn limits() -> Limits {
    Limits {
        max_input_bytes: 256 << 10,
        max_output_bytes: 256 << 10,
        max_plaintext_bytes: 64 << 10,
        max_encrypted_bytes: 128 << 10,
        ..Limits::default()
    }
}

/// One small package per mode, built on first use and reused afterwards.
fn packages() -> &'static [Vec<u8>; 2] {
    static PACKAGES: OnceLock<[Vec<u8>; 2]> = OnceLock::new();
    PACKAGES.get_or_init(|| {
        let plain = b"PK\x05\x06\0\0\0\0\0\0\0\0\0\0\0\0\0\0\0\0\0\0".to_vec();
        [Mode::Standard, Mode::Agile]
            .map(|mode| ooxml::encrypt(plain.clone(), PASSWORD, mode, &limits()).unwrap())
    })
}

fn read(bytes: Vec<u8>, limits: &Limits) {
    let _ = ooxml::inspect(&bytes, limits);
    if let Ok(opened) = ooxml::open(bytes, PASSWORD, limits) {
        assert!(opened.bytes().len() <= limits.max_plaintext_bytes);
    }
}

fuzz_target!(|data: &[u8]| {
    let limits = limits();
    if data.len() > limits.max_input_bytes {
        return;
    }
    if data.starts_with(SIGNATURE) {
        // Inputs as given cap the password hashing so they stay fast.
        let raw = Limits {
            max_spin_count: 1_000,
            ..limits
        };
        read(data.to_vec(), &raw);
        return;
    }
    let Some((&choice, edits)) = data.split_first() else {
        return;
    };
    let mut bytes = packages()[usize::from(choice & 1)].clone();
    let len = bytes.len();
    if choice & 2 != 0 {
        // Truncate at an offset taken from the next two bytes.
        if let [high, low, ..] = *edits {
            bytes.truncate(usize::from(u16::from_be_bytes([high, low])) % len);
        }
    }
    for edit in edits.chunks_exact(3).take(16) {
        let offset = usize::from(u16::from_be_bytes([edit[0], edit[1]]));
        if let Some(byte) = bytes.get_mut(offset) {
            *byte = edit[2];
        }
    }
    read(bytes, &limits);
});
