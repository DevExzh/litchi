#![no_main]

use libfuzzer_sys::fuzz_target;

use litchi_crypto::ooxml::{self, Kind, Limits, Mode};

fuzz_target!(|data: &[u8]| {
    let Some((&choice, payload)) = data.split_first() else {
        return;
    };
    if payload.is_empty() || payload.len() > 4096 {
        return;
    }
    let limits = Limits {
        max_input_bytes: 128 << 10,
        max_output_bytes: 128 << 10,
        max_plaintext_bytes: 4096,
        max_encrypted_bytes: 8192,
        ..Limits::default()
    };
    let mode = if choice & 1 == 0 {
        Mode::Standard
    } else {
        Mode::Agile
    };
    let bytes = ooxml::encrypt(payload.to_vec(), "test password", mode, &limits).unwrap();
    assert!(bytes.len() <= limits.max_output_bytes);
    assert_eq!(
        ooxml::inspect(&bytes, &limits).unwrap(),
        Kind::Encrypted(mode)
    );
    assert_eq!(
        ooxml::open(bytes, "test password", &limits)
            .unwrap()
            .bytes(),
        payload
    );
});
