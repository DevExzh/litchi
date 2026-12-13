#![no_main]

//! Raw bytes through the DrawingML theme readers: the theme part, a theme
//! override and the theme family extension. Any input yields a result or a
//! typed error.

use std::hint::black_box;

use libfuzzer_sys::fuzz_target;
use litchi_drawingml::theme::{codec, family};

fuzz_target!(|data: &[u8]| {
    if data.len() > 256 << 10 {
        return;
    }
    black_box(codec::read(data, Default::default()).is_ok());
    black_box(codec::read_override(data, Default::default()).is_ok());
    black_box(family::read(data, family::Limits::default()).is_ok());
    black_box(family::part::read(data, Default::default()).is_ok());
});
