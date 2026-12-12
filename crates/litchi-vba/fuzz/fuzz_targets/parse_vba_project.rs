#![no_main]

//! Raw bytes through the VBA project readers: the standalone project
//! payload, the validated payload and the compressed `dir` stream. Any input
//! yields a result or a typed error.

use std::hint::black_box;

use libfuzzer_sys::fuzz_target;
use litchi_vba::{Limits, Payload, codec, dir::Dir, project::Project};

fuzz_target!(|data: &[u8]| {
    let limits = Limits {
        max_modules: 16,
        max_cfb_bytes: 256 << 10,
        ..Limits::default()
    };
    if data.len() > limits.max_cfb_bytes {
        return;
    }
    if let Ok(project) = Project::read(data, &limits) {
        black_box(project.name());
        for module in project.modules() {
            black_box(module.name());
        }
    }
    black_box(Payload::read(data.to_vec(), &limits).is_ok());
    black_box(codec::decode(data, &limits).ok());
    black_box(Dir::parse(data, &limits).is_ok());
});
