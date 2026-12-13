#![no_main]

use libfuzzer_sys::fuzz_target;

use litchi_drawingml::theme::family::{self, Family, Limits};

fuzz_target!(|data: &[u8]| {
    if data.len() > 1024 {
        return;
    }
    let name = String::from_utf8_lossy(data);
    let Ok(original) = Family::new(
        &name,
        "{00112233-4455-6677-8899-AABBCCDDEEFF}",
        "{FFEEDDCC-BBAA-9988-7766-554433221100}",
    ) else {
        return;
    };
    let limits = Limits::default();
    let xml = family::write(&original, limits).unwrap();
    let copy = family::read(&xml, limits).unwrap();
    assert_eq!(copy.name(), original.name());
    assert_eq!(copy.id(), original.id());
    assert_eq!(copy.variant_id(), original.variant_id());
});
