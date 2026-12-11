#![no_main]

use libfuzzer_sys::fuzz_target;

use litchi_odp::{Builder, Package};

fuzz_target!(|data: &[u8]| {
    let mut builder = Builder::new();
    let mut count = 0;
    for byte in data.iter().take(8) {
        builder.add_slide(&format!("Slide {byte}")).unwrap();
        count += 1;
    }
    if count == 0 {
        return;
    }
    let output = builder.build().unwrap().to_bytes().unwrap();
    assert_eq!(
        Package::from_bytes(&output)
            .unwrap()
            .slides()
            .unwrap()
            .len(),
        count
    );
});
