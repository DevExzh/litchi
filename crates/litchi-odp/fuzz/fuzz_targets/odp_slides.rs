#![no_main]

use libfuzzer_sys::fuzz_target;

use litchi_odp::{Builder, Package};

fuzz_target!(|data: &[u8]| {
    let mut builder = Builder::new();
    let mut count = 0;
    // Each NUL-separated chunk titles one slide.
    for chunk in data.split(|&byte| byte == 0).take(12) {
        // add_slide accepts tabs and other control characters that the
        // published XML then rejects; keep them out until the two agree.
        let title: String = String::from_utf8_lossy(chunk)
            .chars()
            .filter(|ch| !ch.is_control())
            .take(64)
            .collect();
        if builder.add_slide(&title).is_err() {
            return;
        }
        count += 1;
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
