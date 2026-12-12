#![no_main]

use libfuzzer_sys::fuzz_target;

use litchi_vba::{Limits, build, project};

fuzz_target!(|data: &[u8]| {
    if data.len() > 256 {
        return;
    }
    let limits = Limits {
        max_modules: 8,
        max_cfb_bytes: 128 << 10,
        ..Limits::default()
    };
    let description: String = data.iter().map(|b| char::from(b'a' + b % 26)).collect();
    let mut builder = build::Project::new("WorkbookProject").description(description);
    let count = data.len() % 5;
    for index in 0..count {
        builder = builder.module(build::Module::standard(
            format!("Module{index}"),
            "' comment\r\n",
        ));
    }
    let payload = builder.finish(&limits).unwrap();
    let parsed = project::Project::read(payload.bytes(), &limits).unwrap();
    assert_eq!(parsed.name(), "WorkbookProject");
    assert_eq!(parsed.modules().len(), count);
});
