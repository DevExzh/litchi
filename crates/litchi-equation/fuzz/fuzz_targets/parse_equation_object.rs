#![no_main]

//! Raw bytes through the OLE equation object reader, the native stream it
//! holds and the in-place replacement of that stream. Any input yields a
//! result or a typed error.

use libfuzzer_sys::fuzz_target;
use litchi_equation::{
    Limits, MAX_EQUATION_OBJECT_BYTES, equation_object_native, read_mtef,
    replace_equation_object_native,
};

fuzz_target!(|data: &[u8]| {
    if data.len() as u64 > MAX_EQUATION_OBJECT_BYTES {
        return;
    }
    let Ok(native) = equation_object_native(data) else {
        return;
    };
    let _ = read_mtef(&native, &Limits::DEFAULT);
    if let Ok(replaced) = replace_equation_object_native(data, &native) {
        assert_eq!(equation_object_native(&replaced).unwrap(), native);
    }
});
