#![no_main]
#![forbid(unsafe_code)]

use libfuzzer_sys::fuzz_target;
use std::fmt::Write as _;
use xml_minifier::audit::{self, Error, Limits, Resource};

fuzz_target!(|data: &[u8]| {
    let Some((&budget, names)) = data.split_first() else {
        return;
    };
    let budget = usize::from(budget);
    let limits = Limits::default().narrow(Resource::Attributes, budget);
    let mut xml = String::from("<row");
    let mut seen = [false; 256];
    let mut first_error = None;
    let names = &names[..names.len().min(257)];
    for (index, &byte) in names.iter().enumerate() {
        // Many distinct names end in the same digit.
        write!(&mut xml, " a{byte}=\"{index}\"").unwrap();
        let duplicate = std::mem::replace(&mut seen[usize::from(byte)], true);
        if duplicate || index == budget {
            first_error.get_or_insert(duplicate);
        }
    }
    xml.push_str("/>");
    for verify in [audit::verify, audit::verify_source, audit::verify_authored] {
        let result = verify(xml.as_bytes(), limits);
        match first_error {
            None => assert_eq!(result.unwrap().attributes(), names.len()),
            Some(true) => assert!(
                matches!(result, Err(Error::Malformed { detail, .. }) if detail.contains("duplicated attribute"))
            ),
            Some(false) => assert!(
                matches!(result, Err(Error::Limit { resource: Resource::Attributes, actual, .. }) if actual == budget + 1)
            ),
        }
    }
});
