//! Non-default values for the DOCX paragraph add and set capability tests.
use litchi_ops::{Key, Props};

pub(super) fn sample(key: &'static str) -> Props<'static> {
    let value = match key {
        "framePr.w" => "4320",
        "framePr.h" => "720",
        "framePr.x" | "framePr.y" => "-90",
        "framePr.hSpace" | "framePr.vSpace" => "180",
        "framePr.hAnchor" => "margin",
        "framePr.vAnchor" => "text",
        "framePr.wrap" => "around",
        "framePr.dropCap" => "drop",
        "framePr.lines" => "3",
        _ => panic!("unhandled DOCX frame property {key}"),
    };
    Props::new().with(Key::wire(key), value)
}
