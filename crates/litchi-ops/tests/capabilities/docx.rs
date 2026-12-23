//! Drawing write access in the Word capability report.

use litchi_ops::capabilities::{Element, Property};

pub(super) fn drawing_property(element: Element, property: Property) {
    let name = property.name();
    let write = !matches!(
        name,
        "name"
            | "floating"
            | "hPosition"
            | "vPosition"
            | "behindText"
            | "behindDoc"
            | "relativeHeight"
    );
    assert_eq!(
        (property.add(), property.set()),
        (write, write && !matches!(name, "text" | "shadow")),
        "{} {name}",
        element.name()
    );
}
