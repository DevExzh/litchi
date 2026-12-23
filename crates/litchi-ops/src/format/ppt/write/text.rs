//! Explain drawing and text properties with no native binary representation.

use super::{Code, Error, FileFormat};

pub(super) fn property_error(key: &str, fallback: Error) -> Error {
    // [MS-PPT] 2.9.14–18 and [MS-ODRAW] 2.4.13.
    let error = if ["spacing", "kern", "cap", "strike", "highlight"]
        .iter()
        .any(|name| key.eq_ignore_ascii_case(name))
    {
        Error::new(
            Code::UnsupportedProperty,
            "PPT 97–2003 character records cannot store this property",
        )
    } else if key.eq_ignore_ascii_case("lineGradient") {
        Error::new(
            Code::UnsupportedProperty,
            "PPT 97–2003 lines support solid, pattern and texture fills only",
        )
    } else {
        fallback
    };
    error
        .with_format(FileFormat::Ppt)
        .with_property_wire(key.to_owned())
}
