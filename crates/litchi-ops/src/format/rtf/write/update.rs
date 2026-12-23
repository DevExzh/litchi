//! Translate native picture and section update positions to batch command indices.

use crate::error::{Code, Error};

#[cold]
#[inline(never)]
pub(super) fn unsupported(key: &str, message: &'static str) -> Error {
    Error::new(Code::UnsupportedProperty, message)
        .with_property_wire(key.to_owned())
        .with_format(litchi_core::FileFormat::Rtf)
}

// A native update can span two picture groups, or an unchanged section
// can be omitted entirely. Only the adapter knows the command ordinals.
pub(super) fn error(error: litchi_rtf::edit::Error, commands: &[usize]) -> Error {
    if let litchi_rtf::edit::Error::Update { index, source } = error {
        let error = Error::from(*source);
        if let Some(&command) = commands.get(index) {
            return error.with_item(command);
        }
        return error;
    }
    Error::from(error)
}
