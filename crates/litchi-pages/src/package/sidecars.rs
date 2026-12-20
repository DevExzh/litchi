//! Property list access for creating Pages documents.

use std::io::Cursor;

use super::{Package, PackageError, PackageResult};

/// The canonical properties sidecar.
pub(crate) const PROPERTIES: &str = "Metadata/Properties.plist";
/// The canonical document-identifier sidecar.
pub(crate) const IDENTIFIER: &str = "Metadata/DocumentIdentifier";

fn invalid(message: &str) -> PackageError {
    PackageError::InvalidFormat(message.to_owned())
}

/// The decoded properties dictionary, or `None` when the package has none.
///
/// # Errors
///
/// [`PackageError::InvalidFormat`] when the sidecar is not a plist
/// dictionary or uses an unsupported compression.
pub(crate) fn properties(package: &Package) -> PackageResult<Option<plist::Dictionary>> {
    let Some(entry) = package
        .state
        .source
        .package()
        .iter()
        .find(|entry| entry.name() == PROPERTIES)
    else {
        return Ok(None);
    };
    if entry.is_opaque() {
        return Err(invalid(
            "the Pages properties sidecar uses an unsupported compression",
        ));
    }
    match plist::Value::from_reader(Cursor::new(entry.data())) {
        Ok(plist::Value::Dictionary(dictionary)) => Ok(Some(dictionary)),
        _ => Err(invalid(
            "the Pages properties sidecar is not a property-list dictionary",
        )),
    }
}

/// Encode `dictionary` as the binary property list Pages writes.
pub(crate) fn encode(dictionary: &plist::Dictionary) -> PackageResult<Vec<u8>> {
    let mut bytes = Vec::new();
    plist::Value::Dictionary(dictionary.clone())
        .to_writer_binary(&mut bytes)
        .map_err(|_error| invalid("the Pages properties could not be encoded"))?;
    Ok(bytes)
}
