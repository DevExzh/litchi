//! Infrastructure shared by the `OpenDocument` readers and writers: package
//! writing, `meta.xml`, XML escaping, length units and style names.

#[cfg(any(feature = "ods", feature = "odp"))]
pub(crate) mod consumption;
#[cfg(any(feature = "ods", feature = "odp"))]
mod consumption_values;
pub(crate) mod meta;
pub(crate) mod names;
pub(crate) mod package;
#[cfg(any(feature = "ods", feature = "odp"))]
pub(crate) mod read;
pub(crate) mod units;
pub(crate) mod xml;
