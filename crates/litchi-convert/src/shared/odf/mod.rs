//! Infrastructure shared by the `OpenDocument` readers and writers: package
//! writing, `meta.xml`, XML escaping, length units and style names.

#[cfg(any(feature = "ods", feature = "odp"))]
pub(crate) mod consumption;
#[cfg(any(feature = "ods", feature = "odp"))]
mod consumption_values;
#[cfg(any(feature = "ods", feature = "odp"))]
pub(crate) mod equivalence;
pub(crate) mod meta;
pub(crate) mod names;
#[cfg(any(feature = "ods", feature = "odp"))]
mod owners;
pub(crate) mod package;
#[cfg(any(feature = "ods", feature = "odp"))]
pub(crate) mod read;
pub(crate) mod units;
#[cfg(any(feature = "ods", feature = "odp"))]
pub(crate) mod verified;
pub(crate) mod xml;
