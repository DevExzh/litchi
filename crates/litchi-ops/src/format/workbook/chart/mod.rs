//! Worksheet charts of XML and binary workbooks.
//!
//! Both workbook forms keep a chart in the same XML part, so the property
//! table, the reading of cell ranges and the admission of a chart live
//! here. The format adapters resolve paths and publish the package.

mod add;
mod anchor;
mod budget;
mod host;
pub(crate) mod plot;
mod ranges;
mod set;
mod table;

use litchi_core::FileFormat;
#[cfg(not(feature = "xlsx"))]
use litchi_xlsb::builder::chart::Anchor;
#[cfg(feature = "xlsx")]
use litchi_xlsx::builder::chart::Anchor;

pub(crate) use add::new_chart;
#[cfg(feature = "xlsx")]
pub(crate) use anchor::anchor_range;
pub(crate) use anchor::{Geometry, anchor_cells};
use budget::{ExpansionLedger, StageLedger, expanded_limit, scalar_text_bytes, staged_limit};
pub(crate) use host::{Cells, Host, Stored};
pub(crate) use set::{Scope, Target, change, new_series};
pub(crate) use table::*;

use crate::error::{Code, Error, Result};
use crate::props::Props;
use crate::value::Scalar;

fn error(code: Code, message: &'static str, format: FileFormat) -> Error {
    Error::new(code, message).with_format(format)
}

/// Refuse text that an XML part cannot hold, by the caller's key.
fn check_text(props: &Props<'_>, format: FileFormat) -> Result<()> {
    let fits = |text: &str| text.chars().all(litchi_core::xml::is_xml_char);
    match props
        .iter()
        .find(|(_, value)| value.as_text().is_some_and(|text| !fits(text)))
    {
        Some((key, _)) => Err(error(
            Code::InvalidValue,
            "the text has a character that XML does not allow",
            format,
        )
        .with_property_wire(key.as_str().to_owned())),
        None => Ok(()),
    }
}

fn text(value: Option<Scalar<'_>>) -> Option<String> {
    match value {
        Some(Scalar::Text(value) | Scalar::Token(value)) => Some(value.to_owned()),
        _ => None,
    }
}

fn int(value: Option<Scalar<'_>>) -> u32 {
    match value {
        Some(Scalar::Int(value)) => u32::try_from(value).unwrap_or(0),
        _ => 0,
    }
}
