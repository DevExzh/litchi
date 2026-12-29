//! Spreadsheet abstraction traits and value types shared across formats.
pub mod error;
#[doc(hidden)]
pub mod shift;
pub mod traits;
pub mod types;

pub use error::{Error, LimitKind, Result};
pub use traits::{Cell, WorkbookTrait, Worksheet};
pub use types::CellValue;
