//! Integer arguments, checked with their parameter's name.
//!
//! PyO3 raises the built-in `OverflowError` for an `int` outside a Rust
//! integer's range (a negative count, `2**70`) and accepts `True` and
//! `False` as integers. The extractors here, used through
//! `#[pyo3(from_py_with = ...)]`, report both as `invalid_argument`
//! (`PropertyError`) naming the parameter, as every other bad argument value
//! is reported; any other extraction failure (a `str` for an `int`) stays
//! the `TypeError` PyO3 raises.

use pyo3::exceptions::PyOverflowError;
use pyo3::prelude::*;
use pyo3::types::PyBool;

use crate::errors::Failure;

/// The integer `object` holds, for the parameter `name`.
fn bounded<'py, T>(object: &Bound<'py, PyAny>, name: &str) -> PyResult<T>
where
    T: for<'a> FromPyObject<'a, 'py>,
    Bounds<T>: Range,
{
    if object.is_instance_of::<PyBool>() {
        return Err(Failure::argument(format!("{name} must be an int, not a bool")).into());
    }
    object.extract::<T>().map_err(|error| {
        let error: PyErr = error.into();
        if error.is_instance_of::<PyOverflowError>(object.py()) {
            Failure::argument(format!(
                "{name} is out of range ({} to {})",
                Bounds::<T>::MIN,
                Bounds::<T>::MAX
            ))
            .into()
        } else {
            error
        }
    })
}

/// The range of an integer type, for the message.
pub(crate) struct Bounds<T>(std::marker::PhantomData<T>);

pub(crate) trait Range {
    const MIN: i128;
    const MAX: u128;
}

macro_rules! range {
    ($($ty:ty),*) => {$(
        impl Range for Bounds<$ty> {
            const MIN: i128 = <$ty>::MIN as i128;
            const MAX: u128 = <$ty>::MAX as u128;
        }
    )*};
}

range!(u8, u32, u64, i64, usize);

/// One extractor per integer parameter, named after it; the optional ones
/// take `None` as absent.
macro_rules! int_arguments {
    ($($name:ident: $ty:ty),* $(,)?; $($optional:ident: $oty:ty),* $(,)?) => {
        $(
            #[doc = concat!("The `", stringify!($name), "` argument.")]
            pub(crate) fn $name(object: &Bound<'_, PyAny>) -> PyResult<$ty> {
                bounded(object, stringify!($name))
            }
        )*
        $(
            #[doc = concat!("The optional `", stringify!($optional), "` argument.")]
            pub(crate) fn $optional(object: &Bound<'_, PyAny>) -> PyResult<Option<$oty>> {
                if object.is_none() {
                    return Ok(None);
                }
                bounded(object, stringify!($optional)).map(Some)
            }
        )*
    };
}

int_arguments! {
    r: u8,
    g: u8,
    b: u8,
    emus: i64,
    depth: i64,
    max_nodes: i64;
    ordinal: u32,
    dense: i64,
    limit: i64,
    index: i64,
    max_cells: usize,
    max_bytes: usize,
    max_replacements: usize,
    max_changes: usize,
    max_input_bytes: u64,
    max_output_bytes: u64,
    max_findings: usize,
    max_xml_attributes: usize,
    xlsx_xml_attribute_limit: usize,
    xls_max_external_sheets: usize,
    xls_max_cached_cells: usize,
}
