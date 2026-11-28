//! Integer arguments whose Python value does not fit the Rust type.
//!
//! PyO3 raises the built-in `OverflowError` for an `int` outside a Rust
//! integer's range (a negative count, `2**70`). [`Int`] extracts the same
//! integer and reports that case as `invalid_argument` (`PropertyError`),
//! as every other bad argument value is reported; any other extraction
//! failure (a `str` for an `int`) stays the `TypeError` PyO3 raises.

use pyo3::exceptions::PyOverflowError;
use pyo3::prelude::*;

use crate::errors::Failure;

/// An integer argument of Rust type `T`.
#[derive(Clone, Copy, Debug)]
pub(crate) struct Int<T>(pub(crate) T);

impl<'a, 'py, T> FromPyObject<'a, 'py> for Int<T>
where
    T: FromPyObject<'a, 'py>,
    Bounds<T>: Range,
{
    type Error = PyErr;

    fn extract(object: Borrowed<'a, 'py, PyAny>) -> PyResult<Self> {
        let py = object.py();
        match T::extract(object) {
            Ok(value) => Ok(Self(value)),
            Err(error) => {
                let error: PyErr = error.into();
                if error.is_instance_of::<PyOverflowError>(py) {
                    Err(Failure::argument(format!(
                        "the integer is out of range ({} to {})",
                        Bounds::<T>::MIN,
                        Bounds::<T>::MAX
                    ))
                    .into())
                } else {
                    Err(error)
                }
            },
        }
    }
}

impl<T> Int<T> {
    /// The value of an optional argument.
    pub(crate) fn opt(value: Option<Self>) -> Option<T> {
        value.map(|value| value.0)
    }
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

range!(u8, u32, i64, usize);
