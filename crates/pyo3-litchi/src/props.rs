//! Python property arguments as `litchi::Props`: properties are passed
//! as plain dicts, and dotted keys are legal in dicts.
//!
//! `File.set`, `File.add` and the `Edit` verbs take their properties as a
//! mapping of property keys to values. Each value is converted by its Python
//! type, as `litchi::PropValue` types it: `None` clears the property, `bool`,
//! `int` and `float` stay typed, `str` is coerced through the key's value
//! type when the verb stages it ("12pt", "#1F4E79", "true"), a `Length` is
//! its exact text in points (or EMUs), an `RGBColor` its `#RRGGBB` text, and
//! a list or tuple of `str` is a list value. Any other type is refused with
//! `invalid_value`, naming the key: nothing is guessed from a value's
//! attributes. The registry, not the bindings, decides what a key accepts,
//! so an unknown key or an invalid value raises the same `PropertyError`
//! with the same did-you-mean suggestion as Rust.
//!
//! Every value is copied into an owned `Props<'static>` while the GIL is
//! held, once, so the verb can then run with the GIL released.

use litchi::{PropValue, Props};
use pyo3::prelude::*;
use pyo3::pybacked::PyBackedStr;
use pyo3::types::{PyDict, PyList, PyTuple};

use crate::common::{Length, RGBColor};
use crate::errors::Failure;

/// The Python types a property value may have, tried in this order (`bool`
/// before `int`, since `bool` is an `int` subclass; `int` before `float`,
/// since a float extraction would accept an `int`).
#[derive(FromPyObject)]
enum Value {
    Null(Null),
    Bool(bool),
    Int(i64),
    Unsigned(u64),
    Wide(i128),
    WideUnsigned(u128),
    Float(Float),
    Text(PyBackedStr),
    Length(Length),
    Color(RGBColor),
    List(TextList),
}

/// `None`.
struct Null;

impl<'a, 'py> FromPyObject<'a, 'py> for Null {
    type Error = PyErr;

    fn extract(object: Borrowed<'a, 'py, PyAny>) -> PyResult<Self> {
        if object.is_none() {
            Ok(Self)
        } else {
            Err(pyo3::exceptions::PyTypeError::new_err("not None"))
        }
    }
}

/// A `float` (not an `int`, which the integer variants take first, and not
/// an object that merely defines `__float__`).
struct Float(f64);

impl<'a, 'py> FromPyObject<'a, 'py> for Float {
    type Error = PyErr;

    fn extract(object: Borrowed<'a, 'py, PyAny>) -> PyResult<Self> {
        Ok(Self(object.cast::<pyo3::types::PyFloat>()?.value()))
    }
}

/// A `list` or `tuple` of `str` (not any iterable: a `str` is one value and
/// a `dict` is no list).
struct TextList(Vec<String>);

impl<'a, 'py> FromPyObject<'a, 'py> for TextList {
    type Error = PyErr;

    fn extract(object: Borrowed<'a, 'py, PyAny>) -> PyResult<Self> {
        if !(object.is_instance_of::<PyList>() || object.is_instance_of::<PyTuple>()) {
            return Err(pyo3::exceptions::PyTypeError::new_err(
                "not a list or tuple",
            ));
        }
        Ok(Self(object.extract()?))
    }
}

impl Value {
    fn into_prop(self) -> PropValue<'static> {
        match self {
            Self::Null(Null) => PropValue::Null,
            Self::Bool(flag) => PropValue::Bool(flag),
            Self::Int(number) => PropValue::Int(number),
            Self::Unsigned(number) => PropValue::from(number),
            Self::Wide(number) => PropValue::from(number),
            Self::WideUnsigned(number) => PropValue::from(number),
            Self::Float(Float(number)) => PropValue::Number(number),
            Self::Text(text) => PropValue::from(text.to_string()),
            Self::Length(length) => PropValue::from(length.prop_text()),
            Self::Color(color) => PropValue::from(color.prop_text()),
            Self::List(TextList(items)) => PropValue::from(items),
        }
    }
}

/// A verb's `props` argument: a `dict` of `str` keys to values, converted
/// once; anything else is `invalid_argument`.
pub(crate) struct PropsArg(pub(crate) Props<'static>);

impl<'a, 'py> FromPyObject<'a, 'py> for PropsArg {
    type Error = PyErr;

    fn extract(object: Borrowed<'a, 'py, PyAny>) -> PyResult<Self> {
        props(&object).map(Self)
    }
}

impl PropsArg {
    /// The properties of an optional argument: none for `None`.
    pub(crate) fn or_empty(props: Option<Self>) -> Props<'static> {
        props.map_or_else(Props::new, |props| props.0)
    }
}

/// The properties of `value`: a `dict` of `str` keys, or `None` for no
/// properties.
fn props(value: &Bound<'_, PyAny>) -> PyResult<Props<'static>> {
    if value.is_none() {
        return Ok(Props::new());
    }
    let Ok(dict) = value.cast::<PyDict>() else {
        return Err(Failure::new(
            litchi::Code::InvalidArgument,
            "props must be a dict of property keys to values, or None",
        )
        .into());
    };
    let mut props = Props::with_capacity(dict.len());
    for (key, value) in dict.iter() {
        let Ok(key) = key.extract::<PyBackedStr>() else {
            return Err(
                Failure::new(litchi::Code::InvalidArgument, "property keys must be str").into(),
            );
        };
        let value = value.extract::<Value>().map_err(|_| {
            invalid(
                &key,
                "a property value must be None, bool, int, float, str, Length, RGBColor or a \
                 list of str",
            )
        })?;
        props.push(litchi::Key::wire(key.to_string()), value.into_prop());
    }
    Ok(props)
}

/// An `invalid_value` failure naming the property (never its value, which is
/// authored content).
fn invalid(key: &str, reason: &str) -> Failure {
    Failure::new(
        litchi::Code::InvalidValue,
        format!("property \"{key}\": {reason}"),
    )
}
