//! The typed vocabulary of the unified operations: element kinds, property
//! keys that carry their value type, and the enumerated values of those
//! properties.
//!
//! Everything here is generated from the property registry's spec tables
//! (through the registry goldens, by `tests/vocabulary.rs`):
//!
//! - [`ElementKind`] names every element type any format has (`paragraph`,
//!   `cell`, `slide`). Whether a format has a kind is a runtime question,
//!   answered by [`Capabilities`](crate::capabilities::Capabilities) and by
//!   the typed error a verb returns.
//! - [`keys`] holds one [`PropKey`] constant per property name, typed with
//!   the value the property takes: `keys::BOLD: PropKey<bool>`,
//!   `keys::font::SIZE: PropKey<Length>`, `keys::paragraph::ALIGN:
//!   PropKey<OrText<tokens::Align>>`. Dotted names nest as modules
//!   (`font.latin` is [`keys::font::LATIN`]).
//! - [`tokens`] holds one enum per closed vocabulary.
//!
//! A small set of names remains intentionally dynamic because one wire name
//! spans unrelated value domains across elements. These names are available
//! through explicit wire keys and their scoped forms carry the concrete type
//! where the element declares one. The dynamic exceptions are
//! `cachedValue`, `col`, `height`, `highlight`, `hyperlink`, `indent`,
//! `merge`, `outline`, `value`, `width`, `x` and `y`. `AnyScalar` remains for
//! scalar wire fields and `OrText<T>` remains available for a format that
//! explicitly admits free text alongside `T`.
//!
//! A property name whose value type differs between formats or elements
//! takes a union: integers and numbers widen to `f64`; a type that is free
//! text in another format is [`OrText`] (`OrText<Length>`,
//! `OrText<tokens::Align>`); any other mixture is [`AnyValue`]. Each format still checks the value against its
//! own type when the assignment is staged, and refuses what it cannot take
//! with `invalid_value`.
//!
//! The text forms (`"paragraph"`, `"font.bold"`, `"center"`) are the wire
//! layer used by the CLI, batch payloads and the Python binding: they parse
//! through [`str::parse`] ([`ElementKind`], every token enum) and
//! [`Key::wire`](crate::props::Key::wire).
//!
//! ```
//! use litchi_ops::props::Props;
//! use litchi_ops::value::Length;
//! use litchi_ops::vocab::{ElementKind, keys, tokens};
//!
//! let props = Props::new()
//!     .with(keys::BOLD, true)
//!     .with(keys::run::SIZE, Length::from_points(12))
//!     .with(keys::paragraph::ALIGN, tokens::Align::Center);
//! assert_eq!(props.value(keys::BOLD), Some(true));
//! assert_eq!(props.value(keys::run::SIZE), Some(Length::from_points(12)));
//! assert_eq!("paragraph".parse::<ElementKind>()?, ElementKind::Paragraph);
//! assert_eq!(ElementKind::Paragraph.as_str(), "paragraph");
//! # Ok::<(), litchi_ops::Error>(())
//! ```

use std::borrow::Cow;
use std::fmt;
use std::marker::PhantomData;

use crate::error::{Code, Error};
use crate::node::Value;
use crate::props::{Key, PropValue, Token};
use crate::value::{Color, Length};

/// Declares [`ElementKind`] from the generated table.
macro_rules! element_kinds {
    ($($(#[$doc:meta])* $variant:ident => $wire:literal,)+) => {
        /// An element type of the unified document model: the `type` of a
        /// node and the kind `add` creates.
        ///
        /// Its wire spelling ([`ElementKind::as_str`], [`std::fmt::Display`],
        /// serde) is the OfficeCLI `type` string. [`str::parse`] reads it ASCII
        /// case-insensitively.
        ///
        /// ```
        /// use litchi_ops::vocab::ElementKind;
        ///
        /// let kind: ElementKind = "Paragraph".parse()?;
        /// assert_eq!(kind, ElementKind::Paragraph);
        /// assert_eq!(kind.to_string(), "paragraph");
        /// assert!("para".parse::<ElementKind>().is_err());
        /// # Ok::<(), litchi_ops::Error>(())
        /// ```
        #[derive(Debug, Clone, Copy, PartialEq, Eq, PartialOrd, Ord, Hash)]
        #[non_exhaustive]
        pub enum ElementKind {
            $($(#[$doc])* $variant,)+
        }

        impl ElementKind {
            /// Every kind, in wire-name order.
            pub const ALL: &'static [Self] = &[$(Self::$variant,)+];

            /// The wire spelling: the OfficeCLI `type` string.
            #[must_use]
            pub const fn as_str(self) -> &'static str {
                match self {
                    $(Self::$variant => $wire,)+
                }
            }
        }
    };
}

/// Declares one token enum from the generated table.
macro_rules! token_enum {
    (
        $(#[$doc:meta])*
        $name:ident {
            $($(#[$vdoc:meta])* $variant:ident => $wire:literal,)+
        }
    ) => {
        $(#[$doc])*
        ///
        /// Converts into a [`PropValue`](crate::props::PropValue) token;
        /// [`str::parse`] reads the wire spelling ASCII case-insensitively.
        #[derive(Debug, Clone, Copy, PartialEq, Eq, PartialOrd, Ord, Hash)]
        #[non_exhaustive]
        pub enum $name {
            $($(#[$vdoc])* $variant,)+
        }

        impl $crate::vocab::TokenEnum for $name {
            const NAME: &'static str = stringify!($name);
            const ALL: &'static [Self] = &[$(Self::$variant,)+];

            fn as_str(self) -> &'static str {
                match self {
                    $(Self::$variant => $wire,)+
                }
            }
        }

        impl $name {
            /// The wire spelling.
            #[must_use]
            pub fn as_str(self) -> &'static str {
                $crate::vocab::TokenEnum::as_str(self)
            }
        }

        $crate::vocab::token_impls!($name);
    };
}

/// The trait impls every token enum shares.
macro_rules! token_impls {
    ($name:ident) => {
        impl std::fmt::Display for $name {
            fn fmt(&self, formatter: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
                formatter.write_str(self.as_str())
            }
        }

        impl std::str::FromStr for $name {
            type Err = $crate::Error;

            fn from_str(text: &str) -> Result<Self, Self::Err> {
                $crate::vocab::parse_token(text)
            }
        }

        impl From<$name> for $crate::props::PropValue<'_> {
            fn from(value: $name) -> Self {
                $crate::props::PropValue::Token($crate::props::Token::new(value.as_str()))
            }
        }

        impl serde::Serialize for $name {
            fn serialize<S: serde::Serializer>(&self, serializer: S) -> Result<S::Ok, S::Error> {
                serializer.serialize_str(self.as_str())
            }
        }

        impl<'de> serde::Deserialize<'de> for $name {
            fn deserialize<D: serde::Deserializer<'de>>(deserializer: D) -> Result<Self, D::Error> {
                let text = <std::borrow::Cow<'de, str>>::deserialize(deserializer)?;
                text.parse().map_err(serde::de::Error::custom)
            }
        }
    };
}

pub(crate) use token_impls;

mod kinds;

/// The enumerated values of the properties, one enum per closed vocabulary.
///
/// A property name whose vocabulary differs between formats takes the union
/// of their values; each format refuses a value it does not have with
/// `invalid_value`.
pub mod tokens {
    include!("vocab/tokens.rs");
}

/// One typed key per property name. Dotted names nest as modules:
/// `font.latin` is [`keys::font::LATIN`].
pub mod keys {
    include!("vocab/keys.rs");

    /// `lineWidth` (number): the chart line width this name had before
    /// shapes and placeholders declared it as a length.
    #[deprecated(
        note = "lineWidth is a length on shapes and placeholders and a number on charts; use keys::shape::LINE_WIDTH, keys::placeholder::LINE_WIDTH or keys::chart::LINE_WIDTH"
    )]
    pub const LINE_WIDTH: PropKey<f64> = PropKey::new("lineWidth");
}

impl ElementKind {
    /// The kind spelled `name` exactly, in constant evaluation: the spec
    /// tables name their kinds with it.
    #[must_use]
    #[cfg_attr(
        not(test),
        allow(
            dead_code,
            reason = "read by the format adapters' spec tables, which a build may not have"
        )
    )]
    pub(crate) const fn from_wire_const(name: &str) -> Option<Self> {
        let mut index = 0;
        while index < Self::ALL.len() {
            let kind = Self::ALL[index];
            if const_eq(kind.as_str().as_bytes(), name.as_bytes()) {
                return Some(kind);
            }
            index += 1;
        }
        None
    }

    /// The kind spelled `name`, ignoring ASCII case.
    #[must_use]
    pub fn from_wire(name: &str) -> Option<Self> {
        Self::ALL
            .iter()
            .copied()
            .find(|kind| kind.as_str().eq_ignore_ascii_case(name))
    }
}

/// The kind a spec table names; a name outside the generated vocabulary
/// fails the build.
#[cfg_attr(
    not(test),
    allow(
        dead_code,
        reason = "read by the format adapters' spec tables, which a build may not have"
    )
)]
pub(crate) const fn kind_of(name: &str) -> ElementKind {
    match ElementKind::from_wire_const(name) {
        Some(kind) => kind,
        None => panic!(
            "an element type is not in the typed vocabulary: add it to src/vocab/kinds.rs and bless"
        ),
    }
}

#[cfg_attr(
    not(test),
    allow(
        dead_code,
        reason = "read by the format adapters' spec tables, which a build may not have"
    )
)]
const fn const_eq(a: &[u8], b: &[u8]) -> bool {
    if a.len() != b.len() {
        return false;
    }
    let mut index = 0;
    while index < a.len() {
        if a[index] != b[index] {
            return false;
        }
        index += 1;
    }
    true
}

impl fmt::Display for ElementKind {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        formatter.write_str(self.as_str())
    }
}

impl std::str::FromStr for ElementKind {
    type Err = Error;

    fn from_str(text: &str) -> Result<Self, Self::Err> {
        Self::from_wire(text.trim()).ok_or_else(|| {
            let mut error = Error::new(Code::InvalidArgument, "unknown element type");
            if let Some(near) = nearest(text, Self::ALL.iter().map(|kind| kind.as_str())) {
                error = error.with_suggestion(format!("did you mean '{near}'?"));
            }
            error
        })
    }
}

impl serde::Serialize for ElementKind {
    fn serialize<S: serde::Serializer>(&self, serializer: S) -> Result<S::Ok, S::Error> {
        serializer.serialize_str(self.as_str())
    }
}

impl<'de> serde::Deserialize<'de> for ElementKind {
    fn deserialize<D: serde::Deserializer<'de>>(deserializer: D) -> Result<Self, D::Error> {
        let text = <Cow<'de, str>>::deserialize(deserializer)?;
        text.parse().map_err(serde::de::Error::custom)
    }
}

/// The closest spelling to `text` among `candidates`, for "did you mean".
fn nearest<'c>(text: &str, candidates: impl Iterator<Item = &'c str>) -> Option<&'c str> {
    let text = text.trim().to_ascii_lowercase();
    candidates
        .map(|candidate| (distance(&text, &candidate.to_ascii_lowercase()), candidate))
        .filter(|(distance, candidate)| *distance <= candidate.len().div_ceil(3).max(1))
        .min_by_key(|(distance, _)| *distance)
        .map(|(_, candidate)| candidate)
}

/// Levenshtein distance over bytes.
fn distance(a: &str, b: &str) -> usize {
    let b = b.as_bytes();
    let mut row: Vec<usize> = (0..=b.len()).collect();
    for (i, &ca) in a.as_bytes().iter().enumerate() {
        let mut previous = row[0];
        row[0] = i + 1;
        for (j, &cb) in b.iter().enumerate() {
            let current = row[j + 1];
            row[j + 1] = if ca == cb {
                previous
            } else {
                1 + previous.min(row[j]).min(current)
            };
            previous = current;
        }
    }
    row[b.len()]
}

/// A closed vocabulary generated into [`tokens`].
pub trait TokenEnum: Copy + Eq + fmt::Debug + 'static {
    /// The enum's name, for messages.
    const NAME: &'static str;
    /// Every value, in declaration order.
    const ALL: &'static [Self];

    /// The wire spelling.
    fn as_str(self) -> &'static str;

    /// The value spelled `text`, ignoring ASCII case and surrounding white
    /// space.
    fn from_wire(text: &str) -> Option<Self> {
        let text = text.trim();
        Self::ALL
            .iter()
            .copied()
            .find(|value| value.as_str().eq_ignore_ascii_case(text))
    }

    /// Interpret a legacy boolean wire value when this token vocabulary has
    /// the canonical `single` and `none` spellings. Other token enums refuse
    /// the alias by returning `None`.
    fn from_bool(value: bool) -> Option<Self> {
        Self::from_wire(if value { "single" } else { "none" })
    }
}

/// Parses a token enum, with a suggestion on a near miss.
pub(crate) fn parse_token<E: TokenEnum>(text: &str) -> Result<E, Error> {
    E::from_wire(text).ok_or_else(|| {
        let mut error = Error::new(
            Code::InvalidValue,
            format!("the value is not a {} value", E::NAME),
        );
        if let Some(near) = nearest(text, E::ALL.iter().map(|value| value.as_str())) {
            error = error.with_suggestion(format!("did you mean '{near}'?"));
        }
        error
    })
}

/// A property key that carries its value type `V`.
///
/// The constants in [`keys`] are the only `PropKey`s; each
/// converts into a [`Key`] in its canonical spelling.
///
/// ```
/// use litchi_ops::vocab::{PropKey, keys};
///
/// let key: PropKey<bool> = keys::BOLD;
/// assert_eq!(key.name(), "bold");
/// assert_eq!(keys::font::LATIN.name(), "font.latin");
/// ```
pub struct PropKey<V: ?Sized> {
    name: &'static str,
    value: PhantomData<fn() -> V>,
}

impl<V: ?Sized> PropKey<V> {
    pub(crate) const fn new(name: &'static str) -> Self {
        Self {
            name,
            value: PhantomData,
        }
    }

    /// The canonical property name.
    #[must_use]
    pub const fn name(self) -> &'static str {
        self.name
    }

    /// The key as the untyped [`Key`] a property list holds.
    #[must_use]
    pub const fn key(self) -> Key<'static> {
        Key::canonical(self.name)
    }
}

impl<V: ?Sized> Clone for PropKey<V> {
    fn clone(&self) -> Self {
        *self
    }
}

impl<V: ?Sized> Copy for PropKey<V> {}

impl<V: ?Sized> PartialEq for PropKey<V> {
    fn eq(&self, other: &Self) -> bool {
        self.name == other.name
    }
}

impl<V: ?Sized> Eq for PropKey<V> {}

impl<V: ?Sized> std::hash::Hash for PropKey<V> {
    fn hash<H: std::hash::Hasher>(&self, state: &mut H) {
        self.name.hash(state);
    }
}

impl<V: ?Sized> fmt::Debug for PropKey<V> {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        formatter.debug_tuple("PropKey").field(&self.name).finish()
    }
}

impl<V: ?Sized> fmt::Display for PropKey<V> {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        formatter.write_str(self.name)
    }
}

impl<V: ?Sized> From<PropKey<V>> for Key<'_> {
    fn from(key: PropKey<V>) -> Self {
        Key::canonical(key.name)
    }
}

/// The value type of a [`PropKey`]: what a typed read returns.
pub trait PropType: 'static {
    /// The value a typed read returns.
    type Value;

    /// The typed value of a node view entry, or `None` when the entry holds
    /// another type.
    fn from_view(value: &Value<'_>) -> Option<Self::Value>;

    /// The typed value of an assignment, or `None` when it holds another
    /// type (text is not parsed: an assignment's text is coerced by the
    /// registry, per format).
    fn from_prop(value: &PropValue<'_>) -> Option<Self::Value>;
}

/// A value an assignment to a key of type `V` accepts.
///
/// | Key type | Accepts |
/// |---|---|
/// | `bool` | `bool` |
/// | `i64` | Rust integers |
/// | `f64` | `f32`, `f64` and integers up to 32 bits |
/// | [`Length`], [`Color`] | that type |
/// | [`Text`] | `&str`, `String`, `Cow<str>` |
/// | [`AnyScalar`] | text, `bool`, integers and floats |
/// | [`List`] | `Vec<String>`, `Vec<&str>`, `&[String]` |
/// | a [`tokens`] enum `E` | `E` |
/// | [`OrText<T>`] | what `T` accepts, or text |
/// | [`AnyValue`] | anything [`PropValue`] converts from, token enums included |
///
/// Every key also takes [`Clear`], which clears the property where the
/// property allows it.
pub trait Accepts<'a, V: ?Sized> {
    /// The assignment's value.
    fn into_prop_value(self) -> PropValue<'a>;
}

/// Clears a property: the typed form of [`PropValue::Null`].
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash, Default)]
pub struct Clear;

impl From<Clear> for PropValue<'_> {
    fn from(_: Clear) -> Self {
        PropValue::Null
    }
}

/// Free text.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub enum Text {}

/// Text, a boolean, an integer or a number, kept as given.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub enum AnyScalar {}

/// A list of text items.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub enum List {}

/// The union value type of a property whose type differs between formats
/// or elements (`width` is an integer in one format and a length in
/// another): it takes anything a [`PropValue`] converts from, and each
/// format coerces it to its own type.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub enum AnyValue {}

/// The value of a property that has type `T` in some formats and is free
/// text in others: a `T`, or other text.
///
/// ```
/// use litchi_ops::vocab::{OrText, tokens::Align};
///
/// assert_eq!(OrText::<Align>::parse("center"), OrText::Value(Align::Center));
/// assert_eq!(OrText::<Align>::parse("inside"), OrText::Text("inside".to_owned()));
/// ```
#[derive(Debug, Clone, PartialEq, Eq, Hash)]
pub enum OrText<T> {
    /// A value of the typed form.
    Value(T),
    /// Text outside it.
    Text(String),
}

impl<T> OrText<T> {
    /// The typed value, if this is one.
    #[must_use]
    pub fn value(&self) -> Option<&T> {
        match self {
            Self::Value(value) => Some(value),
            Self::Text(_) => None,
        }
    }
}

impl<E: TokenEnum> OrText<E> {
    /// The value spelled `text`: a token when the vocabulary has it.
    #[must_use]
    pub fn parse(text: &str) -> Self {
        E::from_wire(text).map_or_else(|| Self::Text(text.to_owned()), Self::Value)
    }
}

/// The typed reading of an [`OrText`] key: the typed form, else the text.
impl<T: PropType> PropType for OrText<T> {
    type Value = OrText<T::Value>;

    fn from_view(value: &Value<'_>) -> Option<OrText<T::Value>> {
        T::from_view(value)
            .map(OrText::Value)
            .or_else(|| match value {
                Value::Text(text) => Some(OrText::Text(text.as_ref().to_owned())),
                Value::Token(token) => Some(OrText::Text((*token).to_owned())),
                _ => None,
            })
    }

    fn from_prop(value: &PropValue<'_>) -> Option<OrText<T::Value>> {
        T::from_prop(value)
            .map(OrText::Value)
            .or_else(|| match value {
                PropValue::Text(text) => Some(OrText::Text(text.as_ref().to_owned())),
                PropValue::Token(token) => Some(OrText::Text(token.as_str().to_owned())),
                _ => None,
            })
    }
}

/// Text inputs of an [`OrText`] key, and [`Clear`].
macro_rules! or_text_inputs {
    ($($generic:ident)?; $target:ty) => {
        impl<'a, $($generic: TokenEnum)?> Accepts<'a, OrText<$target>> for &'a str {
            fn into_prop_value(self) -> PropValue<'a> {
                PropValue::from(self)
            }
        }

        impl<'a, $($generic: TokenEnum)?> Accepts<'a, OrText<$target>> for &'a String {
            fn into_prop_value(self) -> PropValue<'a> {
                PropValue::from(self)
            }
        }

        impl<'a, $($generic: TokenEnum)?> Accepts<'a, OrText<$target>> for String {
            fn into_prop_value(self) -> PropValue<'a> {
                PropValue::from(self)
            }
        }

        impl<'a, $($generic: TokenEnum)?> Accepts<'a, OrText<$target>> for Clear {
            fn into_prop_value(self) -> PropValue<'a> {
                PropValue::Null
            }
        }
    };
}

macro_rules! plain_type {
    ($ty:ty, $view:pat => $view_out:expr, $prop:pat => $prop_out:expr, [$($input:ty),*]) => {
        impl PropType for $ty {
            type Value = $ty;

            fn from_view(value: &Value<'_>) -> Option<Self::Value> {
                match value {
                    $view => Some($view_out),
                    _ => None,
                }
            }

            fn from_prop(value: &PropValue<'_>) -> Option<Self::Value> {
                match value {
                    $prop => Some($prop_out),
                    _ => None,
                }
            }
        }

        $(
            impl<'a> Accepts<'a, $ty> for $input {
                fn into_prop_value(self) -> PropValue<'a> {
                    PropValue::from(self)
                }
            }

            impl<'a> Accepts<'a, OrText<$ty>> for $input {
                fn into_prop_value(self) -> PropValue<'a> {
                    PropValue::from(self)
                }
            }
        )*

        impl<'a> Accepts<'a, $ty> for Clear {
            fn into_prop_value(self) -> PropValue<'a> {
                PropValue::Null
            }
        }

        or_text_inputs!(; $ty);
    };
}

plain_type!(bool, Value::Bool(value) => *value, PropValue::Bool(value) => *value, [bool]);
plain_type!(
    i64,
    Value::Int(value) => *value,
    PropValue::Int(value) => *value,
    [i8, i16, i32, i64, isize, u8, u16, u32, u64, usize]
);
plain_type!(
    f64,
    Value::Number(value) => *value,
    PropValue::Number(value) => *value,
    [f32, f64, i8, i16, i32, u8, u16, u32]
);
plain_type!(Length, Value::Length(value) => *value, PropValue::Length(value) => *value, [Length]);
plain_type!(Color, Value::Color(value) => *value, PropValue::Color(value) => *value, [Color]);

impl PropType for Text {
    type Value = String;

    fn from_view(value: &Value<'_>) -> Option<String> {
        match value {
            Value::Text(text) => Some(text.as_ref().to_owned()),
            Value::Token(token) => Some((*token).to_owned()),
            _ => None,
        }
    }

    fn from_prop(value: &PropValue<'_>) -> Option<String> {
        match value {
            PropValue::Text(text) => Some(text.as_ref().to_owned()),
            PropValue::Token(token) => Some(token.as_str().to_owned()),
            _ => None,
        }
    }
}

macro_rules! text_inputs {
    ($target:ty) => {
        impl<'a> Accepts<'a, $target> for &'a str {
            fn into_prop_value(self) -> PropValue<'a> {
                PropValue::from(self)
            }
        }

        impl<'a> Accepts<'a, $target> for &'a String {
            fn into_prop_value(self) -> PropValue<'a> {
                PropValue::from(self)
            }
        }

        impl<'a> Accepts<'a, $target> for String {
            fn into_prop_value(self) -> PropValue<'a> {
                PropValue::from(self)
            }
        }

        impl<'a> Accepts<'a, $target> for Cow<'a, str> {
            fn into_prop_value(self) -> PropValue<'a> {
                PropValue::from(self)
            }
        }
    };
}

/// A boolean presence flag on read, with a text expression as its input.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub enum FormulaFlag {}

impl PropType for FormulaFlag {
    type Value = bool;
    fn from_view(value: &Value<'_>) -> Option<bool> {
        bool::from_view(value)
    }
    fn from_prop(value: &PropValue<'_>) -> Option<bool> {
        bool::from_prop(value)
    }
}

text_inputs!(FormulaFlag);
impl<'a> Accepts<'a, FormulaFlag> for Clear {
    fn into_prop_value(self) -> PropValue<'a> {
        PropValue::Null
    }
}

text_inputs!(Text);
text_inputs!(AnyScalar);

impl<'a> Accepts<'a, Text> for Clear {
    fn into_prop_value(self) -> PropValue<'a> {
        PropValue::Null
    }
}

/// The owned node-view value of an assignment, for the union key types.
fn prop_to_value(value: &PropValue<'_>) -> Option<Value<'static>> {
    Some(match value {
        PropValue::Null => return None,
        PropValue::Bool(value) => Value::Bool(*value),
        PropValue::Int(value) => Value::Int(*value),
        PropValue::Number(value) => Value::number(*value)?,
        PropValue::Text(text) => Value::Text(Cow::Owned(text.as_ref().to_owned())),
        PropValue::Token(token) => Value::Token(token.as_str()),
        PropValue::Length(value) => Value::Length(*value),
        PropValue::Color(value) => Value::Color(*value),
        PropValue::List(items) => Value::List(Cow::Owned(items.to_vec())),
        PropValue::Unsigned(_) | PropValue::WideInt(_) | PropValue::WideUnsigned(_) => {
            Value::Text(Cow::Owned(value.to_string()))
        },
    })
}

impl PropType for AnyScalar {
    type Value = Value<'static>;

    fn from_view(value: &Value<'_>) -> Option<Value<'static>> {
        Some(value.clone().into_owned())
    }

    fn from_prop(value: &PropValue<'_>) -> Option<Value<'static>> {
        prop_to_value(value)
    }
}

macro_rules! scalar_inputs {
    ($($input:ty),*) => {
        $(
            impl<'a> Accepts<'a, AnyScalar> for $input {
                fn into_prop_value(self) -> PropValue<'a> {
                    PropValue::from(self)
                }
            }
        )*
    };
}

scalar_inputs!(
    bool, i8, i16, i32, i64, isize, u8, u16, u32, u64, usize, f32, f64, Clear
);

impl PropType for AnyValue {
    type Value = Value<'static>;

    fn from_view(value: &Value<'_>) -> Option<Value<'static>> {
        Some(value.clone().into_owned())
    }

    fn from_prop(value: &PropValue<'_>) -> Option<Value<'static>> {
        prop_to_value(value)
    }
}

impl<'a, T: Into<PropValue<'a>>> Accepts<'a, AnyValue> for T {
    fn into_prop_value(self) -> PropValue<'a> {
        self.into()
    }
}

impl PropType for List {
    type Value = Vec<String>;

    fn from_view(value: &Value<'_>) -> Option<Vec<String>> {
        match value {
            Value::List(items) => Some(items.to_vec()),
            _ => None,
        }
    }

    fn from_prop(value: &PropValue<'_>) -> Option<Vec<String>> {
        match value {
            PropValue::List(items) => Some(items.to_vec()),
            _ => None,
        }
    }
}

impl<'a> Accepts<'a, List> for Vec<String> {
    fn into_prop_value(self) -> PropValue<'a> {
        PropValue::from(self)
    }
}

impl<'a> Accepts<'a, List> for Vec<&str> {
    fn into_prop_value(self) -> PropValue<'a> {
        PropValue::from(self)
    }
}

impl<'a> Accepts<'a, List> for &'a [String] {
    fn into_prop_value(self) -> PropValue<'a> {
        PropValue::from(self)
    }
}

impl<'a> Accepts<'a, List> for Clear {
    fn into_prop_value(self) -> PropValue<'a> {
        PropValue::Null
    }
}

/// The token of a view entry or assignment, read as `E`.
fn token_text<'v>(view: Option<&'v Value<'_>>, prop: Option<&'v PropValue<'_>>) -> Option<&'v str> {
    match (view, prop) {
        (Some(Value::Token(token)), _) => Some(token),
        (Some(Value::Text(text)), _) => Some(text),
        (_, Some(PropValue::Token(token))) => Some(token.as_str()),
        (_, Some(PropValue::Text(text))) => Some(text),
        _ => None,
    }
}

impl<E: TokenEnum> PropType for E {
    type Value = E;

    fn from_view(value: &Value<'_>) -> Option<E> {
        match value {
            Value::Bool(value) => E::from_bool(*value),
            _ => token_text(Some(value), None).and_then(E::from_wire),
        }
    }

    fn from_prop(value: &PropValue<'_>) -> Option<E> {
        token_text(None, Some(value)).and_then(E::from_wire)
    }
}

impl<'a, E: TokenEnum> Accepts<'a, E> for E {
    fn into_prop_value(self) -> PropValue<'a> {
        PropValue::Token(Token::new(self.as_str()))
    }
}

impl<'a, E: TokenEnum> Accepts<'a, E> for Clear {
    fn into_prop_value(self) -> PropValue<'a> {
        PropValue::Null
    }
}

impl<'a, E: TokenEnum> Accepts<'a, OrText<E>> for E {
    fn into_prop_value(self) -> PropValue<'a> {
        PropValue::Token(Token::new(self.as_str()))
    }
}

or_text_inputs!(E; E);

impl<'a, T> Accepts<'a, OrText<T>> for OrText<T>
where
    T: TokenEnum,
{
    fn into_prop_value(self) -> PropValue<'a> {
        match self {
            Self::Value(token) => PropValue::Token(Token::new(token.as_str())),
            Self::Text(text) => PropValue::from(text),
        }
    }
}

pub use kinds::*;

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn every_kind_round_trips_through_its_wire_spelling() {
        for &kind in ElementKind::ALL {
            assert_eq!(kind.as_str().parse::<ElementKind>().ok(), Some(kind));
            assert_eq!(ElementKind::from_wire_const(kind.as_str()), Some(kind));
        }
        let error = "paragrph".parse::<ElementKind>().unwrap_err();
        assert_eq!(error.code(), Code::InvalidArgument);
        assert_eq!(error.suggestion(), Some("did you mean 'paragraph'?"));
    }

    #[test]
    fn token_enums_round_trip_and_convert_to_tokens() {
        use tokens::Align;
        for &value in <Align as TokenEnum>::ALL {
            assert_eq!(value.as_str().parse::<Align>().ok(), Some(value));
        }
        assert_eq!(" CENTER ".parse::<Align>().ok(), Some(Align::Center));
        assert_eq!(
            PropValue::from(Align::Center),
            PropValue::Token(Token::new("center"))
        );
        assert_eq!(
            <Align as PropType>::from_view(&Value::Token("center")),
            Some(Align::Center)
        );
        assert!("middle-ish".parse::<Align>().is_err());
    }
}
