//! [`Selector`]: typed construction of a [`Query`] from an element kind and
//! property predicates, without selector text.

use std::fmt;

use litchi_core::selector::{
    CompareOp, Complex, Compound, Condition, Element, Expr, Key, Predicate, Query, Value,
};

use super::arg::{IntoQuery, QueryArg};
use crate::Result;
use crate::props::PropValue;
use crate::vocab::{Accepts, ElementKind, PropKey};

/// A selector built from typed parts: an element kind and predicates on its
/// properties, each predicate's value checked against its key's type. It
/// converts into a [`Query`] and is accepted by `query` ([`IntoQuery`]).
///
/// ```
/// use litchi_ops::path::CompareOp;
/// use litchi_ops::query::Selector;
/// use litchi_ops::vocab::{ElementKind, keys};
///
/// let headings = Selector::of(ElementKind::Paragraph)
///     .compare(keys::STYLE, CompareOp::Eq, "Heading1")
///     .has(keys::TEXT);
/// assert_eq!(headings.build().to_string(), "paragraph[style=Heading1][text]");
///
/// let bold = Selector::of(ElementKind::Run).eq(keys::BOLD, true);
/// let either = bold.or(Selector::of(ElementKind::Hyperlink));
/// assert_eq!(either.build().to_string(), "run[bold=true], hyperlink");
/// ```
#[derive(Clone, PartialEq, Eq)]
pub struct Selector {
    alternatives: Vec<Compound<'static>>,
}

impl fmt::Debug for Selector {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        // Predicate values can be document-authored; keep them out of logs.
        formatter
            .debug_struct("Selector")
            .field("alternatives", &self.alternatives.len())
            .finish_non_exhaustive()
    }
}

impl Selector {
    /// Every element of kind `kind`.
    #[must_use]
    pub fn of(kind: ElementKind) -> Self {
        Self {
            alternatives: vec![Compound::new(Element::Named(kind.as_str().into()))],
        }
    }

    fn with(mut self, predicate: Predicate<'static>) -> Self {
        if let Some(last) = self.alternatives.pop() {
            self.alternatives.push(last.with(predicate));
        }
        self
    }

    /// Elements whose property `key` compares to `value` with `op`; the
    /// value must be one the key's type accepts.
    #[must_use]
    pub fn compare<'a, V: ?Sized, T: Accepts<'a, V>>(
        self,
        key: PropKey<V>,
        op: CompareOp,
        value: T,
    ) -> Self {
        let value: PropValue<'a> = value.into_prop_value();
        self.with(Predicate::Filter(Expr::Condition(Condition::Compare {
            key: Key::new(key.name()),
            op,
            value: Value::text(value.to_string()),
        })))
    }

    /// Elements whose property `key` equals `value`.
    #[must_use]
    pub fn eq<'a, V: ?Sized, T: Accepts<'a, V>>(self, key: PropKey<V>, value: T) -> Self {
        self.compare(key, CompareOp::Eq, value)
    }

    /// Elements that hold property `key`.
    #[must_use]
    pub fn has<V: ?Sized>(self, key: PropKey<V>) -> Self {
        self.with(Predicate::Filter(Expr::Condition(Condition::Exists(
            Key::new(key.name()),
        ))))
    }

    /// Elements this selector or `other` matches (`a, b`). Predicates added
    /// afterwards apply to the last alternative.
    #[must_use]
    pub fn or(mut self, other: Self) -> Self {
        self.alternatives.extend(other.alternatives);
        self
    }

    /// The query.
    #[must_use]
    pub fn build(self) -> Query<'static> {
        Query::new(self.alternatives.into_iter().map(Complex::new))
    }
}

impl<'q> IntoQuery<'q> for Selector {
    fn into_query(self) -> Result<QueryArg<'q>> {
        self.build().into_query()
    }
}

impl<'q> IntoQuery<'q> for &Selector {
    fn into_query(self) -> Result<QueryArg<'q>> {
        self.clone().build().into_query()
    }
}
