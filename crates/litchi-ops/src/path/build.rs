//! [`PathBuilder`]: typed construction of a [`Path`] from element kinds,
//! positions and identities, without path text.

use std::borrow::Cow;
use std::fmt;

use litchi_core::selector::{
    CellRange, CellRef, CompareOp, Condition, Expr, Key, Path, Position, Predicate, Step, Value,
};

use super::arg::{IntoPath, PathArg};
use crate::props::Key as PropName;
use crate::target::{IntoTarget, TargetArg};
use crate::vocab::ElementKind;
use crate::{Code, Error, Result};

/// A path built from typed steps; it converts into a [`Path`] (and is
/// accepted wherever a path or target is: [`IntoPath`], [`IntoTarget`]).
///
/// Each step names an [`ElementKind`] by its wire spelling, which every
/// format's alias table resolves; a kind the format lacks is refused when
/// the path resolves, with the format's typed error. Positions are 1-based,
/// as in path text; position 0 is refused by [`PathBuilder::build`].
///
/// ```
/// use litchi_ops::ElementKind;
/// use litchi_ops::path::PathBuilder;
///
/// let path = PathBuilder::root()
///     .child(ElementKind::Body)
///     .nth(ElementKind::Paragraph, 2)
///     .nth(ElementKind::Run, 1)
///     .build()?;
/// assert_eq!(path.to_string(), "/body/paragraph[2]/run[1]");
///
/// let last = PathBuilder::root().child(ElementKind::Body).last(ElementKind::Table);
/// assert_eq!(last.build()?.to_string(), "/body/table[last()]");
///
/// let b7 = litchi_ops::path::CellRef::parse("B7").unwrap();
/// let cell = PathBuilder::root().sheet("Q4 Data").cell(b7);
/// assert_eq!(cell.build()?.to_string(), "/Q4 Data/B7");
/// # Ok::<(), litchi_ops::Error>(())
/// ```
#[derive(Clone, Default, PartialEq, Eq)]
pub struct PathBuilder {
    steps: Vec<Step<'static>>,
    invalid: Option<&'static str>,
}

impl fmt::Debug for PathBuilder {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        // Steps can hold document-authored names; keep them out of logs.
        formatter
            .debug_struct("PathBuilder")
            .field("steps", &self.steps.len())
            .finish_non_exhaustive()
    }
}

impl PathBuilder {
    /// The document root, `/`.
    #[must_use]
    pub fn root() -> Self {
        Self::default()
    }

    fn step(mut self, step: Step<'static>) -> Self {
        self.steps.push(step);
        self
    }

    /// A child step without a predicate: a singleton (`/body`, `/styles`)
    /// or every child of the kind, as the format resolves a bare step.
    #[must_use]
    pub fn child(self, kind: ElementKind) -> Self {
        self.step(Step::new(kind.as_str()))
    }

    /// The `n`th child of kind `kind`, counting from 1.
    #[must_use]
    pub fn nth(mut self, kind: ElementKind, n: usize) -> Self {
        let Some(index) = n.checked_sub(1) else {
            self.invalid = Some("a path position counts from 1");
            return self;
        };
        self.step(Step::new(kind.as_str()).with(Predicate::Index(Position::new(index))))
    }

    /// The last child of kind `kind` (`[last()]`).
    #[must_use]
    pub fn last(self, kind: ElementKind) -> Self {
        self.step(Step::new(kind.as_str()).with(Predicate::Last))
    }

    /// The child of kind `kind` whose identity `key` equals `value`
    /// (`p[@paraId=1A2B3C4D]`, `shape[@id=5]`). `key` is a typed key or a
    /// wire name.
    #[must_use]
    pub fn identity<'k>(
        self,
        kind: ElementKind,
        key: impl Into<PropName<'k>>,
        value: impl fmt::Display,
    ) -> Self {
        let key = key.into();
        self.step(
            Step::new(kind.as_str()).with(Predicate::Filter(Expr::Condition(Condition::Compare {
                key: Key::attribute(key.as_str().to_owned()),
                op: CompareOp::Eq,
                value: Value::text(value.to_string()),
            }))),
        )
    }

    /// A worksheet (or other named part) step, by name: `/Sheet1`.
    #[must_use]
    pub fn sheet(self, name: impl Into<String>) -> Self {
        self.step(Step::new(Cow::Owned(name.into())))
    }

    /// A cell step: `/Sheet1/B7`.
    #[must_use]
    pub fn cell(self, cell: CellRef) -> Self {
        self.step(Step::new(a1(cell)))
    }

    /// A range step: `/Sheet1/A1:C5`.
    #[must_use]
    pub fn range(self, range: CellRange) -> Self {
        self.step(Step::new(format!(
            "{}:{}",
            a1(range.start()),
            a1(range.end())
        )))
    }

    /// The path.
    ///
    /// # Errors
    ///
    /// [`Code::InvalidPath`] for a position 0, and the step-limit error of
    /// a path that is too deep.
    pub fn build(self) -> Result<Path<'static>> {
        if let Some(message) = self.invalid {
            return Err(Error::new(Code::InvalidPath, message));
        }
        let mut path = Path::root();
        for step in self.steps {
            path.push(step)
                .map_err(|_| Error::new(Code::MaxDepthExceeded, "the path has too many steps"))?;
        }
        Ok(path)
    }
}

impl<'p> IntoPath<'p> for PathBuilder {
    fn into_path(self) -> Result<PathArg<'p>> {
        self.build()?.into_path()
    }
}

impl<'p> IntoPath<'p> for &PathBuilder {
    fn into_path(self) -> Result<PathArg<'p>> {
        self.clone().into_path()
    }
}

impl<'p> IntoTarget<'p> for PathBuilder {
    fn into_target(self) -> Result<TargetArg<'p>> {
        self.build()?.into_target()
    }
}

impl<'p> IntoTarget<'p> for &PathBuilder {
    fn into_target(self) -> Result<TargetArg<'p>> {
        self.clone().into_target()
    }
}

/// The `A1` spelling of a cell.
fn a1(cell: CellRef) -> String {
    let mut letters = Vec::new();
    let mut column = cell.column() + 1;
    while column > 0 {
        let digit = (column - 1) % 26;
        letters.push(char::from(b'A' + u8::try_from(digit).unwrap_or(0)));
        column = (column - 1) / 26;
    }
    letters.reverse();
    let mut text: String = letters.into_iter().collect();
    text.push_str(&(cell.row() + 1).to_string());
    text
}
