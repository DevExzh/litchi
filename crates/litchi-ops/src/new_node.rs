//! [`NewNode`]: the element created by `File::add`.

use std::borrow::Cow;
use std::fmt;
use std::ops::Deref;

use litchi_core::selector::{Path, limits};

use crate::error::{Code, Error, Result};
use crate::file::File;
use crate::placement::{IntoPlacement, Placement};
use crate::props::{Assign, IntoProps, Props};
use crate::vocab::ElementKind;

/// An element for `add`: its type, property assignments and optional
/// placement among the parent's children. A missing placement means the end.
/// The type is resolved through the format's alias table when the operation
/// is staged, just as a path step is; a format without the kind refuses it
/// with its typed error.
///
/// ```
/// use litchi_ops::{ElementKind, IntoNode, NewNode, Placement, keys};
///
/// let node = NewNode::new(ElementKind::Paragraph)
///     .prop(keys::TEXT, "Summary")
///     .at(Placement::Start)
///     .into_node()?;
/// assert_eq!(node.kind(), Some(ElementKind::Paragraph));
/// assert_eq!(node.props().len(), 1);
///
/// // The wire layer: a type name or alias as text.
/// let wire = NewNode::wire("p");
/// assert_eq!(wire.kind_name(), "p");
/// assert_eq!(wire.kind(), None);
/// # Ok::<(), litchi_ops::Error>(())
/// ```
#[derive(Clone)]
pub struct NewNode<'a> {
    source: Source<'a>,
    props: Props<'a>,
    placement: Option<Placement<'a>>,
}

// A type and a source path are mutually exclusive in an add command.
#[derive(Clone)]
enum Source<'a> {
    Kind(Cow<'a, str>),
    #[cfg(feature = "ods")]
    Sheet(&'a str),
    #[cfg(any(
        feature = "xls",
        feature = "pptx",
        feature = "doc",
        feature = "docx",
        feature = "odt",
        feature = "odp",
        feature = "rtf"
    ))]
    Copy(&'a str),
}

impl fmt::Debug for NewNode<'_> {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        // The type name and property values may be caller-authored content.
        // Keep the shape useful without copying them into logs.
        formatter
            .debug_struct("NewNode")
            .field("props", &self.props)
            .field("has_placement", &self.placement.is_some())
            .finish_non_exhaustive()
    }
}

impl<'a> NewNode<'a> {
    #[cfg(feature = "ods")]
    pub(crate) fn with_copy_source(mut self, source: Option<&'a str>) -> Self {
        if let Some(path) = source {
            self.source = Source::Sheet(path);
        }
        self
    }

    /// Copy an XLS sheet, an RTF body paragraph or table, a DOCX element, a DOC paragraph, table or row,
    /// an ODT row, an ODP paragraph or run, or a PPTX slide or drawing within a file.
    /// The source is resolved when the add is staged.
    #[cfg(any(
        feature = "xls",
        feature = "pptx",
        feature = "doc",
        feature = "docx",
        feature = "odt",
        feature = "odp",
        feature = "rtf"
    ))]
    #[must_use]
    pub fn copy_from(path: &'a str) -> Self {
        Self {
            source: Source::Copy(path),
            props: Props::new(),
            placement: None,
        }
    }

    #[cfg(any(
        feature = "ods",
        feature = "xls",
        feature = "pptx",
        feature = "doc",
        feature = "docx",
        feature = "odt",
        feature = "odp",
        feature = "rtf"
    ))]
    pub(crate) fn copy_source(&self) -> Option<&str> {
        match self.source {
            #[cfg(feature = "ods")]
            Source::Sheet(path) => Some(path),
            #[cfg(any(
                feature = "xls",
                feature = "pptx",
                feature = "doc",
                feature = "docx",
                feature = "odt",
                feature = "odp",
                feature = "rtf"
            ))]
            Source::Copy(path) => Some(path),
            Source::Kind(_) => None,
        }
    }

    /// An element of kind `kind`, with no assignments and end placement.
    #[must_use]
    pub fn new(kind: ElementKind) -> Self {
        Self {
            source: Source::Kind(Cow::Borrowed(kind.as_str())),
            props: Props::new(),
            placement: None,
        }
    }

    /// An element whose type is the wire text `kind`: an OfficeCLI type
    /// name or an alias (`p`, `tbl`), as the CLI and batch payloads give
    /// it. Checked by [`IntoNode::into_node`] and resolved per format.
    #[must_use]
    pub fn wire(kind: impl Into<Cow<'a, str>>) -> Self {
        Self {
            source: Source::Kind(kind.into()),
            props: Props::new(),
            placement: None,
        }
    }

    /// Adds one property assignment in insertion order: a typed key with a
    /// value of its type, or a wire (text) key with any value ([`Assign`]).
    #[must_use]
    pub fn prop<T>(mut self, key: impl Assign<'a, T>, value: T) -> Self {
        self.props.push(key, value);
        self
    }

    /// Adds all assignments from an [`IntoProps`] input.
    ///
    /// # Errors
    ///
    /// Returns the input conversion error before the node is used.
    pub fn with_props(mut self, props: impl IntoProps<'a>) -> Result<Self> {
        self.props.extend(props.into_props()?);
        Ok(self)
    }

    /// Places the element at the requested sibling or parent location.
    #[must_use]
    pub fn at(mut self, placement: Placement<'a>) -> Self {
        self.placement = Some(placement);
        self
    }

    /// The element kind, when the type is a kind's canonical spelling
    /// (always for [`NewNode::new`]; `None` for an alias such as `p`).
    #[must_use]
    pub fn kind(&self) -> Option<ElementKind> {
        ElementKind::from_wire(self.kind_name())
    }

    /// The element type as supplied: the kind's wire spelling or the alias
    /// the caller wrote.
    #[must_use]
    pub fn kind_name(&self) -> &str {
        match &self.source {
            Source::Kind(kind) => kind,
            #[cfg(feature = "ods")]
            Source::Sheet(_) => "sheet",
            #[cfg(any(
                feature = "xls",
                feature = "pptx",
                feature = "doc",
                feature = "docx",
                feature = "odt",
                feature = "odp",
                feature = "rtf"
            ))]
            Source::Copy(_) => "copy",
        }
    }

    /// The ordered property assignments.
    #[must_use]
    pub fn props(&self) -> &Props<'a> {
        &self.props
    }

    /// The requested placement, or `None` for the parent's end.
    #[must_use]
    pub fn placement(&self) -> Option<&Placement<'a>> {
        self.placement.as_ref()
    }
}

/// A value accepted by `File::add` as the element to create.
///
/// The trait keeps borrowed type names and property values borrowed. It also
/// checks a node's optional placement before the leaf handler sees it.
///
/// ```
/// use litchi_ops::{ElementKind, IntoNode, NewNode, Props, keys, props};
///
/// let bare = ElementKind::Run.into_node()?;
/// let with_props = (ElementKind::Paragraph, props! { keys::BOLD => true }).into_node()?;
/// // The wire layer: type names as text.
/// let wire = NewNode::wire("p").with_props(Props::from_wire([("bold", true)]))?;
/// assert_eq!(wire.kind_name(), "p");
/// assert!(bare.props().is_empty());
/// assert_eq!(with_props.props().len(), 1);
/// let reusable = NewNode::new(ElementKind::Table);
/// let _ = (&reusable).into_node()?;
/// # Ok::<(), litchi_ops::Error>(())
/// ```
///
/// A type name as text is the wire layer: it goes through
/// [`NewNode::wire`], never straight into `add`.
///
/// ```compile_fail
/// # fn add(file: &litchi_ops::File) {
/// let _ = file.add("/body", "paragrph");
/// # }
/// ```
pub trait IntoNode<'a> {
    /// Converts this input into a checked node description.
    ///
    /// # Errors
    ///
    /// [`Code::MissingArgument`] for an empty type name,
    /// [`Code::InvalidArgument`] for a control character or an oversized type
    /// name, and the conversion errors from [`IntoProps`].
    fn into_node(self) -> Result<NewNode<'a>>;
}

fn checked(node: NewNode<'_>) -> Result<NewNode<'_>> {
    if node.kind_name().trim().is_empty() {
        return Err(
            Error::new(Code::MissingArgument, "the element to add has no type")
                .with_suggestion("name its type, e.g. paragraph, table, slide or sheet"),
        );
    }
    if node.kind_name().len() > limits::MAX_INPUT_BYTES {
        return Err(Error::new(
            Code::InvalidArgument,
            "the element type exceeds the input byte limit",
        ));
    }
    if node.kind_name().chars().any(char::is_control) {
        return Err(Error::new(
            Code::InvalidArgument,
            "the element type contains a control character",
        ));
    }
    if let Some(placement) = node.placement.clone() {
        placement.into_placement()?;
    }
    Ok(node)
}

impl<'a> IntoNode<'a> for NewNode<'a> {
    fn into_node(self) -> Result<NewNode<'a>> {
        checked(self)
    }
}

impl<'a> IntoNode<'a> for &NewNode<'a> {
    fn into_node(self) -> Result<NewNode<'a>> {
        checked(self.clone())
    }
}

impl<'a> IntoNode<'a> for ElementKind {
    fn into_node(self) -> Result<NewNode<'a>> {
        checked(NewNode::new(self))
    }
}

impl<'a, P: IntoProps<'a>> IntoNode<'a> for (ElementKind, P) {
    fn into_node(self) -> Result<NewNode<'a>> {
        let (kind, props) = self;
        checked(NewNode::new(kind).with_props(props)?)
    }
}

/// The result of `File::add`: the new file snapshot and the created node's
/// canonical path. It dereferences to the new [`File`] for read chaining.
///
/// ```
/// use litchi_ops::{Added, File};
///
/// fn take_snapshot(added: Added) -> File {
///     added.into_file()
/// }
///
/// fn borrow_snapshot(added: &Added) -> &File {
///     added
/// }
/// # let _ = (take_snapshot, borrow_snapshot);
/// ```
#[derive(Clone)]
#[non_exhaustive]
pub struct Added {
    /// The new file snapshot.
    pub file: File,
    /// The created node's canonical path.
    pub path: Path<'static>,
}

impl fmt::Debug for Added {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        formatter
            .debug_struct("Added")
            .field("file", &self.file)
            .field("path_steps", &self.path.steps().len())
            .finish_non_exhaustive()
    }
}

impl Added {
    /// Returns the new file snapshot and drops the path.
    #[must_use]
    pub fn into_file(self) -> File {
        self.file
    }
}

impl Deref for Added {
    type Target = File;

    fn deref(&self) -> &Self::Target {
        &self.file
    }
}

#[cfg(test)]
mod tests {
    use super::{IntoNode, NewNode};
    use crate::Code;
    use crate::path::PathArg;
    use crate::placement::Placement;
    use crate::props::PropValue;

    #[test]
    fn node_inputs_keep_order_and_support_owned_and_borrowed_forms() {
        let node = NewNode::wire("paragraph")
            .prop(crate::Key::wire("text"), "Hi")
            .with_props(crate::Props::from_wire([("bold", true)]))
            .expect("properties");
        assert_eq!(node.kind_name(), "paragraph");
        assert_eq!(node.props().len(), 2);
        assert_eq!(
            node.props().get(crate::Key::wire("text")),
            Some(&PropValue::from("Hi"))
        );
        assert_eq!(
            NewNode::wire("table")
                .into_node()
                .expect("type")
                .kind_name(),
            "table"
        );
        let owned = String::from("slide");
        assert_eq!(
            NewNode::wire(owned)
                .into_node()
                .expect("owned type")
                .kind_name(),
            "slide"
        );
        let borrowed = String::from("sheet");
        assert_eq!(
            NewNode::wire(borrowed.as_str())
                .into_node()
                .expect("borrowed type")
                .kind_name(),
            "sheet"
        );
        assert_eq!(
            crate::ElementKind::Table.into_node().expect("typed").kind(),
            Some(crate::ElementKind::Table)
        );
    }

    #[test]
    fn node_inputs_refuse_empty_control_and_oversized_types() {
        for kind in ["", "  ", "bad\nname"] {
            assert_eq!(
                NewNode::wire(kind)
                    .into_node()
                    .expect_err("invalid type")
                    .code(),
                if kind.trim().is_empty() {
                    Code::MissingArgument
                } else {
                    Code::InvalidArgument
                }
            );
        }
        let oversized = "x".repeat(litchi_core::selector::limits::MAX_INPUT_BYTES + 1);
        assert_eq!(
            NewNode::wire(oversized)
                .into_node()
                .expect_err("oversized type")
                .code(),
            Code::InvalidArgument
        );
    }

    #[test]
    fn node_debug_redacts_type_and_property_content() {
        let node = NewNode::wire("PRIVATE_KIND").prop(crate::Key::wire("text"), "PRIVATE_TEXT");
        let debug = format!("{node:?}");
        assert!(!debug.contains("PRIVATE_KIND"));
        assert!(!debug.contains("PRIVATE_TEXT"));
    }

    #[test]
    fn node_placement_is_validated_during_node_admission() {
        let path = PathArg::parse("/body/p[@text!=PRIVATE]").expect("path");
        let error = NewNode::wire("paragraph")
            .at(Placement::Before(path))
            .into_node()
            .expect_err("content placement");
        assert_eq!(error.code(), Code::InvalidPath);
    }
}
