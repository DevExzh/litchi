//! Strict command admission over the shared immutable coordinator.

use super::Command as BatchCommand;
use super::{BatchItem, BatchMode, Options, Unsupported};
use crate::path::Path;
use crate::path::PathArg;
use crate::target::TargetArg;
use crate::transaction::{
    Commit, Diagnostics, Edit, EditOptions, Error as TransactionError, LimitKind, Patch,
};
use crate::{Code, Error, File, NewNode, Placement, Props, Result};
use litchi_core::Position;
use std::fmt;

/// The result of one successful command.
#[derive(Clone)]
#[non_exhaustive]
pub struct Applied {
    /// Canonical path created by `add`; absent for other integrated commands.
    /// Subsequent structural operations can change positional paths.
    pub path: Option<Box<Path<'static>>>,
    /// Whether this item changed its input logical document.
    pub changed: bool,
    /// The properties this item skipped under [`Unsupported::Warn`], in the
    /// order they were refused: each is the `unsupported_property` error
    /// that refused it, naming the property and, where one exists, a
    /// suggestion. Empty (and unallocated) under [`Unsupported::Refuse`];
    /// boxed so a result stays four words.
    pub warnings: Box<[Error]>,
    /// A `find=` set's match count plus one; zero for any other command.
    /// Packed beside `changed` so a result stays four words.
    found: u32,
}
impl Applied {
    /// The number of matches of a `set` whose properties name `find`;
    /// `None` for every other command. Zero matches are an exact no-op.
    ///
    /// ```
    /// # #[cfg(feature = "xlsx")]
    /// # {
    /// use litchi_core::FileFormat;
    /// use litchi_ops::{BatchItem, Props, create};
    ///
    /// let file = create(FileFormat::Xlsx)?;
    /// let file = file.set("/Sheet1/A1", litchi_ops::props! { litchi_ops::keys::cell::VALUE => "draft one, draft two" })?;
    /// let mut item = BatchItem::new("set");
    /// item.path = Some("/Sheet1".into());
    /// item.props = Some(Props::from_wire([("find", "draft"), ("replace", "final")]));
    /// let commit = file.apply(&item)?;
    /// assert_eq!(commit.value().matched(), Some(2));
    /// # }
    /// # Ok::<(), litchi_ops::Error>(())
    /// ```
    #[must_use]
    pub const fn matched(&self) -> Option<usize> {
        match self.found {
            0 => None,
            found => Some((found - 1) as usize),
        }
    }

    fn with_matched(mut self, matched: Option<usize>) -> Self {
        self.found = matched.map_or(0, |matched| {
            u32::try_from(matched).map_or(u32::MAX, |matched| matched.saturating_add(1))
        });
        self
    }
}
impl fmt::Debug for Applied {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        f.debug_struct("Applied")
            .field("has_path", &self.path.is_some())
            .field("changed", &self.changed)
            .field("warnings", &self.warnings.len())
            .field("matched", &self.matched())
            .finish()
    }
}

/// One input item's outcome, in original order, including metadata items.
#[derive(Debug, Clone)]
#[non_exhaustive]
pub enum ItemResult {
    /// The item succeeded, possibly as a no-op.
    Applied(Applied),
    /// The item was discarded. Its error carries the original input index.
    Failed(Error),
}

/// An immutable batch result. Publication remains an explicit save operation.
///
/// The accessors are those of [`Commit`](crate::transaction::Commit), with
/// the per-item [`Self::value`] as the commit's value.
pub struct BatchCommit {
    file: File,
    patch: Patch,
    diagnostics: Diagnostics,
    results: Vec<ItemResult>,
}
impl BatchCommit {
    /// The final file; the caller's input remains unchanged.
    #[must_use]
    pub const fn file(&self) -> &File {
        &self.file
    }
    /// Take the final file, dropping the patch and the results.
    #[must_use]
    pub fn into_file(self) -> File {
        self.file
    }
    /// Process-local reversible history; same-format equal-content reopened
    /// inputs are admitted by the patch's bounded content proof.
    #[must_use]
    pub const fn patch(&self) -> &Patch {
        &self.patch
    }
    /// Aggregate facts for successful mutations; metadata is not a mutation.
    #[must_use]
    pub const fn diagnostics(&self) -> &Diagnostics {
        &self.diagnostics
    }
    /// One outcome per input item, with no renumbering after failures or meta.
    #[must_use]
    pub fn value(&self) -> &[ItemResult] {
        &self.results
    }
    /// Take the per-item outcomes, dropping the file and the patch.
    #[must_use]
    pub fn into_value(self) -> Vec<ItemResult> {
        self.results
    }
    /// Take the file, the patch and the per-item outcomes; the diagnostics
    /// are `Copy` and stay readable through [`Self::diagnostics`].
    #[must_use]
    pub fn into_parts(self) -> (File, Patch, Vec<ItemResult>) {
        (self.file, self.patch, self.results)
    }
}
impl fmt::Debug for BatchCommit {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        f.debug_struct("BatchCommit")
            .field("items", &self.results.len())
            .field("diagnostics", &self.diagnostics)
            .finish_non_exhaustive()
    }
}

impl File {
    /// Execute one command, preserving its patch, diagnostics and item result.
    ///
    /// Uses the same strict admission as [`Self::batch`]. Commands include
    /// `set`, `add`, `remove`, `move`, `swap` and v2 `meta`; supported targets
    /// and properties are reported by [`Self::capabilities`].
    ///
    /// # Errors
    /// Returns the command's error with item index zero. The input is unchanged.
    pub fn apply<'i>(&self, item: impl Into<BatchItem<'i>>) -> Result<Commit<Applied>> {
        self.apply_with(item, &Options::new())
    }

    /// [`Self::apply`] with command-channel options: the unsupported-property
    /// policy and the semantic limits. The batch mode does not apply to a
    /// single command.
    ///
    /// Under [`Unsupported::Warn`], a `set` or `add` whose target refuses a
    /// property with `unsupported_property` is retried without it, until the
    /// command succeeds or fails for another reason; the skipped properties
    /// are reported in [`Applied::warnings`]. The remaining properties apply
    /// atomically: every attempt runs in an isolated candidate, so a failed
    /// attempt leaves nothing behind. A `set` whose every property is
    /// skipped succeeds as a no-op.
    ///
    /// ```
    /// # #[cfg(feature = "xlsx")]
    /// # {
    /// use litchi_core::FileFormat;
    /// use litchi_ops::batch::{Options, Unsupported};
    /// use litchi_ops::{BatchItem, Code, Props, create};
    ///
    /// let file = create(FileFormat::Xlsx)?;
    /// let mut item = BatchItem::new("set");
    /// item.path = Some("/Sheet1/A1".into());
    /// item.props = Some(Props::new().with(litchi_ops::keys::cell::VALUE, "Total").with(litchi_ops::Key::wire("sparkle"), true));
    /// // The library default refuses the whole command.
    /// assert_eq!(file.apply(&item).unwrap_err().code(), Code::UnsupportedProperty);
    /// // OfficeCLI's behaviour applies the value and reports the rest.
    /// let commit = file.apply_with(&item, &Options::new().unsupported(Unsupported::Warn))?;
    /// assert!(commit.diagnostics().changed());
    /// assert_eq!(commit.value().warnings.len(), 1);
    /// assert_eq!(commit.value().warnings[0].property_wire(), Some("sparkle"));
    /// # }
    /// # Ok::<(), litchi_ops::Error>(())
    /// ```
    ///
    /// When the command still fails after skipping, the error is the
    /// failure of the command without the skipped properties, and
    /// [`Error::warnings`] lists them, so a failure the skipping caused (an
    /// `add` that lost every key naming its data reports
    /// `missing_property`) is never reported as if the caller had omitted
    /// the data.
    ///
    /// # Errors
    /// As [`Self::apply`]; under [`Unsupported::Warn`] only for failures
    /// other than an unsupported property, with the properties skipped
    /// before the failure in [`Error::warnings`].
    pub fn apply_with<'i>(
        &self,
        item: impl Into<BatchItem<'i>>,
        options: &Options,
    ) -> Result<Commit<Applied>> {
        let unsupported = options.unsupported;
        self.edit_group(options.edit, false, |edit| {
            let item = item.into();
            apply_item(
                self.format(),
                edit,
                Verb::for_file(self, &item),
                &item,
                unsupported,
                0,
            )
            .map_err(|error| error.with_item(0))
        })
    }

    /// Execute ordered command payloads with atomic or explicit best-effort
    /// behavior. Every item resolves against earlier successful results.
    ///
    /// Atomic DOCX batches group consecutive direct-path paragraph/run
    /// formatting sets in one native commit. Text, selectors, metadata and
    /// structural commands close the group. XLSX batches group distinct direct
    /// cell payload assignments; repeated cells, fonts and selectors close the
    /// group. XLSB batches group distinct direct cell payload assignments and
    /// removals; ranges, queries, and repeated cells close the group. PPTX
    /// batches group distinct direct shape text/geometry sets; repeated shapes
    /// and selectors close the group. Best effort isolates every item.
    ///
    /// DOCX command run text sets update the first direct text node literally,
    /// retaining later text and control elements. Cached-result edits mark
    /// the owning same-paragraph complex field dirty without evaluating it.
    /// Paragraph text sets and run
    /// additions normalize CRLF/CR and map LF/vertical tab to inline breaks.
    /// Paragraph additions normalize CRLF/CR, split LF into paragraphs, and
    /// map vertical tab to inline breaks, returning the first created path.
    /// Native [`Self::set`] keeps its native text semantics. Remaining command
    /// policy gaps are reported by [`Self::capabilities`].
    ///
    /// Uses default [`EditOptions`]. The operation count also bounds all
    /// input items, including metadata and failures. Results never trust an
    /// iterator's size hint. The input handle is unchanged on every path.
    ///
    /// ```
    /// # #[cfg(feature = "docx")]
    /// # {
    /// use litchi_core::FileFormat;
    /// use litchi_ops::{BatchMode, batch, create};
    /// let file = create(FileFormat::Docx)?;
    /// let items = batch::from_bytes(br#"[
    ///   {"command":"add","parent":"/body","type":"paragraph","props":{"text":"Hello"}},
    ///   {"command":"set","path":"/body/p[1]/r[1]","props":{"bold":true}}
    /// ]"#, &batch::SourceLimits::default())?;
    /// let commit = file.batch(items, BatchMode::Atomic)?;
    /// assert_eq!(commit.value().len(), 2);
    /// assert!(commit.diagnostics().changed());
    /// # }
    /// # Ok::<(), litchi_ops::Error>(())
    /// ```
    ///
    /// # Errors
    /// Atomic mode returns the first failed item. Best effort records ordinary
    /// item failures and continues. Protection, source freshness, unsupported
    /// dump semantics, resource-limit and allocation failures abort
    /// the complete batch in either mode.
    pub fn batch<'i, I>(&self, items: I, mode: BatchMode) -> Result<BatchCommit>
    where
        I: IntoIterator,
        I::Item: Into<BatchItem<'i>>,
    {
        self.batch_with_options(items, mode, EditOptions::default())
    }

    /// [`Self::batch`] with explicit operation, retained-snapshot and XLSX
    /// target-expansion/staging bounds.
    ///
    /// A `meta` item must declare `dumpVersion: 2`. A batch without a `meta`
    /// item also selects current semantics. Other versions refuse the complete batch
    /// rather than allowing earlier text to be interpreted under the wrong
    /// convention. Declarations can occur anywhere and retain their item index.
    ///
    /// # Errors
    /// As [`Self::batch`]. Exceeding the total item bound discards all candidates
    /// even in best-effort mode, so an unbounded failing iterator cannot escape
    /// the resource bound. At most one excess item is requested to detect it.
    pub fn batch_with_options<'i, I>(
        &self,
        items: I,
        mode: BatchMode,
        options: EditOptions,
    ) -> Result<BatchCommit>
    where
        I: IntoIterator,
        I::Item: Into<BatchItem<'i>>,
    {
        self.batch_with(items, &Options::new().mode(mode).edit_options(options))
    }

    /// [`Self::batch`] with command-channel options: the batch mode, the
    /// unsupported-property policy and the semantic limits.
    ///
    /// Under [`Unsupported::Warn`] every `set` and `add` item behaves as in
    /// [`Self::apply_with`]: refused properties are skipped and reported in
    /// the item's [`Applied::warnings`] (each carrying the item index), and
    /// the rest of the item applies. Atomic `set` items still join the same
    /// native runs as under [`Unsupported::Refuse`]: a run admits every
    /// property of an item before staging it, so an item whose target refuses
    /// a property never joins a run; it closes the run and is retried
    /// without the refused properties on its own.
    ///
    /// ```
    /// # #[cfg(feature = "xlsx")]
    /// # {
    /// use litchi_core::FileFormat;
    /// use litchi_ops::batch::{self, Options, Unsupported};
    /// use litchi_ops::{ItemResult, create};
    ///
    /// let file = create(FileFormat::Xlsx)?;
    /// let items = batch::from_bytes(br#"[
    ///   {"command":"set","path":"/Sheet1/A1","props":{"value":"Q1","sparkle":"yes"}},
    ///   {"command":"set","path":"/Sheet1/A2","props":{"value":"Q2"}}
    /// ]"#, &batch::SourceLimits::default())?;
    /// let options = Options::new().unsupported(Unsupported::Warn);
    /// let commit = file.batch_with(&items, &options)?;
    /// let ItemResult::Applied(first) = &commit.value()[0] else { unreachable!() };
    /// assert_eq!(first.warnings[0].item(), Some(0));
    /// # }
    /// # Ok::<(), litchi_ops::Error>(())
    /// ```
    ///
    /// # Errors
    /// As [`Self::batch_with_options`].
    pub fn batch_with<'i, I>(&self, items: I, options: &Options) -> Result<BatchCommit>
    where
        I: IntoIterator,
        I::Item: Into<BatchItem<'i>>,
    {
        let Options {
            mode,
            unsupported,
            edit: edit_options,
        } = *options;
        let limits = edit_options.semantic_limits_value();
        let coalesce = mode == BatchMode::Atomic;
        self.preflight_batch()?;
        let commit = self.edit_group(edit_options, coalesce, |edit| {
            let mut results = Vec::new();
            for (index, item) in items.into_iter().enumerate() {
                if index >= limits.max_operations() {
                    // Resolve an earlier deferred native failure before
                    // attributing a later wire-item limit failure.
                    edit.flush_pending()?;
                    return Err(Error::from(TransactionError::Limit {
                        kind: LimitKind::Operations,
                        observed: index.checked_add(1).unwrap_or(usize::MAX),
                        maximum: limits.max_operations(),
                    })
                    .with_item(index));
                }
                results.try_reserve(1).map_err(|source| {
                    Error::from(TransactionError::Allocation { source }).with_item(index)
                })?;
                let item = item.into();
                let verb = Verb::for_file(self, &item);
                if index != 0 && verb == Verb::Meta && item.doc_fonts.is_some() {
                    edit.flush_pending()?;
                    return Err(invalid("DOC font records must be in the first batch item")
                        .with_item(index));
                }
                if coalesce && verb == Verb::Add && edit.supports_coalesced_add() {
                    let command = match admit(verb, &item) {
                        Ok(command) => command,
                        Err(error) => {
                            edit.flush_pending()?;
                            return Err(error.with_item(index));
                        },
                    };
                    let BatchOp::Add { parent, node } = command else {
                        unreachable!("add admission returned a different command")
                    };
                    let staged = edit.coalesce_add(parent, node, index);
                    match staged {
                        Ok(Some(path)) => {
                            results.push(ItemResult::Applied(Applied {
                                path: Some(Box::new(path)),
                                changed: true,
                                warnings: Box::default(),
                                found: 0,
                            }));
                            continue;
                        },
                        Ok(None) => {},
                        Err(error) if error.item().is_some() => return Err(error),
                        Err(error) => return Err(error.with_item(index)),
                    }
                }
                // An atomic batch first offers a `set` or a `remove` to the
                // pending native run; an item the run declines falls through
                // to its own isolated dispatch.
                let joined = match verb {
                    #[cfg(feature = "docx")]
                    Verb::Move if coalesce && matches!(self, File::Docx(_)) => {
                        let command = match admit(verb, &item) {
                            Ok(command) => command,
                            Err(error) => {
                                edit.flush_pending()?;
                                return Err(error.with_item(index));
                            },
                        };
                        let BatchOp::Move { path, to } = command else {
                            unreachable!("move admission returned a different command")
                        };
                        edit.reorder_docx(&path, Some(&to), index)
                            .map_err(|error| {
                                if error.item().is_some() {
                                    error
                                } else {
                                    error.with_item(index)
                                }
                            })?
                    },
                    Verb::Set if coalesce => {
                        let (path, props) = match set_fields(&item) {
                            Ok(fields) => fields,
                            Err(error) => {
                                // A previous deferred native failure precedes a
                                // malformed following command in wire order.
                                edit.flush_pending()?;
                                return Err(error.with_item(index));
                            },
                        };
                        match edit.coalesce_set(path, props, index) {
                            Ok(joined) => joined,
                            // A closing prior run already carries its originating
                            // wire index. Do not reattribute it to the next item.
                            Err(error) if error.item().is_some() => return Err(error),
                            // Runs admit every property before staging, so a
                            // refusal is this item's own and nothing of it was
                            // staged: retry it alone, skipping what is refused.
                            Err(error)
                                if unsupported == Unsupported::Warn
                                    && (error.code() == Code::UnsupportedProperty
                                        || style_warning(&item, self.format(), &error)
                                            .is_some()) =>
                            {
                                None
                            },
                            Err(error) => return Err(error.with_item(index)),
                        }
                    },
                    Verb::Remove if coalesce => {
                        let path = match remove_fields(&item) {
                            Ok(path) => path,
                            Err(error) => {
                                // A previous deferred native failure precedes a
                                // malformed following command in wire order.
                                edit.flush_pending()?;
                                return Err(error.with_item(index));
                            },
                        };
                        edit.coalesce_remove(path, index).map_err(|error| {
                            // A closing prior run already carries its
                            // originating wire index. Do not reattribute it
                            // to the next item.
                            if error.item().is_some() {
                                error
                            } else {
                                error.with_item(index)
                            }
                        })?
                    },
                    Verb::Set
                    | Verb::Remove
                    | Verb::Meta
                    | Verb::Add
                    | Verb::Move
                    | Verb::Swap
                    | Verb::Import
                    | Verb::ReadOnly
                    | Verb::Unknown => None,
                };
                if let Some(changed) = joined {
                    results.push(ItemResult::Applied(Applied {
                        path: None,
                        changed,
                        warnings: Box::default(),
                        found: 0,
                    }));
                    continue;
                }
                edit.flush_pending()?;
                #[cfg(feature = "docx")]
                {
                    edit.wire_item = Some(index);
                }
                match apply_item(self.format(), edit, verb, &item, unsupported, index)
                    .map_err(|error| error.with_item(index))
                {
                    Ok(applied) => {
                        #[cfg(feature = "doc")]
                        if index == 0
                            && verb == Verb::Meta
                            && let File::Doc(doc) = self
                        {
                            edit.doc_replay = doc.is_replay_template()?;
                        }
                        results.push(ItemResult::Applied(applied));
                    },
                    // Metadata changes interpretation of the whole payload. It
                    // is never safe to skip a bad declaration and continue
                    // replay.
                    Err(error)
                        if mode == BatchMode::Atomic || verb == Verb::Meta || fatal(&error) =>
                    {
                        return Err(error);
                    },
                    Err(error) => results.push(ItemResult::Failed(error)),
                }
            }
            // A coalesced run reports some items' changes at its commit.
            edit.flush_pending()?;
            for (index, changed) in edit.take_reported() {
                if let Some(ItemResult::Applied(applied)) = results.get_mut(index) {
                    applied.changed = changed;
                }
            }
            Ok(results)
        })?;
        let diagnostics = *commit.diagnostics();
        let (file, patch, results) = commit.into_parts();
        Ok(BatchCommit {
            file,
            patch,
            diagnostics,
            results,
        })
    }
}

/// The verb of a batch item: its `command` string, classified once per item
/// (ASCII case-insensitively, without trimming).
#[derive(Clone, Copy, PartialEq, Eq)]
enum Verb {
    Meta,
    Set,
    Add,
    Remove,
    Move,
    Swap,
    Import,
    /// A known OfficeCLI command the batch result channel does not carry.
    ReadOnly,
    Unknown,
}

impl Verb {
    fn for_file(file: &File, item: &BatchItem<'_>) -> Self {
        match Self::of(item) {
            Self::Import if file.format() != Some(litchi_core::FileFormat::Numbers) => {
                Self::ReadOnly
            },
            verb => verb,
        }
    }

    fn of(item: &BatchItem<'_>) -> Self {
        match item.command.command() {
            Some(BatchCommand::Set) => Self::Set,
            Some(BatchCommand::Add) => Self::Add,
            Some(BatchCommand::Remove) => Self::Remove,
            Some(BatchCommand::Move) => Self::Move,
            Some(BatchCommand::Swap) => Self::Swap,
            Some(BatchCommand::Meta) => Self::Meta,
            Some(BatchCommand::Import) => Self::Import,
            Some(_) => Self::ReadOnly,
            None => Self::Unknown,
        }
    }
}

/// One typed edit of the command channel: what a [`BatchItem`] means once
/// its envelope is checked, and what [`Edit::apply`] runs.
///
/// A wire item converts into one with [`BatchOp::try_from`], which checks
/// the envelope the way batch execution does (required, exclusive and
/// refused fields, in wire order) and parses its paths.
///
/// ```
/// use litchi_ops::batch::{BatchOp, Command};
/// use litchi_ops::{BatchItem, Props, keys};
///
/// let mut item = BatchItem::new(Command::Set);
/// item.path = Some("/body/p[1]".into());
/// item.props = Some(Props::new().with(keys::BOLD, true));
/// let op = BatchOp::try_from(&item)?;
/// assert!(matches!(op, BatchOp::Set { .. }));
///
/// let mut item = BatchItem::new(Command::Swap);
/// item.path = Some("/body/p[1]".into());
/// assert_eq!(BatchOp::try_from(&item).unwrap_err().code(), litchi_ops::Code::MissingArgument);
/// # Ok::<(), litchi_ops::Error>(())
/// ```
#[derive(Clone)]
#[non_exhaustive]
pub enum BatchOp<'a> {
    /// A dump version 2 declaration: no edit.
    DumpVersion,
    /// A v2 DOC replay declaration with a base64-encoded font table.
    #[cfg(feature = "doc")]
    DocFonts(&'a str),
    /// Import inline CSV at a Numbers table or cell with default inference.
    #[cfg(feature = "numbers")]
    Import {
        /// Target table or origin cell.
        path: PathArg<'a>,
        /// UTF-8 CSV text.
        text: &'a str,
    },
    /// Set properties on the target.
    Set {
        /// The element path or scoped selector.
        target: TargetArg<'a>,
        /// The assignments.
        props: std::borrow::Cow<'a, Props<'a>>,
    },
    /// Add an element under `parent`.
    Add {
        /// The parent path.
        parent: PathArg<'a>,
        /// The element, its assignments and placement.
        node: NewNode<'a>,
    },
    /// Remove the target.
    Remove {
        /// The element path or scoped selector.
        target: TargetArg<'a>,
    },
    /// Move an element.
    Move {
        /// The element.
        path: PathArg<'a>,
        /// Where it goes.
        to: Placement<'a>,
    },
    /// Swap two elements.
    Swap {
        /// The first element.
        first: PathArg<'a>,
        /// The second element.
        second: PathArg<'a>,
    },
}

impl fmt::Debug for BatchOp<'_> {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        // Paths and values are authored input; name only the operation.
        let name = match self {
            Self::DumpVersion => "DumpVersion",
            #[cfg(feature = "doc")]
            Self::DocFonts(_) => "DocFonts",
            #[cfg(feature = "numbers")]
            Self::Import { .. } => "Import",
            Self::Set { .. } => "Set",
            Self::Add { .. } => "Add",
            Self::Remove { .. } => "Remove",
            Self::Move { .. } => "Move",
            Self::Swap { .. } => "Swap",
        };
        formatter.debug_struct(name).finish_non_exhaustive()
    }
}

impl<'a> TryFrom<&'a BatchItem<'_>> for BatchOp<'a> {
    type Error = Error;

    fn try_from(item: &'a BatchItem<'_>) -> Result<Self> {
        admit(Verb::of(item), item)
    }
}

impl Edit {
    /// Applies one typed operation; an `add` returns the new element's
    /// canonical path.
    ///
    /// # Errors
    ///
    /// The errors of the verb the operation runs.
    pub fn apply(&mut self, op: BatchOp<'_>) -> Result<Option<Path<'static>>> {
        match op {
            BatchOp::DumpVersion => {},
            #[cfg(feature = "doc")]
            BatchOp::DocFonts(data) => self.initialize_doc_fonts(data)?,
            #[cfg(feature = "numbers")]
            BatchOp::Import { path, text } => self.import_numbers_csv(path, text)?,
            BatchOp::Set { target, props } => self.set_command(target, props.as_ref())?,
            BatchOp::Add { parent, node } => return self.add_command(parent, node).map(Some),
            BatchOp::Remove { target } => self.remove(target)?,
            BatchOp::Move { path, to } => self.move_to(path, to)?,
            BatchOp::Swap { first, second } => self.swap(first, second)?,
        }
        Ok(None)
    }
}

fn apply_item(
    format: Option<litchi_core::FileFormat>,
    edit: &mut Edit,
    verb: Verb,
    item: &BatchItem<'_>,
    unsupported: Unsupported,
    index: usize,
) -> Result<Applied> {
    let warn = unsupported == Unsupported::Warn
        && item.props.as_ref().is_some_and(|props| !props.is_empty())
        && matches!(verb, Verb::Set | Verb::Add);
    // A failed earlier find must not lend its count to this command.
    let _ = edit.take_matched();
    if warn {
        return apply_skipping(format, edit, verb, item, index);
    }
    let (path, changed) = edit.isolated(|edit| dispatch(edit, verb, item))?;
    Ok(Applied {
        path: path.map(Box::new),
        changed,
        warnings: Box::default(),
        found: 0,
    }
    .with_matched(edit.take_matched()))
}

/// [`Unsupported::Warn`]: run the item; while its target refuses one of its
/// properties with `unsupported_property`, drop that property (every
/// assignment of it) and run again. Each attempt is isolated, so only the
/// final, successful attempt leaves changes. The loop ends because every
/// retry removes at least one assignment. When the reduced command fails
/// for another reason, its error carries the skipped properties
/// ([`Error::warnings`]).
fn apply_skipping(
    format: Option<litchi_core::FileFormat>,
    edit: &mut Edit,
    verb: Verb,
    item: &BatchItem<'_>,
    index: usize,
) -> Result<Applied> {
    let mut warnings = Vec::new();
    let mut current: Option<BatchItem<'_>> = None;
    loop {
        let attempt = current.as_ref().unwrap_or(item);
        let props = attempt.props.as_ref();
        if verb == Verb::Set && props.is_none_or(Props::is_empty) {
            // OfficeCLI applies nothing and reports the skipped properties.
            return Ok(Applied {
                path: None,
                changed: false,
                warnings: warnings.into_boxed_slice(),
                found: 0,
            });
        }
        let error = match edit.isolated(|edit| dispatch(edit, verb, attempt)) {
            Ok((path, changed)) => {
                return Ok(Applied {
                    path: path.map(Box::new),
                    changed,
                    warnings: warnings.into_boxed_slice(),
                    found: 0,
                }
                .with_matched(edit.take_matched()));
            },
            Err(error) => error,
        };
        let error = if let Some(key) = style_warning(attempt, format, &error) {
            Error::new(Code::UnsupportedProperty, error.message().to_owned())
                .with_format(litchi_core::FileFormat::Pptx)
                .with_property_wire(key)
        } else {
            error
        };
        let Some(rest) = props.and_then(|props| without_refused(props, &error)) else {
            // The command failed for another reason after skipping: the
            // error is that of the reduced command, so it carries what was
            // skipped (`Error::warnings`) rather than hiding the cause.
            return Err(if warnings.is_empty() {
                error
            } else {
                error.with_warnings(warnings.into_boxed_slice())
            });
        };
        warnings.try_reserve(1).map_err(|source| {
            Error::from(TransactionError::Allocation { source }).with_item(index)
        })?;
        warnings.push(error.with_item(index));
        let mut next = attempt.clone();
        next.props = Some(rest);
        current = Some(next);
    }
}

// Keep strict scalar errors for ordinary callers. In warning mode a
// partially supported shape style must not prevent the rest of the edit.
fn style_warning<'a>(
    _item: &'a BatchItem<'_>,
    _format: Option<litchi_core::FileFormat>,
    _error: &Error,
) -> Option<&'a str> {
    #[cfg(feature = "pptx")]
    if _format == Some(litchi_core::FileFormat::Pptx)
        && matches!(
            _error.code(),
            Code::InvalidValue | Code::UnsupportedProperty
        )
    {
        let key = _error.property_wire()?;
        if crate::format::pptx::write::style_warning(_item, key) {
            return _item
                .props
                .as_ref()?
                .iter()
                .map(|(k, _)| k.as_str())
                .find(|k| {
                    k.eq_ignore_ascii_case(key)
                        || (key == "lineGradient" && k.eq_ignore_ascii_case("line.gradient"))
                });
        }
    }
    None
}

/// `props` without the property `error` refused, when `error` is an
/// `unsupported_property` refusal naming one of them.
fn without_refused<'a>(props: &Props<'a>, error: &Error) -> Option<Props<'a>> {
    if error.code() != Code::UnsupportedProperty {
        return None;
    }
    let refused = error.property_wire()?;
    let skipped = |key: &crate::Key<'_>| key.as_str().eq_ignore_ascii_case(refused);
    if !props.iter().any(|(key, _)| skipped(key)) {
        // The refusal names a canonical property the caller spelled with an
        // alias, or something that is not one of the props: never guess.
        return None;
    }
    Some(
        props
            .iter()
            .filter(|(key, _)| !skipped(key))
            .map(|(key, value)| (key.clone(), value.clone()))
            .collect(),
    )
}

fn dispatch(edit: &mut Edit, verb: Verb, item: &BatchItem<'_>) -> Result<Option<Path<'static>>> {
    let op = admit(verb, item)?;
    edit.apply(op)
}

/// Check the envelope of `item` against its verb, in wire-compatible order:
/// the first requirement an item breaks is the one reported.
fn admit<'a>(verb: Verb, item: &'a BatchItem<'_>) -> Result<BatchOp<'a>> {
    item.validate()?;
    match verb {
        Verb::Meta => {
            #[cfg(feature = "doc")]
            fields(item, &["dumpVersion", "docFonts"])?;
            #[cfg(not(feature = "doc"))]
            fields(item, &["dumpVersion"])?;
            if item.dump_version != Some(2) {
                return Err(pending(
                    "batch dump versions other than explicit v2 are not integrated",
                ));
            }
            #[cfg(feature = "doc")]
            if let Some(fonts) = &item.doc_fonts {
                return Ok(BatchOp::DocFonts(fonts));
            }
            Ok(BatchOp::DumpVersion)
        },
        Verb::Set => {
            let (path, props) = set_fields(item)?;
            Ok(BatchOp::Set {
                target: TargetArg::parse(path)?,
                props: std::borrow::Cow::Borrowed(props),
            })
        },
        Verb::Add => {
            fields(
                item,
                &[
                    "parent", "path", "type", "props", "index", "after", "before", "from",
                ],
            )?;
            if item.from.is_some() && item.kind.is_some() {
                return Err(invalid("add accepts either type or from"));
            }
            if item.from.is_some() {
                return Err(pending("add-from copying is not integrated"));
            }
            let parent = aliases(
                item.parent.as_deref(),
                item.path.as_deref(),
                "add accepts either parent or path",
            )?;
            let parent = required(parent, "add requires parent or path")?;
            let kind = required(item.kind.as_deref(), "add requires type")?;
            let props = match item.props.as_ref() {
                Some(props) => Some(add_text_props(kind, props)?),
                None => None,
            };
            let at = placement(item, false)?;
            let node = NewNode::wire(kind);
            let node = match &props {
                Some(std::borrow::Cow::Borrowed(props)) => node.with_props(*props)?,
                Some(std::borrow::Cow::Owned(props)) => node.with_props(props.clone())?,
                None => node,
            };
            Ok(BatchOp::Add {
                parent: PathArg::parse(parent)?,
                node: node.at(at),
            })
        },
        Verb::Remove => Ok(BatchOp::Remove {
            target: TargetArg::parse(remove_fields(item)?)?,
        }),
        Verb::Move => {
            fields(item, &["path", "to", "index", "after", "before", "props"])?;
            if item.props.is_some() {
                return Err(pending("move-time property assignments are not integrated"));
            }
            let path = required(item.path.as_deref(), "move requires path")?;
            let to = placement(item, true)?;
            Ok(BatchOp::Move {
                path: PathArg::parse(path)?,
                to,
            })
        },
        Verb::Swap => {
            fields(item, &["path", "path2", "to"])?;
            let second = aliases(
                item.path2.as_deref(),
                item.to.as_deref(),
                "swap accepts either path2 or to",
            )?;
            let first = required(item.path.as_deref(), "swap requires path")?;
            let second = required(second, "swap requires path2 or to")?;
            Ok(BatchOp::Swap {
                first: PathArg::parse(first)?,
                second: PathArg::parse(second)?,
            })
        },
        #[cfg(feature = "numbers")]
        Verb::Import => {
            fields(item, &["path", "text"])?;
            Ok(BatchOp::Import {
                path: PathArg::parse(required(item.path.as_deref(), "import requires path")?)?,
                text: item
                    .text
                    .as_deref()
                    .ok_or_else(|| missing("import requires CSV text"))?,
            })
        },
        #[cfg(not(feature = "numbers"))]
        Verb::Import => Err(pending(
            "this command is not integrated into the batch result channel",
        )),
        Verb::ReadOnly => Err(pending(
            "this command is not integrated into the batch result channel",
        )),
        Verb::Unknown => Err(Error::new(
            Code::UnsupportedCommand,
            "unknown batch command",
        )),
    }
}

fn aliases<'a>(
    first: Option<&'a str>,
    second: Option<&'a str>,
    message: &'static str,
) -> Result<Option<&'a str>> {
    if first.is_some() && second.is_some() {
        return Err(invalid(message));
    }
    Ok(first.or(second))
}
fn required<'a>(value: Option<&'a str>, message: &'static str) -> Result<&'a str> {
    value
        .filter(|value| !value.trim().is_empty())
        .ok_or_else(|| missing(message))
}
fn placement<'a>(item: &'a BatchItem<'_>, moving: bool) -> Result<Placement<'a>> {
    let selectors = usize::from(item.index.is_some())
        + usize::from(item.after.is_some())
        + usize::from(item.before.is_some());
    if selectors > 1 {
        return Err(invalid("only one of index, after or before is allowed"));
    }
    let position = item
        .index
        .map(|index| {
            usize::try_from(index)
                .map(Position::new)
                .map_err(|_| invalid("index must be nonnegative"))
        })
        .transpose()?;
    if moving {
        if let Some(parent) = &item.to {
            if item.after.is_some() || item.before.is_some() {
                return Err(pending(
                    "move to a parent combined with a relative anchor is not integrated",
                ));
            }
            return match position {
                Some(position) => Placement::inside_at(parent.as_ref(), position),
                None => Placement::inside(parent.as_ref()),
            };
        }
    }
    if let Some(position) = position {
        return Ok(Placement::Position(position));
    }
    if let Some(path) = &item.after {
        return Placement::after(path.as_ref());
    }
    if let Some(path) = &item.before {
        return Placement::before(path.as_ref());
    }
    Ok(Placement::End)
}
fn fields(item: &BatchItem<'_>, allowed: &[&str]) -> Result<()> {
    // Each field is tested in wire order and named only when present: a
    // batch item pays one test per field, not a table of every field's name.
    macro_rules! refuse_unless_allowed {
        ($($name:literal => $present:expr),* $(,)?) => {
            $(
                if $present && !allowed.contains(&$name) {
                    return Err(Error::new(
                        Code::InvalidArgument,
                        format!("this batch command does not accept the {} field", $name),
                    ));
                }
            )*
        };
    }
    refuse_unless_allowed! {
        "path" => item.path.is_some(),
        "path2" => item.path2.is_some(),
        "parent" => item.parent.is_some(),
        "type" => item.kind.is_some(),
        "from" => item.from.is_some(),
        "to" => item.to.is_some(),
        "index" => item.index.is_some(),
        "after" => item.after.is_some(),
        "before" => item.before.is_some(),
        "mode" => item.mode.is_some(),
        "depth" => item.depth.is_some(),
        "part" => item.part.is_some(),
        "xpath" => item.xpath.is_some(),
        "action" => item.action.is_some(),
        "xml" => item.xml.is_some(),
        "props" => item.props.is_some(),
        "selector" => item.selector.is_some(),
        "text" => item.text.is_some(),
        "dumpVersion" => item.dump_version.is_some(),
        "docFonts" => item.doc_fonts.is_some(),
    }
    Ok(())
}
fn missing(message: &'static str) -> Error {
    Error::new(Code::MissingArgument, message)
}
fn invalid(message: &'static str) -> Error {
    Error::new(Code::InvalidArgument, message)
}
fn pending(message: &'static str) -> Error {
    Error::new(Code::UnsupportedCapability, message)
        .with_suggestion("see capabilities and the batch command follow-ups")
}

fn fatal(error: &Error) -> bool {
    matches!(
        error.code(),
        Code::IoError
            | Code::Cancelled
            | Code::LimitExceeded
            | Code::InternalError
            | Code::DocumentProtected
    )
}

// The current native run setter maps LF to a soft break, while OfficeCLI v2
// has operation-specific control semantics. Run addition and paragraph setters
// use inline normalization; command run setters use the literal first text node.
fn add_text_props<'a>(kind: &str, props: &'a Props<'a>) -> Result<std::borrow::Cow<'a, Props<'a>>> {
    // A SmartArt's `text` is an outline: its line breaks separate nodes.
    if kind.eq_ignore_ascii_case("smartart") {
        return Ok(std::borrow::Cow::Borrowed(props));
    }
    if !kind.eq_ignore_ascii_case("r") && !kind.eq_ignore_ascii_case("run") {
        if !kind.eq_ignore_ascii_case("p") && !kind.eq_ignore_ascii_case("paragraph") {
            text_semantics(props)?;
        }
        return Ok(std::borrow::Cow::Borrowed(props));
    }
    Ok(inline_text_props(props))
}

pub(crate) fn inline_text_props<'a>(props: &'a Props<'a>) -> std::borrow::Cow<'a, Props<'a>> {
    if !props.iter().any(|(key, value)| {
        key.eq_ignore_ascii_case("text")
            && value
                .as_text()
                .is_some_and(|text| text.contains(['\r', '\u{b}']))
    }) {
        return std::borrow::Cow::Borrowed(props);
    }
    let mut normalized = Props::new();
    for (key, value) in props.iter() {
        let value = if key.eq_ignore_ascii_case("text") {
            match value.as_text() {
                Some(text) if text.contains(['\r', '\u{b}']) => {
                    // Only authored command input is normalized. Never infer
                    // controls by reverse-mapping flattened document text.
                    let mut output = String::with_capacity(text.len());
                    let mut chars = text.chars().peekable();
                    while let Some(character) = chars.next() {
                        match character {
                            '\r' => {
                                if chars.peek() == Some(&'\n') {
                                    chars.next();
                                }
                                output.push('\n');
                            },
                            '\u{b}' => output.push('\n'),
                            other => output.push(other),
                        }
                    }
                    crate::PropValue::from(output)
                },
                _ => value.clone(),
            }
        } else {
            value.clone()
        };
        normalized.push(key.clone(), value);
    }
    std::borrow::Cow::Owned(normalized)
}

pub(crate) fn has_text_controls(props: &Props<'_>) -> bool {
    props.iter().any(|(key, value)| {
        key.eq_ignore_ascii_case("text")
            && value
                .as_text()
                .is_some_and(|text| text.contains(['\n', '\r', '\u{b}']))
    })
}

fn text_semantics(props: &Props<'_>) -> Result<()> {
    if has_text_controls(props) {
        return Err(pending(
            "OfficeCLI text controls are not integrated for this command target",
        ));
    }
    Ok(())
}

fn set_fields<'a>(item: &'a BatchItem<'_>) -> Result<(&'a str, &'a Props<'a>)> {
    fields(item, &["path", "props"])?;
    let path = required(item.path.as_deref(), "set requires path")?;
    let props = item
        .props
        .as_ref()
        .ok_or_else(|| missing("set requires props"))?;
    if props.is_empty() {
        return Err(invalid("set requires at least one property"));
    }
    Ok((path, props))
}

fn remove_fields<'a>(item: &'a BatchItem<'_>) -> Result<&'a str> {
    fields(item, &["path"])?;
    required(item.path.as_deref(), "remove requires path")
}
