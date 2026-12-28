//! Strict command admission over the shared immutable coordinator.
#[cfg(any(feature = "doc", feature = "pptx"))]
mod best_effort;
#[cfg(any(feature = "doc", feature = "pptx"))]
mod buffer;
#[cfg(feature = "ods")]
mod ods;

#[cfg(feature = "doc")]
mod doc;
#[cfg(feature = "docx")]
mod docx;
#[cfg(feature = "ppt")]
mod ppt;
#[cfg(feature = "doc")]
pub(crate) use doc::{ListChange as DocListChange, Skip as DocSkip, StyleChange as DocStyleChange};
#[cfg(feature = "pptx")]
mod pptx;
#[cfg(feature = "rtf")]
mod rtf;
#[cfg(any(feature = "xls", feature = "xlsx"))]
mod shift;
mod text;
mod warnings;
#[cfg(feature = "xls")]
mod xls;
#[cfg(feature = "xlsb")]
mod xlsb;
#[cfg(feature = "xlsx")]
mod xlsx;
use warnings::{apply_item, style_warning};

use super::Command as BatchCommand;
use super::{BatchItem, BatchMode, Options, Unsupported};
use crate::path::Path;
use crate::path::PathArg;
use crate::target::TargetArg;
use crate::transaction::{
    Commit, Diagnostics, Edit, EditOptions, Error as TransactionError, LimitKind, Patch,
};
use crate::{Code, Error, File, NewNode, Placement, Props, Result};
use litchi_core::{FileFormat, Position};
use std::fmt;

#[cfg(feature = "docx")]
pub(crate) use text::has_text_controls;
#[cfg(any(feature = "docx", feature = "odt"))]
pub(crate) use text::inline_text_props;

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
    /// suggestion. A changed PPT Graph object also reports that its cached
    /// slide preview needs refreshing, under either policy. Chart defaults
    /// accepted for compatibility also report unused options under either policy.
    /// PPT text edits report removed animation targets under either policy.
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
    /// group. XLSB batches group explicit row heights and column widths with
    /// compatible direct cell values. Atomic batches also group direct cell
    /// removals. Best effort records individual XLSB failures within a
    /// group. If the whole group fails at a known item, the coordinator
    /// retries the preceding items together and dispatches that item alone.
    /// A second failure or a group limit resumes ordinary execution.
    /// Best effort also groups DOC body paragraph commands and direct
    /// PPTX shape edits. A refused publication retries shorter groups in
    /// order, so later paths see only successful edits.
    /// PPTX batches group distinct direct shape text and geometry sets.
    /// Repeated shapes and selectors close the group.
    /// RTF dump replay groups consecutive additions. Best effort keeps
    /// confirmed refusals at their original positions when retrying the group.
    /// XLSX row and drawing commands can share
    /// a worksheet edit. A failed group is divided in order until the
    /// individual failing command is isolated, including in best-effort mode.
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
    /// property of an item before staging it, and offers an item whose target
    /// refuses a property again without that property. In DOCX and RTF such
    /// an item joins the open run; other formats publish the run first. An
    /// item no run takes is applied on its own.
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
        self.preflight_batch()?;
        self.batch_stream(&mut items.into_iter().map(Into::into).enumerate(), options)
    }

    #[inline(never)]
    fn batch_stream<'i>(
        &self,
        source: &mut dyn Iterator<Item = (usize, BatchItem<'i>)>,
        options: &Options,
    ) -> Result<BatchCommit> {
        let Options {
            mode,
            unsupported,
            edit: edit_options,
        } = *options;
        let limits = edit_options.semantic_limits_value();
        let coalesce = mode == BatchMode::Atomic;
        let mut results = Vec::new();
        #[cfg(not(feature = "xlsx"))]
        let mut items = source.peekable();
        let mut execute = |edit: &mut Edit| {
            let results = &mut results;
            #[cfg(feature = "xlsx")]
            let mut items = xlsx::Input::new(source);
            #[cfg(feature = "xlsb")]
            let mut groups = xlsb::Groups::default();
            #[cfg(feature = "doc")]
            let mut compact_doc = false;
            #[cfg(feature = "pptx")]
            let mut appends = pptx::Appends::default();
            #[cfg(feature = "docx")]
            let mut lists = None;
            loop {
                #[cfg(any(feature = "xlsb", feature = "pptx"))]
                let next = match self {
                    #[cfg(feature = "xlsb")]
                    File::Xlsb(_) => groups.next(&mut items, edit, options, results)?,
                    #[cfg(feature = "pptx")]
                    File::Pptx(_) => appends.next(&mut items, edit, options, results)?,
                    _ => items.next(),
                };
                #[cfg(not(any(feature = "xlsb", feature = "pptx")))]
                let next = items.next();
                let Some((index, item)) = next else { break };
                #[cfg(feature = "ppt")]
                edit.advance_ppt_removals()?;
                #[cfg(any(feature = "docx", feature = "xls", feature = "xlsx"))]
                let mut item = item;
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
                let verb = Verb::for_file(self, &item);
                #[cfg(feature = "ods")]
                if verb == Verb::Add
                    && matches!(self, File::Ods(_))
                    && ods::group(&mut items, &item, edit, options, results)?
                {
                    continue;
                }
                #[cfg(feature = "xls")]
                if verb == Verb::Add
                    && matches!(self, File::Xls(_))
                    && xls::group(&mut items, &mut item, edit, options, results)?
                {
                    continue;
                }
                #[cfg(feature = "xlsx")]
                if matches!(self, File::Xlsx(_))
                    && (matches!(verb, Verb::Remove | Verb::Add)
                        || mode == BatchMode::BestEffort
                        || item
                            .path
                            .as_deref()
                            .is_some_and(|p| p.ends_with(']') || p.contains(':')))
                    && items.try_group(&mut item, edit, options, results)?
                {
                    continue;
                }
                // Consecutive sets share style allocation. Keep such groups
                // together even when an earlier run appended children.
                if verb == Verb::Set
                    && edit.appending_odt()
                    && items
                        .peek()
                        .is_some_and(|(_, next)| Verb::of(next) == Verb::Set)
                {
                    edit.flush_pending()?;
                }
                if index != 0 && verb == Verb::Meta && item.doc_fonts.is_some() {
                    edit.flush_pending()?;
                    return Err(invalid("DOC font records must be in the first batch item")
                        .with_item(index));
                }
                #[cfg(feature = "doc")]
                if matches!(self, File::Doc(_))
                    && doc::candidate(&item)
                    && items.peek().is_some_and(|(_, next)| doc::candidate(next))
                {
                    edit.flush_pending()?;
                    let mut group = vec![item];
                    while let Some((_, next)) = items
                        .next_if(|(n, next)| *n < limits.max_operations() && doc::candidate(next))
                    {
                        group.push(next);
                    }
                    doc::apply(edit, &group, options, results)?;
                    continue;
                }
                #[cfg(feature = "docx")]
                if index == 0 && verb == Verb::Meta && matches!(self, File::Docx(_)) {
                    lists = Some(docx::Lists::default());
                } else if let Some(lists) = &mut lists {
                    if item.command == "import"
                        && item.kind.as_deref() == Some("wordStories")
                        && let File::Docx(doc) = self
                    {
                        edit.flush_pending()?;
                        edit.wire_item = Some(index);
                        let result = docx::stories(doc, edit, &item, lists)
                            .map_err(|error| error.with_item(index));
                        results.push(match result {
                            Ok(applied) => ItemResult::Applied(applied),
                            Err(error) if mode == BatchMode::Atomic || fatal(&error) => {
                                return Err(error);
                            },
                            Err(error) => ItemResult::Failed(error),
                        });
                        continue;
                    }
                    if docx::candidate(&item) {
                        let mut group = vec![item];
                        while let Some((_, next)) = items.next_if(|(n, next)| {
                            *n < limits.max_operations() && docx::candidate(next)
                        }) {
                            group.push(next);
                        }
                        lists.apply(edit, &group, options, results)?;
                        continue;
                    }
                    lists.observe(&item);
                    lists.rename(&mut item);
                }
                #[cfg(feature = "docx")]
                if matches!(self, File::Docx(_))
                    && docx::independent(&item, verb)
                    && items
                        .peek()
                        .is_some_and(|(_, next)| docx::independent(next, verb))
                {
                    let mut group = vec![item];
                    while let Some((_, mut next)) = items.next_if(|(n, next)| {
                        // Release the first pass as soon as a second one starts.
                        *n < limits.max_operations()
                            && docx::independent(next, verb)
                            && (verb != Verb::Set || next.path != group[0].path)
                    }) {
                        if let Some(lists) = &mut lists {
                            lists.observe(&next);
                            lists.rename(&mut next);
                        }
                        group.push(next);
                    }
                    docx::apply(edit, verb, &group, options, results)?;
                    continue;
                }
                #[cfg(feature = "rtf")]
                if verb == Verb::Add
                    && (edit.rtf_replay
                        || coalesce && matches!(self, File::Rtf(_)) && rtf::paragraph_add(&item))
                {
                    let mut group = vec![item];
                    while let Some((_, next)) = items.next_if(|(n, next)| {
                        *n < limits.max_operations()
                            && Verb::of(next) == Verb::Add
                            && (edit.rtf_replay || rtf::paragraph_add(next))
                    }) {
                        group.push(next);
                    }
                    rtf::publish(edit, &group, options, results)?;
                    continue;
                }
                #[cfg(feature = "rtf")]
                if coalesce
                    && unsupported == Unsupported::Warn
                    && matches!(self, File::Rtf(_))
                    && rtf::candidate(&item)
                {
                    edit.flush_pending()?;
                    let mut group = vec![item];
                    while let Some((_, next)) = items
                        .next_if(|(n, next)| *n < limits.max_operations() && rtf::candidate(next))
                    {
                        group.push(next);
                    }
                    rtf::apply(edit, &group, results)?;
                    continue;
                }
                #[cfg(feature = "ppt")]
                if matches!(self, File::Ppt(_))
                    && let Some(mut group) = ppt::Group::start(&item)
                {
                    group.push(item);
                    while let Some((_, next)) = items
                        .next_if(|(n, next)| *n < limits.max_operations() && group.admits(next))
                    {
                        group.push(next);
                    }
                    group.apply(edit, options, index, results)?;
                    continue;
                }
                #[cfg(any(feature = "doc", feature = "pptx"))]
                if mode == BatchMode::BestEffort
                    && best_effort::starts(self, edit, &item)
                    && items.peek().is_some_and(|(n, next)| {
                        *n < limits.max_operations() && best_effort::candidate(self, next)
                    })
                {
                    best_effort::direct(
                        self,
                        edit,
                        item,
                        &mut items,
                        options,
                        results,
                        #[cfg(feature = "doc")]
                        &mut compact_doc,
                    )?;
                    continue;
                }
                #[cfg(feature = "pptx")]
                if matches!(self, File::Pptx(_))
                    && !appends.buffered()
                    && pptx::candidate(&item, verb)
                    && items
                        .peek()
                        .is_some_and(|(_, next)| pptx::candidate(next, verb))
                    && edit.starts_pptx_shapes(&item)
                {
                    let mut budget = limits.max_staged_bytes();
                    let room = coalesce || buffer::fits(&item, &mut budget);
                    let mut group = vec![item];
                    while let Some((_, next)) = items.next_if(|(n, next)| {
                        room && *n < limits.max_operations()
                            && pptx::candidate(next, verb)
                            && (coalesce || buffer::fits(next, &mut budget))
                    }) {
                        group.push(next);
                    }
                    pptx::apply(edit, verb, &group, options, index, results)?;
                    continue;
                }
                if coalesce && verb == Verb::Add && edit.supports_coalesced_add() {
                    let command = match admit(verb, &item, self.format()) {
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
                    #[cfg(feature = "ppt")]
                    Verb::Remove if coalesce && matches!(self, File::Ppt(_)) => {
                        edit.flush_pending()?;
                        let BatchOp::Remove { target } =
                            admit(verb, &item, self.format()).map_err(|e| e.with_item(index))?
                        else {
                            unreachable!()
                        };
                        Some(
                            edit.remove_ppt(target, index)
                                .map_err(|e| e.with_item(index))?,
                        )
                    },
                    #[cfg(feature = "docx")]
                    Verb::Move if coalesce && matches!(self, File::Docx(_)) => {
                        let command = match admit(verb, &item, self.format()) {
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
                            // Keep the remaining keys in this native run if possible.
                            Err(error)
                                if unsupported == Unsupported::Warn
                                    && (error.code() == Code::UnsupportedProperty
                                        || warnings::box_text_refusal(self.format(), &error)
                                        || warnings::formula_refusal(self.format(), &error)
                                        || style_warning(&item, self.format(), &error)
                                            .is_some()) =>
                            {
                                if let Some(applied) = warnings::retry_join(
                                    self.format(),
                                    edit,
                                    path,
                                    props,
                                    index,
                                    error,
                                )? {
                                    results.push(ItemResult::Applied(applied));
                                    continue;
                                }
                                None
                            },
                            Err(error) => {
                                edit.flush_pending()?;
                                return Err(error.with_item(index));
                            },
                        }
                    },
                    Verb::Remove
                        if coalesce
                            && (item.props.is_none()
                                || !matches!(
                                    self.format(),
                                    Some(FileFormat::Xls | FileFormat::Xlsx)
                                )) =>
                    {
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
                        #[cfg(feature = "ppt")]
                        warnings: warnings::animations(edit, index, true).collect(),
                        #[cfg(not(feature = "ppt"))]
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
                        #[cfg(feature = "odp")]
                        if index == 0 && verb == Verb::Meta && matches!(self, File::Odp(_)) {
                            edit.odp_replay = true;
                        }
                        #[cfg(feature = "odt")]
                        if index == 0 && verb == Verb::Meta {
                            edit.odt_replay = true;
                        }
                        #[cfg(feature = "rtf")]
                        if index == 0 && verb == Verb::Meta && matches!(self, File::Rtf(_)) {
                            edit.rtf_replay = true;
                        }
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
            report_changes(edit, results);
            Ok(())
        };
        let commit = self.edit_group(edit_options, coalesce, |edit| {
            let outcome = execute(edit);
            // A later command may itself fail because a link has just
            // lost its target. Report the earlier unresolved removal.
            #[cfg(feature = "ppt")]
            edit.check_ppt_removals()?;
            outcome
        });
        let commit = commit.map_err(|error| warnings::skipped_before(error, &mut results))?;
        let diagnostics = *commit.diagnostics();
        let (file, patch, ()) = commit.into_parts();
        Ok(BatchCommit {
            file,
            patch,
            diagnostics,
            results,
        })
    }
}

fn report_changes(edit: &mut Edit, results: &mut [ItemResult]) {
    for (index, changed) in edit.take_reported() {
        if let Some(ItemResult::Applied(applied)) = results.get_mut(index) {
            applied.changed = changed;
        }
    }
}

/// The verb of a batch item: its `command` string, classified once per item
/// (ASCII case-insensitively, without trimming).
#[derive(Clone, Copy, PartialEq, Eq)]
pub(super) enum Verb {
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
            Self::Import if file.format() != Some(FileFormat::Numbers) => Self::ReadOnly,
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
        admit(Verb::of(item), item, None)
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

fn dispatch(
    format: Option<FileFormat>,
    edit: &mut Edit,
    verb: Verb,
    item: &BatchItem<'_>,
) -> Result<Option<Path<'static>>> {
    #[cfg(any(feature = "xls", feature = "xlsx"))]
    if verb == Verb::Remove
        && let Some(fmt @ (FileFormat::Xls | FileFormat::Xlsx)) = format
        && let Some(props) = &item.props
    {
        shift::remove(fmt, edit, item, props)?;
        return Ok(None);
    }
    let op = admit(verb, item, format)?;
    edit.apply(op)
}

/// Check the envelope of `item` against its verb, in wire-compatible order:
/// the first requirement an item breaks is the one reported.
pub(super) fn admit<'a>(
    verb: Verb,
    item: &'a BatchItem<'_>,
    format: Option<FileFormat>,
) -> Result<BatchOp<'a>> {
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
            if item.from.is_some() && !(cfg!(feature = "ods") && format == Some(FileFormat::Ods)) {
                return Err(pending("add-from copying is not integrated"));
            }
            let parent = aliases(
                item.parent.as_deref(),
                item.path.as_deref(),
                "add accepts either parent or path",
            )?;
            let parent = required(parent, "add requires parent or path")?;
            let kind = if item.from.is_some() {
                "sheet"
            } else {
                required(item.kind.as_deref(), "add requires type")?
            };
            let props = match item.props.as_ref() {
                Some(props) => Some(text::add_text_props(format, kind, props)?),
                None => None,
            };
            let at = placement(item, false)?;
            let node = NewNode::wire(kind);
            let node = match &props {
                Some(std::borrow::Cow::Borrowed(props)) => node.with_props(*props)?,
                Some(std::borrow::Cow::Owned(props)) => node.with_props(props.clone())?,
                None => node,
            };
            #[cfg(feature = "ods")]
            let node = node.with_copy_source(item.from.as_deref());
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
