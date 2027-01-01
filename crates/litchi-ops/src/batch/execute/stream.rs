//! Stream commands through format-specific grouping and shared admission.
#[cfg(any(
    feature = "odt",
    feature = "doc",
    feature = "docx",
    feature = "xls",
    feature = "pptx",
    feature = "rtf"
))]
use super::best_effort;
#[cfg(any(feature = "pptx", feature = "rtf"))]
use super::buffer;
#[cfg(feature = "doc")]
use super::doc;
#[cfg(feature = "docx")]
use super::docx;
#[cfg(feature = "ods")]
use super::ods;
#[cfg(feature = "ppt")]
use super::ppt;
#[cfg(feature = "pptx")]
use super::pptx;
#[cfg(feature = "rtf")]
use super::rtf;
#[cfg(feature = "xls")]
use super::xls;
#[cfg(feature = "xlsb")]
use super::xlsb;
#[cfg(feature = "xlsx")]
use super::xlsx;
use super::{
    Applied, BatchCommit, BatchItem, BatchMode, BatchOp, Code, Edit, Error, File, FileFormat,
    ItemResult, LimitKind, Options, Result, TransactionError, Unsupported, Verb, admit, apply_item,
    fatal, invalid, remove_fields, set_fields, style_warning, warnings,
};

impl File {
    #[inline(never)]
    pub(super) fn batch_stream<'i>(
        &self,
        source: &mut dyn Iterator<Item = (usize, BatchItem<'i>)>,
        options: &Options,
    ) -> Result<BatchCommit> {
        #[cfg(feature = "docx")]
        if let File::Docx(doc) = self {
            return docx::batch(self, doc, source, options);
        }
        self.run_stream(source, options)
    }

    #[inline(never)]
    pub(super) fn run_stream<'i>(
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
        let mut read_bytes = limits.max_snapshot_bytes();
        let mut history = crate::transaction::ReadHistory::default();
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
            #[cfg(feature = "odt")]
            let mut odt_outline = false;
            #[cfg(feature = "pptx")]
            let mut appends = pptx::Appends::default();
            #[cfg(feature = "docx")]
            let mut lists = None;
            #[cfg(any(
                feature = "odt",
                feature = "doc",
                feature = "docx",
                feature = "xls",
                feature = "pptx"
            ))]
            let mut replay = false;
            loop {
                #[cfg(any(feature = "xlsb", feature = "pptx"))]
                let next = match self {
                    #[cfg(feature = "xlsb")]
                    File::Xlsb(_) => groups.next(
                        &mut items,
                        edit,
                        options,
                        results,
                        &mut read_bytes,
                        &mut history,
                    )?,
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
                if let Verb::Read(command) = verb {
                    // Publish before checking the read envelope. Deferred
                    // write failures already carry the earlier wire index.
                    let file = edit.batch_revision(&mut history)?;
                    results.push(
                        match super::read::run(file, command, &item, index, &mut read_bytes) {
                            Ok(output) => ItemResult::Read(output),
                            Err(error) if mode == BatchMode::Atomic || fatal(&error) => {
                                return Err(error.with_item(index));
                            },
                            Err(error) => ItemResult::Failed(error.with_item(index)),
                        },
                    );
                    continue;
                }
                // A first stage can fail before its run records any item.
                // Keep its wire position for a failure publishing that run.
                edit.wire_item = Some(index);
                #[cfg(feature = "odp")]
                if matches!(self, File::Odp(_))
                    && edit.supports_coalesced_add()
                    && let Some(group) = super::odp::starts(&item, coalesce, edit.odp_replay)
                {
                    super::odp::apply_group(group, &mut items, item, edit, options, results)?;
                    continue;
                }
                #[cfg(feature = "ods")]
                if verb == Verb::Add
                    && matches!(self, File::Ods(_))
                    && ods::group(&mut items, &item, edit, options, results)?
                {
                    continue;
                }
                #[cfg(feature = "xls")]
                if verb == Verb::Set
                    && mode == BatchMode::BestEffort
                    && !replay
                    && matches!(self, File::Xls(_))
                    && xls::values(&mut items, &item, edit, options, results, &mut history)?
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
                        || verb == Verb::Set
                            && item.props.as_ref().is_some_and(|p| !xlsx::scalar(p))
                        || item
                            .path
                            .as_deref()
                            .is_some_and(|p| p.ends_with(']') || p.contains(':')))
                    && items.try_group(&mut item, edit, &mut history, options, results)?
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
                    && doc::candidate(&item, edit.doc_replay)
                    && items
                        .peek()
                        .is_some_and(|(_, next)| doc::candidate(next, edit.doc_replay))
                {
                    edit.flush_pending()?;
                    let mut group = vec![item];
                    while let Some((_, next)) = items.next_if(|(n, next)| {
                        *n < limits.max_operations() && doc::candidate(next, edit.doc_replay)
                    }) {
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
                        || matches!(self, File::Rtf(_))
                            && (coalesce && rtf::paragraph_add(&item)
                                || !coalesce && rtf::bookmark_add(&item)))
                {
                    let mut budget = limits.max_staged_bytes();
                    let room = buffer::fits(&item, &mut budget);
                    let mut group = vec![item];
                    while let Some((_, next)) = items.next_if(|(n, next)| {
                        room && *n < limits.max_operations()
                            && Verb::of(next) == Verb::Add
                            && (edit.rtf_replay
                                || if coalesce {
                                    rtf::paragraph_add(next)
                                } else {
                                    rtf::bookmark_add(next)
                                })
                            && buffer::fits(next, &mut budget)
                    }) {
                        group.push(next);
                    }
                    best_effort::publish(
                        FileFormat::Rtf,
                        edit,
                        &group,
                        options,
                        results,
                        Vec::new(),
                        &mut rtf::attempt,
                    )?;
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
                    group.apply(edit, options, index, results, &mut history)?;
                    continue;
                }
                #[cfg(any(
                    feature = "odt",
                    feature = "doc",
                    feature = "docx",
                    feature = "xls",
                    feature = "pptx"
                ))]
                if mode == BatchMode::BestEffort
                    && best_effort::starts(
                        self,
                        edit,
                        &item,
                        replay,
                        #[cfg(feature = "odt")]
                        &mut odt_outline,
                    )
                    && {
                        #[cfg(feature = "pptx")]
                        {
                            !appends.buffered()
                        }
                        #[cfg(not(feature = "pptx"))]
                        {
                            true
                        }
                    }
                    && items.peek().is_some_and(|(n, next)| {
                        *n < limits.max_operations()
                            && best_effort::continues(self, edit, &item, next)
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
                    && let Some(kind) = pptx::candidate(&item, verb)
                    && items
                        .peek()
                        .is_some_and(|(_, next)| pptx::candidate(next, verb) == Some(kind))
                    && edit.starts_pptx_shapes(&item)
                {
                    let mut budget = limits.max_staged_bytes();
                    let room = coalesce || buffer::fits(&item, &mut budget);
                    let mut group = vec![item];
                    while let Some((_, next)) = items.next_if(|(n, next)| {
                        room && *n < limits.max_operations()
                            && pptx::candidate(next, verb) == Some(kind)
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
                    Verb::Move
                        if coalesce
                            && matches!(self, File::Docx(_))
                            && !docx::extended_move(&item) =>
                    {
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
                        let result = edit.coalesce_set_with_policy(path, props, index, unsupported);
                        match if unsupported == Unsupported::Warn {
                            result.map_err(Error::in_warning_mode)
                        } else {
                            result
                        } {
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
                                    Some(FileFormat::Xls | FileFormat::Xlsx | FileFormat::Docx)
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
                    | Verb::Read(_)
                    | Verb::Pending
                    | Verb::Unknown => None,
                };
                if let Some(changed) = joined {
                    #[cfg(feature = "odp")]
                    if changed && !edit.odp_removals(index).is_empty() {
                        results.push(ItemResult::Applied(Applied {
                            path: None,
                            changed,
                            found: 0,
                            warnings: warnings::odp_notices(edit.odp_removals(index), index)
                                .collect(),
                        }));
                        continue;
                    }
                    results.push(ItemResult::Applied(Applied {
                        path: None,
                        changed,
                        #[cfg(feature = "ppt")]
                        // PPT removals already published their patch. Text
                        // edits still keep warnings in the pending run.
                        warnings: warnings::animations(edit, index, verb != Verb::Remove || !changed)
                            .collect(),
                        #[cfg(not(feature = "ppt"))]
                        warnings: Box::default(),
                        found: 0,
                    }));
                    continue;
                }
                // These isolated commands replace the preceding native comparison.
                // DOCX dump replay prices standalone additions separately when
                // deciding whether there is room for a final story import.
                let replace = verb == Verb::Set
                    && matches!(
                        self.format(),
                        Some(FileFormat::Xls | FileFormat::Xlsb | FileFormat::Ods)
                    );
                #[cfg(feature = "docx")]
                let replace = replace
                    || matches!(self, File::Docx(_))
                        && (verb == Verb::Move
                            || verb == Verb::Add && (lists.is_none() || item.from.is_some()));
                #[cfg(feature = "rtf")]
                let replace = replace || matches!(self, File::Rtf(_));
                if index > 1 && replace {
                    edit.batch_revision(&mut history)?;
                } else {
                    edit.flush_pending()?;
                }
                #[cfg(all(feature = "xlsx", feature = "eval"))]
                if matches!(self, File::Xlsx(_))
                    && let Some(formula) = item
                        .props
                        .as_ref()
                        .and_then(|p| p.get(crate::Key::wire("arrayformula")))
                        .and_then(crate::PropValue::as_text)
                {
                    edit.array_cache_budget(items.array_budget(formula, limits));
                }
                match apply_item(self.format(), edit, verb, &item, unsupported, index)
                    .map_err(|error| error.with_item(index))
                {
                    Ok(applied) => {
                        // A PPT picture or group publishes a whole compound file.
                        // Steps keeps the first and latest proofs only. Charge
                        // those just as for a publication at a read boundary.
                        #[cfg(feature = "ppt")]
                        if verb == Verb::Add
                            && matches!(self, File::Ppt(_))
                            && applied
                                .path
                                .as_ref()
                                .and_then(|p| p.last())
                                .is_some_and(|s| matches!(s.name(), "picture" | "group"))
                        {
                            edit.batch_revision(&mut history)?;
                        }
                        #[cfg(any(
                            feature = "odt",
                            feature = "doc",
                            feature = "docx",
                            feature = "xls",
                            feature = "pptx"
                        ))]
                        if index == 0 && verb == Verb::Meta {
                            replay = true;
                        }
                        #[cfg(feature = "odp")]
                        if index == 0 && verb == Verb::Meta && matches!(self, File::Odp(_)) {
                            edit.odp_replay = item.dump_version == Some(2);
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
            super::report_changes(edit, results);
            Ok(())
        };
        let commit = self.edit_group(edit_options, coalesce, |edit| {
            #[cfg(feature = "xlsx")]
            edit.xlsx_sort_batch(true);
            let outcome = execute(edit);
            #[cfg(feature = "xlsx")]
            edit.xlsx_sort_batch(false);
            // A later command may itself fail because a link has just
            // lost its target. Report the earlier unresolved removal.
            #[cfg(feature = "ppt")]
            edit.check_ppt_removals()?;
            outcome
        });
        let commit = commit.map_err(|error| {
            let error = warnings::skipped_before(error, &mut results);
            if read_bytes < limits.max_snapshot_bytes() && error.code() == Code::LimitExceeded {
                error.after_batch_read()
            } else {
                error
            }
        })?;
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
