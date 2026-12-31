//! A bulk command can report the revisions left for manual review. A
//! positional request or an API without diagnostics must remain atomic.

use super::{Code, Docx, Error, HashMap, Props, R, Result};
use litchi_docx::SemanticLimits;
use std::sync::Arc;

/// The join pass works on spliced XML. Carry the original offsets of
/// ordinary paragraph marks so an unsafe chain can be left intact.
pub(super) struct Trial {
    pub budget: usize,
    pub boxes: Vec<usize>,
    pub blocked: Vec<(usize, Error)>,
    pub collect: bool,
}

impl Trial {
    pub(super) fn new(budget: usize) -> Self {
        Self {
            budget,
            boxes: Vec::new(),
            blocked: Vec::new(),
            collect: false,
        }
    }
}

pub(super) struct Review<'a> {
    pub(super) doc: &'a Docx,
    pub(super) hidden: Vec<usize>,
    pub(super) boxes: bool,
    pub(super) all: bool,
    key: &'a str,
    warnings: Option<(&'a mut Vec<Error>, usize)>,
}

impl<'a> Review<'a> {
    pub(super) fn new(
        doc: &'a Docx,
        props: &'a Props<'_>,
        all: bool,
        warnings: Option<(&'a mut Vec<Error>, usize)>,
    ) -> Self {
        Self {
            doc,
            hidden: Vec::new(),
            boxes: false,
            key: props.iter().next().map_or("action", |(k, _)| k.as_str()),
            all,
            warnings,
        }
    }

    pub(super) fn apply(
        &mut self,
        before: &Arc<Vec<u8>>,
        limits: &SemanticLimits,
        mut selected: HashMap<usize, R>,
        accept: bool,
        budget: usize,
        part: &str,
    ) -> Result<Arc<Vec<u8>>> {
        let doc = self.doc;
        let mut trial = Trial::new(budget);
        let prepared = super::boxes::settle(
            self,
            before,
            limits,
            &mut selected,
            accept,
            &mut trial,
            part,
        )?;
        let before = &prepared.xml;
        if selected.is_empty() {
            return Ok(before.clone());
        }
        let plan = |selection: &HashMap<usize, R>, trial: &mut Trial| {
            trial.blocked.clear();
            doc.review_xml(before, limits, selection, accept, trial)
        };
        let original = match plan(&selected, &mut trial) {
            Err(e)
                if self.all
                    && self.warnings.is_some()
                    && e.code() == Code::UnsupportedCapability =>
            {
                e
            },
            result => return result,
        };
        // Probe disjoint groups on the immutable source. Never renumber the
        // input, splice the results of separate probes together or retry a
        // resource, protection or XML error as an unsupported revision.
        let mut records: Vec<_> = selected.iter().map(|(&at, &kind)| (at, kind)).collect();
        records.sort_unstable_by_key(|r| r.0);
        let mut failed = HashMap::new();
        // A whole series of inline revisions can share an unsupported
        // enclosing control. Identify all of them in one walk.
        blocked_wrappers(before, &records, &mut failed)?;
        let mut subset = HashMap::new();
        // Each failed partition can otherwise cost a full XML scan per
        // marker. One bad marker takes at most 40 probes at the reader's
        // hard limit of a million revisions. Never publish an arbitrary
        // prefix when too many interdependent changes defeat isolation.
        let mut remaining = 128usize;
        let mut unresolved = None;
        let mut pending = vec![(0..records.len(), original)];
        'isolate: while let Some((range, error)) = pending.pop() {
            if range.len() == 1 {
                failed.entry(records[range.start].0).or_insert(error);
                continue;
            }
            let middle = range.start + range.len() / 2;
            for half in [middle..range.end, range.start..middle] {
                subset.clear();
                subset.extend(
                    records[half.clone()]
                        .iter()
                        .copied()
                        .filter(|(at, _)| !failed.contains_key(at)),
                );
                if subset.is_empty() {
                    continue;
                }
                if remaining == 0 {
                    break 'isolate;
                }
                remaining -= 1;
                match plan(&subset, &mut trial) {
                    Ok(_) => {},
                    Err(e) if e.code() == Code::UnsupportedCapability => pending.push((half, e)),
                    Err(e) => return Err(e),
                }
            }
        }
        // Two individually safe joins can carry text across a boundary
        // together. Replan without the entire offending chain, never
        // joining results from independent probes.
        selected.retain(|at, _| !failed.contains_key(at));
        // On exhaustion, collect every blocked chain in one pass. Reserve
        // one recheck for the rest, and one for a story with unsafe moves.
        let mut rechecks = 2;
        let after = loop {
            if selected.is_empty() {
                break before.clone();
            }
            trial.collect = remaining == 0;
            match plan(&selected, &mut trial) {
                Ok(after) => break after,
                Err(error) if error.code() == Code::UnsupportedCapability => {
                    if trial.collect && rechecks > 0 {
                        rechecks -= 1;
                        if trial.blocked.is_empty() {
                            // A move is reviewed with its partner. Do not
                            // let an unisolated pair block ordinary joins.
                            let count = selected.len();
                            selected.retain(|_, kind| {
                                !matches!(
                                    kind,
                                    R::MoveFrom
                                        | R::MoveTo
                                        | R::ParagraphMarkMoveFrom
                                        | R::ParagraphMarkMoveTo
                                )
                            });
                            if count != selected.len() {
                                unresolved = Some(error);
                                continue;
                            }
                        }
                    } else if remaining == 0 {
                        trial.blocked.clear();
                    } else {
                        remaining -= 1;
                    }
                    if trial.blocked.is_empty() {
                        unresolved = Some(error);
                        selected.clear();
                        break before.clone();
                    }
                    for (at, reason) in trial.blocked.drain(..) {
                        selected.remove(&at);
                        failed.insert(at, reason);
                    }
                },
                Err(error) => return Err(error),
            }
        };
        for (i, (at, kind)) in records.iter().enumerate() {
            if !selected.contains_key(at)
                && let Some(error) = failed.get(at).or(unresolved.as_ref())
            {
                self.skipped(
                    &format!(
                        "{part} /revision[{}] ({kind}, position before the command)",
                        prepared.ordinals.get(at).copied().unwrap_or(i + 1)
                    ),
                    error.message(),
                );
            }
        }
        Ok(after)
    }

    pub(super) fn pending_box(&mut self, part: &str, number: usize, error: Error) -> Result<()> {
        let name = format!("{part} text box {number} (position before the command)");
        if self.warnings.is_none() {
            return Err(Error::new(
                Code::UnsupportedCapability,
                format!("Review {name} in Word. {}", error.message()),
            )
            .with_format(litchi_core::FileFormat::Docx)
            .with_property_wire(self.key)
            .optional_value());
        }
        self.pending(&name, error.message(), Code::UnsupportedCapability);
        Ok(())
    }

    pub(super) fn skipped(&mut self, part: &str, reason: &str) {
        self.pending(part, reason, Code::UnsupportedProperty);
    }

    fn pending(&mut self, part: &str, reason: &str, code: Code) {
        let Some((warnings, index)) = self.warnings.as_mut() else {
            return;
        };
        warnings.push(
            Error::new(code, format!("Left {part} for review in Word. {reason}"))
                .with_item(*index)
                .with_property_wire(self.key)
                .with_format(litchi_core::FileFormat::Docx),
        );
    }
}

fn blocked_wrappers(
    xml: &[u8],
    records: &[(usize, R)],
    failed: &mut HashMap<usize, Error>,
) -> Result<()> {
    use quick_xml::events::Event;
    let mut reader = quick_xml::NsReader::from_reader(xml);
    let origin = litchi_core::xml::ReaderOrigin::of(xml);
    let mut records = records;
    loop {
        match reader.read_event().map_err(super::bad_xml)? {
            Event::Start(tag) => {
                let (ns, name) = reader.resolver().resolve_element(tag.name());
                if matches!(name.as_ref(), b"fldSimple" | b"sdt" | b"sdtContent") && super::word(ns)
                {
                    let span = reader.read_to_end(tag.name()).map_err(super::bad_xml)?;
                    let start = origin
                        .offset(span.start)
                        .ok_or_else(|| super::unsupported("invalid control offset"))?;
                    let end = origin
                        .offset(span.end)
                        .ok_or_else(|| super::unsupported("invalid control end"))?;
                    records = &records[records.partition_point(|r| r.0 < start)..];
                    let (inside, rest) = records.split_at(records.partition_point(|r| r.0 < end));
                    records = rest;
                    // Word uses the paragraph marks in a tracked cell to
                    // restore its column. Keep these with the cell change.
                    let cell = inside
                        .iter()
                        .any(|r| matches!(r.1, R::CellInsert | R::CellDelete));
                    for &(at, kind) in inside {
                        if matches!(kind, R::Insert | R::Delete)
                            || cell
                                && matches!(
                                    kind,
                                    R::CellInsert
                                        | R::CellDelete
                                        | R::ParagraphMarkInsert
                                        | R::ParagraphMarkDelete
                                )
                        {
                            failed.insert(at, super::unsupported(if cell {
                                "the controlled cell and its paragraph marks must be reviewed together"
                            } else {
                                "the change is inside a field or content control"
                            }));
                        }
                    }
                }
            },
            Event::Eof => return Ok(()),
            _ => {},
        }
    }
}
