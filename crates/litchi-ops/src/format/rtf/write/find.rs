//! Literal replacement in the body and retained destinations. A document
//! search includes headers, footers and notes. A body search includes its
//! tables and text boxes. Only the matching runs change.

use std::iter::Peekable;

use litchi_core::{FileFormat, Position};
use litchi_rtf::BodyStoryEvent;
use litchi_rtf::edit::{DestinationText, RunTextReplacement, StoryId, TableTarget, TextLocation};
use litchi_rtf::text::Inline;

use super::super::{Kind, Nav, Node, Rtf, node::Item, parts};
use super::{Commit, native_edit, publish_format};
use crate::error::{Code, Error, Result};
use crate::find::Spec;
use crate::find::surface::{self, Run};
use crate::merge::{Options, Planner, Record, Summary};
use crate::path::navigate::{KindSet, Navigate};
use crate::target::TargetArg;
use crate::transaction::SemanticLimits;

#[derive(Clone, Copy, PartialOrd, Ord, PartialEq, Eq)]
enum Scope {
    Body(usize, Option<usize>),
    Table(TableTarget),
    Cell((usize, usize, usize), usize, Option<usize>),
    HeaderFooter(usize, usize),
    Note(usize),
    Shape(usize),
    Legacy(usize),
}

impl Scope {
    fn contains(scopes: &[Self], location: TextLocation) -> bool {
        let has = |s| scopes.binary_search(&s).is_ok();
        match location {
            TextLocation::Cell(key @ (t, r, c), pos) => {
                has(Self::Table(TableTarget::Table(t)))
                    || has(Self::Table(TableTarget::Row(t, r)))
                    || has(Self::Table(TableTarget::Cell(t, r, c)))
                    || pos.is_some_and(|(p, i)| {
                        has(Self::Cell(key, p, None)) || has(Self::Cell(key, p, Some(i)))
                    })
            },
            TextLocation::Story(StoryId::HeaderFooter(s, h)) => has(Self::HeaderFooter(s, h)),
            TextLocation::Story(StoryId::Note(i)) => has(Self::Note(i)),
            TextLocation::Shape(i) => has(Self::Shape(i)),
            TextLocation::Legacy(i) => has(Self::Legacy(i)),
            TextLocation::Drawing => false,
        }
    }
}

/// Body positions of deleted text. A deleted paragraph mark has no text.
fn body_deletions(package: &litchi_rtf::Package) -> Peekable<std::vec::IntoIter<usize>> {
    let raw = package.raw();
    let mut positions: Vec<_> = raw
        .body_story_events()
        .iter()
        .filter_map(|event| match event {
            BodyStoryEvent::RevisionDeletion(index) => raw.revisions().get(*index),
            _ => None,
        })
        .filter(|deletion| deletion.content.bytes().any(|b| b != b'\n'))
        .map(|deletion| deletion.position)
        .collect();
    positions.sort_unstable();
    positions.into_iter().peekable()
}

// A nested cell includes the runs of any tables below it. For a table
// or row, select its immediate cells and let the parser supply the ranges.
fn inner_cells(node: Node<'_>, ids: &mut Vec<usize>) {
    let Item::Nested(value, id) = node.item else {
        return;
    };
    if node.kind == Kind::Cell {
        ids.push(id);
    } else {
        for i in 0..value.count() {
            if let Some(child) = node.inner_child(value.child_kind(), i) {
                inner_cells(child, ids);
            }
        }
    }
}

impl Rtf {
    pub(crate) fn find_replace(
        &self,
        target: &TargetArg<'_>,
        spec: &Spec<'_>,
        limits: &SemanticLimits,
    ) -> Result<(Commit, usize)> {
        self.check_source()?;
        let result = self
            .find_inner(target, spec, limits)
            .map_err(|error| error.with_format(FileFormat::Rtf));
        self.check_source()?;
        result
    }

    fn find_inner(
        &self,
        target: &TargetArg<'_>,
        spec: &Spec<'_>,
        limits: &SemanticLimits,
    ) -> Result<(Commit, usize)> {
        self.admit_edit()?;
        let replacement = surface::text_only(
            spec,
            FileFormat::Rtf,
            "formatting the replacement needs a native RTF run split",
        )?;
        if let Some(path) = target.path()
            && super::story::within(path)
            && path.path().steps().len() > 1
        {
            return super::story::Stories::new(self)?.replace(path, spec, limits);
        }
        let nav = Nav::for_find(self);
        let mut root = false;
        let mut body = false;
        let mut scopes = Vec::new();
        let mut nested = Vec::new();
        let mut boxes = None;
        surface::each_target(&nav, target, |node: Node<'_>| {
            if !std::ptr::eq(node.doc, self) {
                return Err(Error::new(
                    Code::UnsupportedType,
                    "use a path inside the RTF header, footer or note for a scoped find",
                ));
            }
            let [_, t, r, c] = node.steps.positions;
            match node.item {
                Item::Bare if node.kind == Kind::Document => root = true,
                Item::Bare if node.kind == Kind::Body => body = true,
                Item::Paragraph(_) | Item::Run(_) if node.paragraph_position().is_some() => {
                    scopes.push(Scope::Body(t, node.run_position().map(Position::get)));
                },
                Item::Table { table, .. } => scopes.push(Scope::Table(TableTarget::Table(table))),
                Item::Row { table, row, .. } => {
                    scopes.push(Scope::Table(TableTarget::Row(table, row)))
                },
                Item::Cell {
                    table, row, cell, ..
                } => scopes.push(Scope::Table(TableTarget::Cell(table, row, cell))),
                Item::Nested(..) => inner_cells(node, &mut nested),
                Item::CellParagraph(_, p) => scopes.push(Scope::Cell((t, r, c), p, None)),
                Item::CellRun(_, p, i) => scopes.push(Scope::Cell((t, r, c), p, Some(i))),
                Item::Story { section, story, .. } => {
                    scopes.push(Scope::HeaderFooter(section, story))
                },
                Item::Note { index, .. } => scopes.push(Scope::Note(index)),
                Item::ShapeTextBox { .. } | Item::LegacyTextBox { .. } => {
                    let refs = boxes.get_or_insert_with(|| parts::text_boxes(self));
                    scopes.push(
                        match refs
                            .get(t)
                            .ok_or_else(|| Error::new(Code::PathNotFound, "missing RTF text box"))?
                        {
                            parts::TextBoxRef::Shape(i) => Scope::Shape(*i),
                            parts::TextBoxRef::Legacy(i) => Scope::Legacy(*i),
                        },
                    );
                },
                _ => {
                    return Err(Error::new(
                        Code::UnsupportedType,
                        "choose the document, body, a paragraph, run, table, row, cell, header, footer, note or text box for an RTF find",
                    ));
                },
            }
            Ok(())
        })?;
        litchi_core::private::sort_by_key(&mut scopes, |s| *s);
        let package = self.package();
        let mut runs = Vec::new();
        let mut keys = Vec::new();
        let mut group = 0;
        if root || body || matches!(scopes.first(), Some(Scope::Body(..))) {
            // Word finds no match across deleted text.
            let mut deletions = body_deletions(package);
            for (p, paragraph) in package.body().paragraphs().enumerate() {
                let all = root || body || scopes.binary_search(&Scope::Body(p, None)).is_ok();
                let mut at = paragraph.text_range().start;
                let body_runs = paragraph.inlines().filter_map(|inline| match inline {
                    Inline::Text(run) => {
                        let start = at;
                        at += run.text().len();
                        Some((start, run))
                    },
                    Inline::Break(_) => {
                        at += 1;
                        None
                    },
                    _ => None,
                });
                for (i, (start, run)) in body_runs.enumerate() {
                    while deletions.next_if(|position| *position <= start).is_some() {
                        group += 1;
                    }
                    let selected = all || scopes.binary_search(&Scope::Body(p, Some(i))).is_ok();
                    runs.push(Run::new(run.text(), group).scoped(selected));
                    keys.push((Position::new(p), Position::new(i)));
                }
                group += 1;
            }
        }
        let extended = !nested.is_empty()
            || root
            || body
            || scopes.last().is_some_and(|s| !matches!(s, Scope::Body(..)));
        let destinations = (extended
            && (!package.tables().is_empty()
                || !package.shapes().is_empty()
                || !package.raw().shape_groups().is_empty()
                || !package.raw().legacy_text_boxes().is_empty()
                || !package.notes().is_empty()
                || package
                    .sections()
                    .iter()
                    .any(|s| !s.headers_footers.is_empty())))
        .then(|| DestinationText::new(package))
        .transpose()?;
        if let Some(index) = &destinations {
            let mut inner = Vec::new();
            if !nested.is_empty() {
                inner.resize(index.runs().len(), false);
                for id in nested {
                    let range = index.nested_cell(&self.inner().target(id))?;
                    inner[range].fill(true);
                }
            }
            for (n, (location, g, text)) in index.runs().enumerate() {
                let selected = root
                    || body && !matches!(location, TextLocation::Story(_))
                    || inner.get(n) == Some(&true)
                    || Scope::contains(&scopes, location);
                runs.push(Run::new(text, group + g).scoped(selected));
            }
        }
        let (mut changes, matches) =
            surface::find(&runs, spec, replacement, FileFormat::Rtf, limits)?;
        let mut updates = Vec::new();
        let mut extra = Vec::new();
        // Equal text spanning several runs must not collapse their styling.
        for group in changes.chunk_by_mut(|a, b| runs[a.run].group == runs[b.run].group) {
            if group.len() > 1
                && group
                    .iter()
                    .flat_map(|c| runs[c.run].text.bytes())
                    .eq(group.iter().flat_map(|c| c.text.bytes()))
            {
                continue;
            }
            for change in group {
                let text = std::mem::take(&mut change.text);
                if let Some(&(p, i)) = keys.get(change.run) {
                    updates.push(RunTextReplacement::new(p, i, text));
                } else {
                    extra.push((change.run - keys.len(), text));
                }
            }
        }
        let commit = if let Some(index) = destinations.filter(|_| !extra.is_empty()) {
            let native =
                native_edit(self, limits)?.commit_substitutions(&index, &extra, &updates)?;
            publish_format(self, native, limits)?
        } else {
            self.commit_run_texts(&updates, limits)?
        };
        Ok((commit, matches))
    }

    fn commit_run_texts(
        &self,
        updates: &[RunTextReplacement],
        limits: &SemanticLimits,
    ) -> Result<Commit> {
        let mut edit = native_edit(self, limits)?;
        if !updates.is_empty() {
            edit.replace_body_run_texts(updates)?;
        }
        publish_format(self, edit.commit()?, limits)
    }

    /// Template merge: placeholders in every main-story paragraph,
    /// rewritten run by run so each run keeps its formatting; one native
    /// commit. `None` means nothing matched.
    pub(crate) fn merge(
        &self,
        record: &Record,
        options: &Options,
        limits: &SemanticLimits,
    ) -> Result<(Option<Commit>, Summary)> {
        self.check_source()?;
        let result = (|| {
            self.admit_edit()?;
            let nav = Nav::new(self);
            let root = nav.root()?;
            let mut runs: Vec<Run<'_>> = Vec::new();
            let mut keys: Vec<(Position, Position)> = Vec::new();
            let mut group = 0usize;
            for body in nav.children(&root, KindSet::of(Kind::Body))? {
                for paragraph in nav.children(&body?, KindSet::of(Kind::Paragraph))? {
                    let paragraph = paragraph?;
                    group += 1;
                    let Some(position) = paragraph.paragraph_position() else {
                        continue;
                    };
                    for run in nav.children(&paragraph, KindSet::of(Kind::Run))? {
                        let run = run?;
                        let Some(at) = run.run_position() else {
                            continue;
                        };
                        runs.push(Run::new(
                            run.text()?.unwrap_or_default().into_owned(),
                            group,
                        ));
                        keys.push((position, at));
                    }
                }
            }
            let mut planner = Planner::new(record, options, limits);
            let changes = surface::merge(&runs, &mut planner, false, FileFormat::Rtf, limits)?;
            let summary = planner.finish();
            if changes.is_empty() {
                return Ok((None, summary));
            }
            let updates: Vec<RunTextReplacement> = changes
                .into_iter()
                .map(|change| {
                    let (paragraph, run) = keys[change.run];
                    RunTextReplacement::new(paragraph, run, change.text)
                })
                .collect();
            Ok((Some(self.commit_run_texts(&updates, limits)?), summary))
        })()
        .map_err(|error: Error| error.with_format(FileFormat::Rtf));
        self.check_source()?;
        result
    }
}
