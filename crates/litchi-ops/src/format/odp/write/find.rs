//! ODP find/replace and template merge over the shared text surface
//! (`crate::find::surface`).
//!
//! The leaf scene lists every story: a drawing object's text (group members
//! included), each table cell's text and each notes page's objects. A
//! paragraph's runs are one group; a hyperlink is a group of its own and a
//! field a boundary that is not searched. The edit surface and writer
//! index the same segments of character data and ODF controls. Matches
//! keep the style of their first character, even in split hyperlinks.
//!
//! Scope: the presentation searches every slide and notes page (OfficeCLI's
//! root fan-out); a slide its objects; an object, table, row, cell,
//! paragraph or run what lies inside it; a notes node its notes page.

use std::{ops::Range, rc::Rc};

use litchi_core::FileFormat;
use litchi_odp::scene::{Change, Object, ObjectRef, RunKind, Scene, Scope, Story, StoryRef};

use super::super::node::{Item, Node};
use super::super::{Nav, Odp};
use super::{WriteCommit, commit_changes};
use crate::error::{Code, Error, Result};
use crate::find::Spec;
use crate::find::surface::{self, Run};
use crate::merge::{Options, Planner, Record, Summary};
use crate::target::TargetArg;
use crate::transaction::SemanticLimits;

/// Where a surface run lives.
struct Key {
    story: Rc<StoryRef>,
    paragraph: usize,
    run: usize,
    piece: usize,
    literal: bool,
    edges: (bool, bool),
    paragraph_start: usize,
    link: bool,
}

impl Key {
    fn change(&self, text: String) -> Change {
        Change::SetLinkPiece {
            story: (*self.story).clone(),
            paragraph: self.paragraph,
            run: self.run,
            piece: self.piece,
            text,
        }
    }
}

fn edits(runs: &[Run<'_>], keys: &[Key], changes: Vec<surface::Change>) -> Vec<Change> {
    if changes.is_empty() {
        return Vec::new();
    }
    let mut out = Vec::with_capacity(changes.len());
    let mut changed = vec![None; keys.len()];
    for change in changes {
        changed[change.run] = Some(change.text);
    }
    let mut first = 0;
    for paragraph in keys.chunk_by(|a, b| a.paragraph_start == b.paragraph_start) {
        let end = first + paragraph.len();
        // The matcher may distribute equal text differently across a
        // reference or control. Leave its original spelling untouched.
        let before = runs[first..end].iter().flat_map(|r| r.text.bytes());
        let after =
            (first..end).flat_map(|i| changed[i].as_deref().unwrap_or(&runs[i].text).bytes());
        if changed[first..end].iter().any(Option::is_some) && !before.eq(after) {
            let last =
                (first..end).rfind(|&i| !changed[i].as_deref().unwrap_or(&runs[i].text).is_empty());
            let mut leading = true;
            let mut after_literal = false;
            let mut consumed = false;
            let mut adjacent_edit = false;
            for i in first..end {
                let key = &keys[i];
                // A mixed CDATA section is replaced as one source range.
                // Remove a folded prefix when the gap it shared was consumed,
                // and protect an edge space that would disappear after the edit.
                let (left, right) = key.edges;
                let original = &runs[i].text;
                if changed[i].is_none()
                    && ((left
                        && (consumed || ((leading || after_literal) && original.starts_with(' '))))
                        || (right && Some(i) == last && original.ends_with(' ')))
                {
                    changed[i] = Some(original.to_string());
                }
                if let Some(text) = changed[i].take() {
                    if !text.is_empty() {
                        leading = false;
                        after_literal = false;
                    }
                    consumed = key.literal || right;
                    adjacent_edit = true;
                    out.push(key.change(text));
                } else if key.literal && runs[i].text.is_empty() {
                    // An XML space can cover source bytes in several spans.
                    // Impress also renders a redundant prefix inside a link.
                    if consumed || (adjacent_edit && after_literal && key.link && keys[i - 1].link)
                    {
                        out.push(key.change(String::new()));
                    }
                } else if !runs[i].text.is_empty() {
                    // Only promote an unmatched literal if its new neighbours
                    // would swallow it at an edge or beside another literal.
                    consumed = key.literal && (leading || after_literal || Some(i) == last);
                    if consumed {
                        out.push(key.change(" ".into()));
                    }
                    adjacent_edit &= key.literal;
                    after_literal =
                        (key.literal && !consumed) || (right && original.ends_with(' '));
                    leading = false;
                }
            }
        }
        first = end;
    }
    out
}

/// Find and replace text below `target`.
pub(crate) fn find_replace(
    file: &Odp,
    target: &TargetArg<'_>,
    spec: &Spec<'_>,
    limits: &SemanticLimits,
) -> Result<(WriteCommit, usize)> {
    file.check_source()?;
    let result = (|| {
        let replacement = surface::text_only(
            spec,
            FileFormat::Odp,
            "the leaf rewrites whole runs and cannot split one at a match",
        )?;
        file.admit_edit()?;
        let content = file.content_xml()?;
        let scene = &Scene::parse_for_find(content).map_err(super::super::core_error)?;
        let mut every = false;
        let mut ranges: Vec<Range<usize>> = Vec::new();
        surface::each_target(Nav::new(file), target, |node: Node<'_>| {
            match scope_range(scene, node.item())? {
                None => every = true,
                Some(range) => ranges.push(range),
            }
            Ok(())
        })?;
        let matcher = spec.matcher();
        let mut inline = Vec::new();
        let mut found = 0;
        let mut bytes = 0usize;
        let mut visit = |p: &litchi_odp::scene::Paragraph, at: &StoryRef, index: usize| {
            if !p
                .runs()
                .iter()
                .any(|r| r.kind() == RunKind::Span && !r.accepts_link_edit())
                && !matcher.find_iter(p.text()).any(|r| p.crosses_inline(&r))
            {
                return false;
            }
            let mut hits = Vec::new();
            for r in matcher.find_iter(p.text()) {
                found += 1;
                if &p.text()[r.clone()] == replacement {
                    continue;
                }
                bytes = bytes.saturating_add(replacement.len() + size_of::<Range<usize>>());
                if bytes > limits.max_staged_bytes() {
                    break;
                }
                hits.push(r);
            }
            if !hits.is_empty() {
                inline.push(Change::ReplaceInline {
                    story: at.clone(),
                    paragraph: Some(index),
                    text: replacement.to_owned(),
                    matches: hits,
                });
            }
            true
        };
        let (runs, keys) = surface_of(
            scene,
            content,
            (!every).then_some(ranges.as_slice()),
            Some(&mut visit),
        );
        super::bound(
            super::LimitKind::StagedBytes,
            bytes,
            limits.max_staged_bytes(),
        )?;
        let (changes, matches) = surface::find(&runs, spec, replacement, FileFormat::Odp, limits)?;
        let mut changes = edits(&runs, &keys, changes);
        changes.append(&mut inline);
        Ok((commit_changes(file, &changes, limits)?, matches + found))
    })()
    .map_err(|error: Error| error.with_format(FileFormat::Odp));
    file.check_source()?;
    result
}

/// Fill `record` into every story. `None` means nothing matched.
pub(crate) fn merge(
    file: &Odp,
    record: &Record,
    options: &Options,
    limits: &SemanticLimits,
) -> Result<(Option<WriteCommit>, Summary)> {
    file.check_source()?;
    let result = (|| {
        file.admit_edit()?;
        let content = file.content_xml()?;
        let scene = &Scene::parse_for_find(content).map_err(super::super::core_error)?;
        let (runs, keys) = surface_of(scene, content, None, None);
        let mut planner = Planner::new(record, options, limits);
        let changes = surface::merge(&runs, &mut planner, true, FileFormat::Odp, limits)?;
        let summary = planner.finish();
        if changes.is_empty() {
            return Ok((None, summary));
        }
        let changes = edits(&runs, &keys, changes);
        Ok((Some(commit_changes(file, &changes, limits)?), summary))
    })()
    .map_err(|error: Error| error.with_format(FileFormat::Odp));
    file.check_source()?;
    result
}

/// The `content.xml` bytes a target covers; `None` for the presentation.
fn scope_range(scene: &Scene, item: &Item) -> Result<Option<Range<usize>>> {
    let missing = || Error::new(Code::PathNotFound, "the ODP find target vanished");
    let story = |story: &StoryRef| -> Result<&Story> { scene.story(story).ok_or_else(missing) };
    Ok(Some(match item {
        Item::Presentation => return Ok(None),
        Item::Slide(page) => scene.page(*page).ok_or_else(missing)?.range(),
        Item::Object(object, _) => scene.object(object).ok_or_else(missing)?.range(),
        Item::Notes(page) => scene
            .page(*page)
            .and_then(|page| page.notes())
            .ok_or_else(missing)?
            .range(),
        Item::Paragraph(at, paragraph) => story(at)?
            .paragraphs()
            .get(*paragraph)
            .ok_or_else(missing)?
            .range(),
        Item::Run(at, paragraph, run) => story(at)?
            .paragraphs()
            .get(*paragraph)
            .and_then(|paragraph| paragraph.runs().get(*run))
            .ok_or_else(missing)?
            .range(),
        Item::Row(object, row) => scene
            .object(object)
            .and_then(Object::table)
            .and_then(|table| table.rows().get(*row))
            .ok_or_else(missing)?
            .range(),
        Item::Cell(object, row, cell) => scene
            .object(object)
            .and_then(Object::table)
            .and_then(|table| table.rows().get(*row))
            .and_then(|row| row.cells().get(*cell))
            .ok_or_else(missing)?
            .range(),
        Item::RunLink(at, paragraph, run) => story(at)?
            .paragraphs()
            .get(*paragraph)
            .and_then(|paragraph| paragraph.runs().get(*run))
            .ok_or_else(missing)?
            .range(),
        Item::ShapeLink(object) => scene.object(object).ok_or_else(missing)?.range(),
        Item::Comment(_)
        | Item::Master(_)
        | Item::Layout(_)
        | Item::LineBreak(..)
        | Item::Column(..)
        | Item::Series(..)
        | Item::Axis(..) => {
            return Err(Error::new(
                Code::UnsupportedType,
                "an ODP find searches slides, their objects and notes",
            )
            .with_suggestion("target the presentation, a slide, an object or a notes page"));
        },
    }))
}

type Visit<'a> = dyn FnMut(&litchi_odp::scene::Paragraph, &StoryRef, usize) -> bool + 'a;

/// Every story's runs in document order (slides, then each slide's notes
/// page), scoped by `ranges` (`None`: everything).
fn surface_of<'s, 'a>(
    scene: &'s Scene,
    content: &str,
    ranges: Option<&'a [Range<usize>]>,
    visit: Option<&'a mut Visit<'a>>,
) -> (Vec<Run<'s>>, Vec<Key>) {
    let mut out = Surface {
        scene,
        content,
        ranges,
        visit,
        runs: Vec::new(),
        keys: Vec::new(),
        group: 0,
    };
    for (index, page) in scene.pages().iter().enumerate() {
        for (position, object) in page.objects().iter().enumerate() {
            out.object(object, ObjectRef::new(index, position));
        }
        if let Some(notes) = page.notes() {
            for (position, object) in notes.objects().iter().enumerate() {
                out.object(
                    object,
                    ObjectRef {
                        page: index,
                        scope: Scope::Notes,
                        path: vec![position],
                    },
                );
            }
        }
    }
    (out.runs, out.keys)
}

struct Surface<'s, 'c, 'r> {
    content: &'c str,
    scene: &'s Scene,
    ranges: Option<&'r [Range<usize>]>,
    visit: Option<&'r mut Visit<'r>>,
    runs: Vec<Run<'s>>,
    keys: Vec<Key>,
    group: usize,
}

impl<'s> Surface<'s, '_, '_> {
    fn object(&mut self, object: &'s Object, at: ObjectRef) {
        if let Some(story) = object.story() {
            self.story(story, &StoryRef::object(at.clone()));
        }
        if let Some(table) = object.table() {
            for (row_index, row) in table.rows().iter().enumerate() {
                for (cell_index, cell) in row.cells().iter().enumerate() {
                    if cell.is_covered() {
                        continue;
                    }
                    self.story(
                        cell.story(),
                        &StoryRef {
                            object: at.clone(),
                            cell: Some((row_index, cell_index)),
                        },
                    );
                }
            }
        }
        for (position, child) in object.children().iter().enumerate() {
            let mut path = at.path.clone();
            path.push(position);
            self.object(
                child,
                ObjectRef {
                    page: at.page,
                    scope: at.scope,
                    path,
                },
            );
        }
    }

    fn story(&mut self, story: &'s Story, at: &StoryRef) {
        let at = Rc::new(at.clone());
        for (index, paragraph) in story.paragraphs().iter().enumerate() {
            let range = paragraph.range();
            if let Some(ranges) = self.ranges
                && !ranges
                    .iter()
                    .any(|scope| scope.start < range.end && range.start < scope.end)
            {
                continue;
            }
            if paragraph.rich_text()
                && let Some(visit) = &mut self.visit
                && self.ranges.is_none_or(|rs| {
                    rs.iter()
                        .any(|r| r.start <= range.start && r.end >= range.end)
                })
                && visit(paragraph, &at, index)
            {
                continue;
            }
            self.group += 1;
            // Impress can split one link into sibling runs with the same
            // target, sometimes with a separate span for explicit spaces.
            let mut previous_link = None;
            for (position, run) in paragraph.runs().iter().enumerate() {
                let own = run.range();
                let (editable, alone) = match run.kind() {
                    RunKind::Text => (true, false),
                    RunKind::Span => (inner(self.content, &own).is_some_and(text_only), false),
                    // A link can span several pieces separated by ODF whitespace.
                    // The scanner checked their children and common target.
                    RunKind::Link => (run.accepts_link_edit(), true),
                    // Fields provide whitespace context but form a
                    // separate, unsearchable group.
                    _ => (false, true),
                };
                if alone {
                    if let Some((href, group, after)) = previous_link
                        && editable
                        && run.href() == Some(href)
                    {
                        for gap in &mut self.runs[after..] {
                            gap.group = group;
                        }
                        self.group = group;
                    } else {
                        self.group += 1;
                    }
                } else if !editable || !run.text().trim().is_empty() {
                    previous_link = None;
                }
                let scoped = run.kind() != RunKind::Field
                    && self.ranges.is_none_or(|ranges| {
                        ranges
                            .iter()
                            .any(|scope| scope.start <= own.start && own.end <= scope.end)
                    });
                for (piece, (range, literal, edges)) in
                    self.scene.inline_boundaries(run).enumerate()
                {
                    let text = &paragraph.text()[range];
                    self.runs
                        .push(Run::new(text, self.group).scoped(scoped).editable(editable));
                    self.keys.push(Key {
                        story: at.clone(),
                        paragraph: index,
                        run: position,
                        piece,
                        literal: literal && editable,
                        edges: if editable { edges } else { (false, false) },
                        paragraph_start: paragraph.range().start,
                        link: alone,
                    });
                }
                if alone {
                    previous_link = run
                        .href()
                        .filter(|_| editable)
                        .map(|href| (href, self.group, self.runs.len()));
                    self.group += 1;
                }
            }
        }
    }
}

// CDATA is character data even when its payload looks like an element.
fn text_only(mut content: &str) -> bool {
    while let Some((before, section)) = content.split_once("<![CDATA[") {
        let Some((_, tail)) = section.split_once("]]>") else {
            return false;
        };
        if !surface::odf_text_only(before) {
            return false;
        }
        content = tail;
    }
    surface::odf_text_only(content)
}

/// The markup between an element's start and end tags.
fn inner<'c>(content: &'c str, range: &Range<usize>) -> Option<&'c str> {
    let element = content.get(range.clone())?;
    if element.ends_with("/>") && element.matches('<').count() == 1 {
        return Some("");
    }
    let start = element.find('>')? + 1;
    let end = element.rfind('<')?;
    element.get(start..end.max(start))
}
