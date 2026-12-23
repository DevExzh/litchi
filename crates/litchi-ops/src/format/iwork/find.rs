//! One literal search over native iWork text storages and stored text cells.

use std::collections::HashSet;
use std::ops::Range;

use super::write::{Commit, LeafPatch, Patch, bound, finish_with_patch};
use super::{Iwork, Owner};
use crate::find::{Matcher, Spec};
use crate::transaction::{LimitKind, SemanticLimits};
use crate::{Code, Error, Result, TargetArg};

#[cfg(all(feature = "keynote", not(feature = "pages")))]
use litchi_keynote::slide::text::is_break;
#[cfg(feature = "pages")]
use litchi_pages::section::paragraphs::is_break;

/// One entry per selected node, using the tree's kind and leaf coordinates.
/// Paragraph searches also index the containing text to visit it only once.
pub(super) type Scope = HashSet<(u8, [u32; 4])>;

impl Iwork {
    pub(crate) fn find_replace(
        &self,
        target: &TargetArg<'_>,
        spec: &Spec<'_>,
        limits: &SemanticLimits,
    ) -> Result<(Commit, usize)> {
        if let Some((key, _)) = spec.format().iter().next() {
            return Err(Error::new(
                Code::UnsupportedProperty,
                "iWork find replaces text and preserves existing styles",
            )
            .with_property_wire(key.as_str().to_owned())
            .with_format(self.format()));
        }
        let mut search = Search {
            matcher: spec.matcher(),
            replacement: spec
                .replacement()
                .ok_or_else(|| Error::new(Code::MissingProperty, "a find needs a replacement"))?,
            count: 0,
            staged: 0,
            limits,
        };
        let commit = match self.owner() {
            #[cfg(feature = "pages")]
            Owner::Pages(package) => super::pages::find(self, package, target, &mut search),
            #[cfg(feature = "keynote")]
            Owner::Keynote(package) => super::keynote::find(self, package, target, &mut search),
            #[cfg(feature = "numbers")]
            Owner::Numbers(package) => super::numbers::find(self, package, target, &mut search),
        }
        .map_err(|error| error.with_format(self.format()))?;
        Ok((commit, search.count))
    }
}

pub(crate) struct Search<'a> {
    matcher: Matcher<'a>,
    replacement: &'a str,
    count: usize,
    staged: usize,
    pub(super) limits: &'a SemanticLimits,
}

pub(super) struct Change {
    pub(super) text: String,
    pub(super) spans: Vec<Range<usize>>,
}

// The native editors have distinct error and patch types. Keep the
// publication rule identical for each one, including whole-slot edits.
macro_rules! commit_text {
    ($chain:ident, $change:ident, $error:expr, $open:expr, $stage:ident $(, $span:expr)?) => {{
        let mut edit = $open.map_err($error)?;
        edit.$stage($($span,)? &$change.text).map_err($error)?;
        let commit = edit.commit_replacements(&$change.spans).map_err($error)?;
        $crate::format::iwork::find::reject_noop(commit.patch().is_noop())?;
        $chain.package = commit.into_package();
        $chain.changed = true;
    }};
}
pub(super) use commit_text;

/// Keep the typed native error and give users a location without quoting
/// the matched text.
#[cold]
pub(super) fn at(error: Error, location: std::fmt::Arguments<'_>) -> Error {
    let suggestion = format!("Check {location}. {}", error.message());
    error.with_suggestion(suggestion)
}

/// Only changed text reaches the native editors. Check each result before
/// releasing its intermediate archive. The unified patch already retains
/// both immutable endpoints for exact undo and redo.
pub(super) fn record(patches: &mut Vec<LeafPatch>) -> Result<()> {
    reject_noop(patches.last().is_none_or(LeafPatch::is_noop))?;
    patches.clear();
    Ok(())
}

pub(super) fn reject_noop(noop: bool) -> Result<()> {
    if noop {
        return Err(Error::new(
            Code::UnsupportedCapability,
            "a matched text could not be replaced",
        ));
    }
    Ok(())
}

// Share the UTF-16 counter across matches, gaps and storage fragments.
#[inline(never)]
fn units_in(text: &str) -> usize {
    text.encode_utf16().count()
}

impl Search<'_> {
    pub(super) fn finish(&self, file: &Iwork, owner: Owner, changed: bool) -> Result<Commit> {
        let patch = if changed {
            Patch::Replaced
        } else {
            Patch::Unchanged
        };
        finish_with_patch(file, owner, patch, 1, self.limits)
    }

    #[cfg(any(feature = "pages", feature = "keynote"))]
    pub(super) fn contains(&self, text: &str) -> bool {
        self.matcher.find_iter(text).next().is_some()
    }

    #[cfg(feature = "pages")]
    pub(super) fn fixed(&self, text: &str) -> Result<()> {
        if self.contains(text) {
            return Err(Error::new(
                Code::UnsupportedCapability,
                "a match touches text that cannot be edited in place",
            )
            .with_property_wire(crate::find::FIND));
        }
        Ok(())
    }

    /// Copy each gap once, translating the UTF-8 offsets to native UTF-16
    /// units as we go. Bound expansion before allocating the output.
    pub(super) fn rewrite(&mut self, source: &str) -> Result<Option<Change>> {
        Ok(self.plan(source, None, true)?.map(|(_, change)| change))
    }

    /// Cells and header slots require complete values. A text storage
    /// accepts a splice, so copy only the gaps between selected matches.
    #[inline(never)]
    fn plan(
        &mut self,
        source: &str,
        mut select: Option<&mut dyn FnMut(usize) -> bool>,
        whole: bool,
    ) -> Result<Option<(Range<usize>, Change)>> {
        let mut charge = |bytes: usize| {
            self.staged = self.staged.saturating_add(bytes);
            bound(
                LimitKind::StagedBytes,
                self.staged,
                self.limits.max_staged_bytes(),
            )
        };
        let mut text = String::new();
        let mut spans = Vec::<Range<usize>>::new();
        let mut first = 0;
        let mut start = 0;
        let mut cursor = 0;
        let mut units = 0;
        for found in self.matcher.find_iter(source) {
            if let Some(selected) = &mut select {
                if !selected(found.start) {
                    continue;
                }
                if !whole && spans.is_empty() {
                    first = found.start;
                    start = units_in(&source[..first]);
                    cursor = first;
                }
            }
            let gap = &source[cursor..found.start];
            charge(
                gap.len()
                    .saturating_add(self.replacement.len())
                    .saturating_add(size_of::<Range<usize>>()),
            )?;
            text.push_str(gap);
            text.push_str(self.replacement);
            units += units_in(gap);
            let end = units + units_in(&source[found.clone()]);
            spans.push(units..end);
            units = end;
            cursor = found.end;
        }
        if spans.is_empty() {
            return Ok(None);
        }
        if whole {
            charge(source.len() - cursor)?;
            text.push_str(&source[cursor..]);
            cursor = source.len();
        }
        self.count += spans.len();
        Ok((source[first..cursor] != text)
            .then_some((start..start + units, Change { text, spans })))
    }

    #[cfg(any(feature = "pages", feature = "keynote"))]
    pub(super) fn cell(&mut self, node: &super::Node<'_>) -> Result<Option<String>> {
        let value = node.item().text().unwrap_or_default();
        if node
            .item()
            .value("type")
            .and_then(crate::node::Value::as_str)
            == Some("text")
        {
            return Ok(self.rewrite(value)?.map(|change| change.text));
        }
        Ok(None)
    }
}

#[cfg(all(feature = "keynote", not(feature = "pages")))]
use litchi_keynote::TextSpan;
#[cfg(feature = "pages")]
use litchi_pages::TextSpan;

#[cfg(any(feature = "pages", feature = "keynote"))]
const LINE: u8 = 1;
#[cfg(any(feature = "pages", feature = "keynote"))]
const STORAGE: u8 = 0;

#[cfg(any(feature = "pages", feature = "keynote"))]
impl Search<'_> {
    /// Coalesce paragraph selectors by storage before opening an editor.
    /// Pages records (section, line), Keynote (slide, placeholder, line).
    #[inline(never)]
    pub(super) fn paragraphs(nodes: &mut Vec<super::Node<'_>>, position: usize) -> Scope {
        let mut groups = Scope::new();
        nodes.retain(|node| {
            if node.kind() != "paragraph" {
                return true;
            }
            let leaf = node.item().leaf();
            let slot = if position == 1 { 0 } else { leaf[1] };
            let owner = if position == 2 && leaf[3] != u32::MAX {
                leaf[3]
            } else {
                0
            };
            groups.insert((LINE, [leaf[0], slot, leaf[position], owner]));
            groups.insert((STORAGE, [leaf[0], slot, 0, owner]))
        });
        groups
    }

    #[cfg(feature = "keynote")]
    pub(super) fn shape(
        &mut self,
        source: &str,
        lines: Option<&Scope>,
        [slide, role, _, drawable]: [u32; 4],
    ) -> Result<Option<Change>> {
        let Some(lines) = lines else {
            return self.rewrite(source);
        };
        let mut line = 0;
        let mut scanned = 0;
        Ok(self
            .plan(
                source,
                Some(&mut |at| {
                    line += source[scanned..at].matches(is_break).count() as u32;
                    scanned = at;
                    lines.contains(&(LINE, [slide, role, line, drawable]))
                }),
                true,
            )?
            .map(|(_, change)| change))
    }

    /// Keep native attachment and note markers outside each splice. Publish
    /// in reverse order so every span uses the original storage coordinates.
    #[inline(never)]
    pub(super) fn storage(
        &mut self,
        text: &str,
        lines: Option<(&Scope, u32, u32)>,
    ) -> Result<Vec<(TextSpan, Change)>> {
        let mut start = 0;
        let mut line = 0;
        let mut edits = Vec::new();
        for part in text.split(['\u{fffc}', '\u{e}']) {
            let end = start + units_in(part);
            let mut scanned = 0;
            let change = self.plan(
                part,
                Some(&mut |at| {
                    let Some((scope, owner, slot)) = lines else {
                        return true;
                    };
                    line += part[scanned..at].matches(is_break).count();
                    scanned = at;
                    scope.contains(&(LINE, [owner, slot, line as u32, 0]))
                }),
                false,
            )?;
            if let Some((range, change)) = change {
                let span = TextSpan::from_utf16_indexes(start + range.start, start + range.end)
                    .map_err(|_| {
                        Error::new(
                            Code::LimitExceeded,
                            "text position exceeds the native limit",
                        )
                    })?;
                edits.push((span, change));
            }
            if lines.is_some() {
                line += part[scanned..].matches(is_break).count();
            }
            start = end + 1;
        }
        edits.reverse();
        Ok(edits)
    }
}
