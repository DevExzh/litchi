//! Paragraphs and runs of headers, footers and notes, by the document
//! character positions the reader gives them.

use super::super::node::{Item, Story};
use super::super::spec::{self, Kind};
use super::run::{Span, unsupported};
use super::{Assignment, Doc, Format, Nav, Node, PathArg, Result, WriteCommit, decoration, limit};
use crate::new_node::NewNode;
use crate::placement::Placement;
use crate::props::Props;
use crate::transaction::{LimitKind, SemanticLimits};
use crate::{Code, Error};
use litchi_core::selector::{Path, Predicate, Step};
use litchi_core::{FileFormat, Position};
use litchi_doc::body_text::{ParagraphValue, StoryParagraph};
use litchi_doc::{CpRange, Paragraph};

use super::BodyEdit as Edit;

fn error(code: Code, message: &'static str) -> Error {
    Error::new(code, message).with_format(FileFormat::Doc)
}

/// Name `key` in a refusal, so that the rest of a call can still apply.
pub(in crate::format::doc) fn named(error: Error, key: &str) -> Error {
    match error.code() {
        Code::UnsupportedCapability | Code::NotFound | Code::DocumentProtected => {
            unsupported(key, error.message())
        },
        _ => error,
    }
}

/// The error of new content that has no place at its position. A position
/// inside a field is no fault of the property `key`.
pub(in crate::format::doc) fn placed(error: litchi_doc::package::edit::Error, key: &str) -> Error {
    use litchi_doc::body_text::{Error as Body, Refusal};
    match error {
        litchi_doc::package::edit::Error::Body(Body::Refused(Refusal::ComplexField)) => {
            error.into()
        },
        _ => named(error.into(), key),
    }
}

pub(super) fn key_of<'a>(props: &'a Props<'_>, keep: impl Fn(&str) -> bool) -> &'a str {
    props
        .iter()
        .map(|(key, _)| key.as_str())
        .find(|key| keep(key))
        .unwrap_or("text")
}

fn formats_text(key: &str) -> bool {
    !key.eq_ignore_ascii_case("text")
        && !["align", "direction"]
            .iter()
            .any(|name| key.eq_ignore_ascii_case(name))
}

/// The paragraphs of a story without the mark that ends a header or footer.
pub(in crate::format::doc) fn content(paragraphs: &[Paragraph], header: bool) -> &[Paragraph] {
    match paragraphs.split_last() {
        Some((_, rest)) if header && !rest.is_empty() => rest,
        _ => paragraphs,
    }
}

fn range(paragraph: &Paragraph) -> Result<CpRange> {
    paragraph
        .cp_range()
        .ok_or_else(|| error(Code::UnsupportedCapability, "the DOC paragraph has no text"))
}

/// Add the fonts that `formats` name to the font table.
pub(in crate::format::doc) fn fonts(edit: &mut Edit, formats: &[Format]) -> Result<()> {
    let names: Vec<&str> = formats.iter().filter_map(Format::font_name).collect();
    if !names.is_empty() {
        edit.register_fonts(&names)?;
    }
    Ok(())
}

/// The run formatting of `props`, a character style first.
pub(in crate::format::doc) fn run_formats(doc: &Doc, props: &Props<'_>) -> Result<Vec<Format>> {
    let mut assignment = Assignment::parse(props, false)?;
    assignment.resolve_text_styles(doc, props)?;
    Ok(assignment.formats)
}

/// Stage run formatting on the runs of a paragraph that do not have it yet
/// and, with `mark`, on its paragraph mark.
pub(super) fn format(
    doc: &Doc,
    edit: &mut Edit,
    paragraph: &Paragraph,
    assignment: &Assignment,
    props: &Props<'_>,
    mark: bool,
) -> Result<()> {
    if assignment.formats.is_empty() {
        return Ok(());
    }
    fonts(edit, &assignment.formats)?;
    let reader = doc.reader()?;
    let end = range(paragraph)?.end();
    for format in &assignment.formats {
        let mut changed = paragraph.iter_runs().len() == 0;
        let result = (|| {
            for run in paragraph.iter_runs() {
                let Some(span) = run.cp_range() else { continue };
                if !format.matches_saved(reader, run)? {
                    assignment.stage_run(format, edit, Span::Story(span), run, props, false)?;
                    changed = true;
                }
            }
            if mark
                && changed
                && let Some(span) = CpRange::new(end - 1, end)
            {
                format.stage(edit, Span::Story(span), false)?;
            }
            Ok(())
        })();
        result.map_err(|e| named(e, key_of(props, formats_text)))?;
    }
    Ok(())
}

pub(super) fn layout(
    edit: &mut Edit,
    paragraph: &Paragraph,
    assignment: &Assignment,
    style: Option<u16>,
    props: &Props<'_>,
) -> Result<()> {
    if style.is_none()
        && (assignment.layout.is_empty()
            || ParagraphValue::matches_all(&assignment.layout, paragraph.properties()))
    {
        return Ok(());
    }
    edit.set_story_layout(range(paragraph)?, style, &assignment.layout)
        .map_err(|e| decoration::layout_error(e, props))
}

/// Keep the note reference and tracked deletions in their original pieces.
pub(super) fn replace(
    node: &Node<'_>,
    edit: &mut Edit,
    paragraph: &Paragraph,
    text: &str,
    props: &Props<'_>,
) -> Result<()> {
    let key = key_of(props, |k| k.eq_ignore_ascii_case("text"));
    let mut content = paragraph
        .content_cp_range()
        .ok_or_else(|| unsupported(key, "the DOC paragraph has no text"))?;
    let doc = node.doc;
    let raw = paragraph.text()?;
    let note = matches!(node.element_kind(), Kind::Footnote | Kind::Endnote);
    let tracked = doc.has_deletion(content);
    let body = if note || tracked {
        raw.trim_start_matches('\u{2}')
    } else {
        raw
    };
    if (!note || tracked)
        && body
            .chars()
            .any(|c| c.is_control() && !matches!(c, '\t' | '\n' | '\u{b}' | '\r'))
    {
        return Err(unsupported(
            key,
            "the DOC paragraph holds a field, a note or a drawing; set the text of one of its runs",
        ));
    }
    if body.len() != raw.len() {
        content = CpRange::new(
            content.start() + (raw.len() - body.len()) as u32,
            content.end(),
        )
        .ok_or_else(|| unsupported(key, "the DOC note has no text"))?;
    }
    if !tracked {
        return edit
            .replace_story_text(content, text)
            .map_err(|e| named(e.into(), key));
    }
    super::tracked::replace_visible(doc, content, text, &mut |start, end, value| {
        let span = CpRange::new(content.start() + start, content.start() + end)
            .ok_or_else(|| unsupported(key, "the DOC text has no stored range"))?;
        edit.replace_story_text(span, value)
            .map_err(|e| named(e.into(), key))
    })
}

fn is_story(kind: Kind) -> bool {
    matches!(
        kind,
        Kind::Header | Kind::Footer | Kind::Footnote | Kind::Endnote
    )
}

/// Whether `node` is a paragraph or run of a header, a footer or a note.
pub(in crate::format::doc) fn holds(node: &Node<'_>) -> bool {
    matches!(node.element_kind(), Kind::Paragraph | Kind::Run)
        && node.top_kind().is_some_and(is_story)
}

/// Whether `path` can select a paragraph or run of such a story.
pub(in crate::format::doc) fn names(path: &PathArg<'_>) -> bool {
    path.path().steps().first().is_some_and(|step| {
        ["header", "footer", "footnote", "endnote"]
            .iter()
            .any(|name| step.name().eq_ignore_ascii_case(name))
    })
}

fn list_refusal(props: &Props<'_>) -> Result<()> {
    match super::lists::key(props) {
        Some(key) => Err(unsupported(
            key,
            "DOC list assignments require ordinary body paragraphs",
        )),
        None => Ok(()),
    }
}

fn check_limits(props: &Props<'_>, limits: &SemanticLimits) -> Result<()> {
    limit(LimitKind::Operations, props.len(), limits.max_operations())?;
    let bytes = props.iter().fold(0usize, |n, (_, value)| {
        n.saturating_add(value.as_text().map_or(0, str::len))
    });
    limit(LimitKind::StagedBytes, bytes, limits.max_staged_bytes())
}

/// `set` on a paragraph or run of a story.
pub(in crate::format::doc) fn set(
    node: &Node<'_>,
    props: &Props<'_>,
    limits: &SemanticLimits,
) -> Result<WriteCommit> {
    let doc = node.doc;
    check_limits(props, limits)?;
    list_refusal(props)?;
    super::mark::refuse_story(doc, props)?;
    let mut assignment = Assignment::parse(props, false)?;
    if assignment.len() == 0 {
        return Err(error(
            Code::InvalidArgument,
            "a DOC write needs at least one property",
        ));
    }
    let mut edit = doc.native_edit(limits)?;
    if let Some(run) = node.run() {
        if !assignment.styles.is_empty() {
            assignment.run_style_alias(doc, props, false)?;
        }
        assignment.resolve_text_styles(doc, props)?;
        if !assignment.layout.is_empty() {
            return Err(unsupported(
                key_of(props, |key| {
                    !spec::RUN_PROPS
                        .iter()
                        .any(|spec| key.eq_ignore_ascii_case(spec.name))
                }),
                "a DOC run does not have this paragraph property",
            ));
        }
        let span = run
            .cp_range()
            .ok_or_else(|| error(Code::UnsupportedCapability, "the DOC run has no text"))?;
        fonts(&mut edit, &assignment.formats)?;
        let reader = doc.reader()?;
        let mut switched = false;
        for format in &assignment.formats {
            if switched || !format.matches_saved(reader, run)? {
                switched |= matches!(format, Format::Style(_));
                assignment
                    .stage_run(format, &mut edit, Span::Story(span), run, props, false)
                    .map_err(|e| named(e, key_of(props, formats_text)))?;
            }
        }
        if let Some(text) = &assignment.text
            && node.text()?.as_deref()
                != Some(litchi_doc::parts::text::display_text_breaks(text).as_ref())
        {
            edit.replace_story_text(span, text)
                .map_err(|e| named(e.into(), "text"))?;
        }
    } else {
        decoration::check_keys(props)?;
        assignment.paragraph_overrides();
        let style = assignment.resolve_text_styles(doc, props)?;
        let paragraph = node
            .native_paragraph()?
            .ok_or_else(|| error(Code::PathNotFound, "the DOC paragraph is gone"))?;
        let style = style.filter(|&istd| {
            paragraph.properties().style_index.unwrap_or(0) != istd
                || !ParagraphValue::matches_all(&assignment.layout, paragraph.properties())
        });
        layout(&mut edit, paragraph, &assignment, style, props)?;
        format(doc, &mut edit, paragraph, &assignment, props, false)?;
        if let Some(text) = &assignment.text
            && node.paragraph_text()?.as_deref()
                != Some(litchi_doc::parts::text::display_text_breaks(text).as_ref())
        {
            replace(node, &mut edit, paragraph, text, props)?;
        }
    }
    doc.publish(edit, props.len(), limits)
}

pub(in crate::format::doc) fn child_path(
    parent: &Node<'_>,
    name: &'static str,
    index: usize,
) -> Path<'static> {
    Path::from_steps(
        parent
            .path()
            .steps()
            .iter()
            .map(|step| step.to_step().into_owned())
            .chain([Step::new(name).with(Predicate::Index(Position::new(index)))]),
    )
}

impl Doc {
    /// `add` of a paragraph under a header, a footer or a note, or of a run
    /// under a paragraph of one; `None` for every other parent and kind.
    pub(in crate::format::doc) fn add_story_text(
        &self,
        parent: &Node<'_>,
        node: &NewNode<'_>,
        limits: &SemanticLimits,
    ) -> Result<Option<(WriteCommit, Path<'static>)>> {
        let kind = node.kind_name();
        let is = |names: [&str; 2]| names.iter().any(|name| kind.eq_ignore_ascii_case(name));
        let run = is(["r", "run"]);
        if !run && !is(["p", "paragraph"]) {
            return Ok(None);
        }
        let props = node.props();
        if run && parent.element_kind() == Kind::Paragraph && holds(parent) {
            check_limits(props, limits)?;
            return self.add_story_run(parent, node, limits).map(Some);
        }
        if run || !is_story(parent.element_kind()) {
            return Ok(None);
        }
        let Item::Story { story, .. } = parent.item() else {
            return Ok(None);
        };
        check_limits(props, limits)?;
        decoration::check_keys(props)?;
        list_refusal(props)?;
        super::mark::refuse_story(self, props)?;
        let paragraphs = content(
            story.paragraphs(),
            matches!(story.as_ref(), Story::HeaderFooter(_)),
        );
        let (index, after) = place(self, parent, paragraphs.len(), node.placement())?;
        let beside = paragraphs
            .get(index)
            .ok_or_else(|| error(Code::OutOfRange, "the DOC story has no such paragraph"))?;
        if !after && begins_with_mark(parent, beside)? {
            return Err(error(
                Code::InvalidArgument,
                "a DOC note begins with its mark; add the paragraph after the first one",
            ));
        }
        let mut assignment = Assignment::parse(props, false)?;
        assignment.default_underline();
        assignment.paragraph_overrides();
        let style = assignment.resolve_text_styles(self, props)?;
        let mut paragraph = StoryParagraph::default();
        paragraph.text = assignment.text.as_deref().unwrap_or_default();
        let characters: Vec<_> = assignment.formats.iter().map(|f| f.value(false)).collect();
        paragraph.characters = &characters;
        let beside = range(beside)?;
        let mut edit = self.native_edit(limits)?;
        fonts(&mut edit, &assignment.formats)?;
        let first = key_of(props, |_| true);
        edit.insert_story_paragraph(beside, after, &paragraph)
            .map_err(|e| named(e.into(), first))?;
        if style.is_some() || !assignment.layout.is_empty() {
            let start = if after { beside.end() } else { beside.start() };
            let units = paragraph.text.encode_utf16().count();
            let new = u32::try_from(units + 1)
                .ok()
                .and_then(|units| CpRange::new(start, start.checked_add(units)?))
                .ok_or_else(|| error(Code::InvalidValue, "the DOC text is too long"))?;
            edit.set_story_layout(new, style, &assignment.layout)
                .map_err(|e| decoration::layout_error(e, props))?;
        }
        let commit = self.publish(edit, 1, limits)?;
        let path = child_path(parent, "p", index + usize::from(after));
        Ok(Some((commit, path)))
    }

    fn add_story_run(
        &self,
        parent: &Node<'_>,
        node: &NewNode<'_>,
        limits: &SemanticLimits,
    ) -> Result<(WriteCommit, Path<'static>)> {
        let props = node.props();
        for (key, _) in props.iter() {
            if !spec::RUN_PROPS
                .iter()
                .any(|spec| spec.access.add && key.eq_ignore_ascii_case(spec.name))
            {
                return Err(unsupported(
                    key.as_str(),
                    "unsupported DOC run addition property",
                ));
            }
        }
        let mut assignment = Assignment::parse(props, false)?;
        assignment.run_style_alias(self, props, true)?;
        assignment.default_underline();
        assignment.resolve_text_styles(self, props)?;
        let text = assignment
            .text
            .as_deref()
            .filter(|text| !text.is_empty())
            .ok_or_else(|| super::invalid("an added DOC run needs non-empty text", "text"))?;
        let at = run_place(self, parent, node.placement())?;
        let units = u32::try_from(text.encode_utf16().count()).unwrap_or(u32::MAX);
        let (Some(empty), Some(new)) = (
            CpRange::new(at, at),
            at.checked_add(units).and_then(|end| CpRange::new(at, end)),
        ) else {
            return Err(error(Code::InvalidValue, "the DOC text is too long"));
        };
        let mut edit = self.native_edit(limits)?;
        fonts(&mut edit, &assignment.formats)?;
        edit.replace_story_text(empty, text)
            .map_err(|e| placed(e, "text"))?;
        for format in &assignment.formats {
            format
                .stage(&mut edit, Span::Story(new), false)
                .map_err(|e| named(e, key_of(props, formats_text)))?;
        }
        let commit = self.publish(edit, 1, limits)?;
        let path = saved_run(&commit.after, parent, new)?;
        Ok((commit, path))
    }
}

/// The path of the saved run that holds `range` of the paragraph `parent`.
/// Equal neighbours can join it.
pub(in crate::format::doc) fn saved_run(
    after: &Doc,
    parent: &Node<'_>,
    range: CpRange,
) -> Result<Path<'static>> {
    let path = Path::from_steps(parent.path().steps().iter().map(|step| step.to_step()));
    let saved = crate::path::resolve::get(&Nav::new(after), &PathArg::from(path))?;
    let index = saved
        .native_paragraph()?
        .and_then(|paragraph| {
            super::super::tracked::runs(paragraph).position(|run| {
                run.cp_range()
                    .is_some_and(|run| run.contains(range.start()))
            })
        })
        .ok_or_else(|| error(Code::InternalError, "the new DOC run is missing"))?;
    Ok(child_path(parent, "r", index))
}

/// Whether `paragraph`, in or under `node`, begins a note with its mark.
fn begins_with_mark(node: &Node<'_>, paragraph: &Paragraph) -> Result<bool> {
    Ok(
        matches!(node.top_kind(), Some(Kind::Footnote | Kind::Endnote))
            && paragraph.text()?.starts_with('\u{2}'),
    )
}

/// The paragraph a new one goes beside, and on which side.
fn place(
    doc: &Doc,
    parent: &Node<'_>,
    count: usize,
    placement: Option<&Placement<'_>>,
) -> Result<(usize, bool)> {
    let last = count.saturating_sub(1);
    Ok(match placement {
        None | Some(Placement::End) => (last, true),
        Some(Placement::Start) => (0, false),
        Some(Placement::Position(at)) if at.get() < count => (at.get(), false),
        Some(Placement::Position(_)) => (last, true),
        Some(Placement::Before(path) | Placement::After(path)) => {
            let sibling = crate::path::resolve::get(&Nav::new(doc), path)?;
            let same = sibling.element_kind() == Kind::Paragraph
                && matches!(sibling.path().steps().split_last(),
                    Some((_, rest)) if rest == parent.path().steps());
            if !same {
                return Err(error(
                    Code::InvalidArgument,
                    "a story paragraph goes beside a paragraph of the same story",
                ));
            }
            (
                sibling.own_position().map_or(0, Position::get).min(last),
                matches!(placement, Some(Placement::After(_))),
            )
        },
        Some(_) => {
            return Err(error(
                Code::UnsupportedCapability,
                "a story paragraph is placed at the start, the end, a position or beside a sibling",
            ));
        },
    })
}

/// Where a new run of the paragraph `parent` goes, as a document character
/// position. Any story. The mark that begins a note stays before it.
pub(in crate::format::doc) fn run_place(
    doc: &Doc,
    parent: &Node<'_>,
    placement: Option<&Placement<'_>>,
) -> Result<u32> {
    let paragraph = parent
        .native_paragraph()?
        .ok_or_else(|| error(Code::PathNotFound, "the DOC paragraph is gone"))?;
    let content = paragraph
        .content_cp_range()
        .ok_or_else(|| error(Code::UnsupportedCapability, "the DOC paragraph has no text"))?;
    let missing = || error(Code::OutOfRange, "DOC run position outside the paragraph");
    let at = match placement {
        None | Some(Placement::End) => content.end(),
        Some(Placement::Start) => content.start(),
        Some(Placement::Position(at))
            if at.get() == super::super::tracked::run_count(doc, paragraph) =>
        {
            content.end()
        },
        Some(Placement::Position(at)) => super::super::tracked::runs(paragraph)
            .nth(at.get())
            .and_then(litchi_doc::Run::cp_range)
            .ok_or_else(missing)?
            .start(),
        Some(Placement::Before(path) | Placement::After(path)) => {
            let sibling = crate::path::resolve::get(&Nav::new(doc), path)?;
            let range = sibling
                .run()
                .and_then(litchi_doc::Run::cp_range)
                .filter(|run| content.encloses(*run))
                .ok_or_else(|| {
                    error(
                        Code::UnsupportedType,
                        "place the element beside a run of its paragraph",
                    )
                })?;
            if matches!(placement, Some(Placement::Before(_))) {
                range.start()
            } else {
                range.end()
            }
        },
        Some(_) => return Err(missing()),
    };
    if at == content.start() && begins_with_mark(parent, paragraph)? {
        return Ok(at + 1);
    }
    Ok(at)
}

/// `remove` of a paragraph or run of a story.
pub(in crate::format::doc) fn remove(
    node: &Node<'_>,
    limits: &SemanticLimits,
) -> Result<WriteCommit> {
    limit(LimitKind::Operations, 1, limits.max_operations())?;
    let mut edit = node.doc.native_edit(limits)?;
    if let Some(span) = node.run().and_then(litchi_doc::Run::cp_range) {
        edit.replace_story_text(span, "").map_err(|e| {
            let e = Error::from(e);
            if e.code() == Code::UnsupportedCapability {
                return error(
                    Code::UnsupportedCapability,
                    "the DOC run holds a mark of a field, a note or a drawing",
                );
            }
            e
        })?;
    } else {
        let paragraph = node
            .native_paragraph()?
            .ok_or_else(|| error(Code::PathNotFound, "the DOC paragraph is gone"))?;
        edit.remove_story_paragraphs(range(paragraph)?)
            .map_err(|e| {
                let e = Error::from(e);
                if e.code() == Code::UnsupportedCapability {
                    return error(
                        Code::InvalidArgument,
                        "a DOC header, footer or note keeps at least one paragraph, and its last mark",
                    );
                }
                e
            })?;
    }
    node.doc.publish(edit, 1, limits)
}
