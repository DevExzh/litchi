//! Package-aware DOCX inline projection built on typed source-order APIs,
//! over the `view::document` elements, reporting
//! the typed [`Error`].

use std::borrow::Cow;
use std::collections::{BTreeMap, HashMap, HashSet};
#[cfg(feature = "markdown-equations")]
use std::rc::Rc;

use litchi_markdown::{MarkdownOptions, escape};

use super::inline::{ImageBudget, NoteKey, PackageImage};
use super::writer::MarkdownWriter;
use super::{allocation, invariant, unrepresentable};
use crate::view::document::{DocumentElement, Paragraph};
use crate::{Code, Error, Result};

#[derive(Clone, Debug)]
pub(super) struct Link {
    pub(super) start_run: usize,
    pub(super) end_run: usize,
    pub(super) destination: String,
    pub(super) title: Option<String>,
}

#[derive(Clone, Debug)]
pub(super) enum RunProjection<'p> {
    Ordinary,
    Note(NoteKey),
    /// A run whose text the writer builds piece by piece: it holds a page
    /// or column break, an object, a symbol or a positional tab.
    Pieces(Vec<RunPiece<'p>>),
    /// A run of a tracked deletion, which the document no longer shows.
    Deleted,
}

/// One piece of a [`RunProjection::Pieces`] run.
#[derive(Clone, Debug)]
pub(super) enum RunPiece<'p> {
    Image(Box<PackageImage<'p>>),
    /// Resolved only after fields have hidden their instruction runs.
    #[cfg(feature = "markdown-equations")]
    Pending(Box<litchi_docx::object::EmbeddedObject>),
    #[cfg(feature = "markdown-equations")]
    Math(Rc<str>, Option<Box<PackageImage<'p>>>),
    /// Shown text, with the run's formatting.
    Text(String),
    /// Office Math inside a run, between any surrounding text pieces.
    Omml(String),
    /// A page or column break: the paragraph's text continues in a new
    /// Markdown paragraph.
    ParagraphBreak,
    /// Where a complex field ends, while the paragraph's fields are read.
    /// No projection the writer receives holds it.
    FieldEnd,
}

#[derive(Clone, Debug)]
pub(super) struct ParagraphProjection<'p> {
    pub(super) runs: Vec<RunProjection<'p>>,
    pub(super) links: Vec<Link>,
    pub(super) omitted: bool,
    /// The paragraph's inline equations (`m:oMath` children beside its
    /// runs or inside a hyperlink).
    pub(super) equations: Vec<Equation>,
}

/// An inline equation of a projected paragraph.
#[derive(Clone, Debug)]
pub(super) struct Equation {
    /// The number of the paragraph's projected runs before it.
    pub(super) before: usize,
    /// The start of the enclosing link, if any.
    link_start: Option<usize>,
    pub(super) omml: String,
}

/// The same ordered inline content feeds the paragraph and table writers.
pub(super) enum Item<'a> {
    Run(usize),
    Text(usize, &'a str),
    Break,
    Open(&'a Link),
    Close(&'a Link),
    Omml(&'a str),
    #[cfg(feature = "markdown-equations")]
    Math(&'a Rc<str>),
    Image(&'a PackageImage<'a>),
    Note(NoteKey),
}

impl ParagraphProjection<'_> {
    pub(super) fn visit(&self, emit: &mut dyn FnMut(Item<'_>) -> Result<()>) -> Result<()> {
        let mut links = self.links.iter().peekable();
        let mut equations = self.equations.iter().peekable();
        for index in 0..=self.runs.len() {
            while let Some(eq) =
                equations.next_if(|eq| eq.before == index && eq.link_start.is_none())
            {
                emit(Item::Omml(&eq.omml))?;
            }
            // Empty links share a boundary with one another or the next
            // nonempty link, even after the paragraph's last run.
            while let Some(link) =
                links.next_if(|link| link.start_run == index && link.end_run == index)
            {
                emit(Item::Open(link))?;
                emit(Item::Close(link))?;
            }
            let Some(run) = self.runs.get(index) else {
                break;
            };
            if let Some(link) = links.peek().filter(|link| link.start_run == index) {
                emit(Item::Open(link))?;
            }
            while let Some(eq) =
                equations.next_if(|eq| eq.before == index && eq.link_start.is_some())
            {
                emit(Item::Omml(&eq.omml))?;
            }
            match run {
                RunProjection::Ordinary => emit(Item::Run(index))?,
                RunProjection::Deleted => {},
                RunProjection::Note(key) => emit(Item::Note(*key))?,
                RunProjection::Pieces(pieces) => {
                    for piece in pieces {
                        match piece {
                            RunPiece::Text(text) => emit(Item::Text(index, text))?,
                            RunPiece::Omml(omml) => emit(Item::Omml(omml))?,
                            RunPiece::ParagraphBreak => emit(Item::Break)?,
                            RunPiece::FieldEnd => {},
                            RunPiece::Image(image) => emit(Item::Image(image))?,
                            #[cfg(feature = "markdown-equations")]
                            RunPiece::Math(latex, image) => {
                                emit(Item::Math(latex))?;
                                if let Some(image) = image {
                                    emit(Item::Image(image))?;
                                }
                            },
                            #[cfg(feature = "markdown-equations")]
                            RunPiece::Pending(_) => {
                                return Err(invariant("unresolved DOCX equation"));
                            },
                        }
                    }
                },
            }
            if let Some(link) =
                links.next_if(|link| link.end_run == index + 1 && link.start_run < link.end_run)
            {
                // Equations that start the next link can have the same run index.
                while let Some(eq) = equations.next_if(|eq| {
                    eq.before == link.end_run && eq.link_start == Some(link.start_run)
                }) {
                    emit(Item::Omml(&eq.omml))?;
                }
                emit(Item::Close(link))?;
            }
        }
        if links.next().is_some() || equations.next().is_some() {
            return Err(invariant(
                "the DOCX inline projection is not aligned with the paragraph runs",
            ));
        }
        Ok(())
    }

    pub(super) fn has_non_text_content(&self) -> bool {
        !self.links.is_empty()
            || !self.equations.is_empty()
            || self
                .runs
                .iter()
                .any(|run| !matches!(run, RunProjection::Ordinary))
    }
}

pub(super) struct Bundle<'p, 'b> {
    pub(super) package: PackageContext<'p, 'b>,
    pub(super) paragraphs: Vec<Option<ParagraphProjection<'p>>>,
    /// The paragraphs of each referenced note, in reference order, with
    /// their projections.
    notes: Vec<(
        NoteKey,
        Vec<(litchi_docx::Paragraph, ParagraphProjection<'p>)>,
    )>,
}

/// The package a paragraph's runs resolve their images and links in.
#[derive(Clone, Copy)]
pub(super) struct PackageContext<'p, 'b> {
    relationships: &'p litchi_opc::rel::Relationships,
    opc: &'p litchi_opc::OpcPackage,
    images: &'b ImageBudget,
    in_cell: bool,
}

impl<'p> PackageContext<'p, '_> {
    pub(super) fn omit_empty(self) -> bool {
        self.images.export.is_some_and(|export| export.omit_empty)
    }

    pub(super) fn runless_link_relationships(self) -> Option<&'p litchi_opc::rel::Relationships> {
        self.images
            .export
            .filter(|e| !e.omit_empty)
            .map(|_| self.relationships)
    }
}

impl<'p, 'b> Bundle<'p, 'b> {
    #[allow(
        unreachable_patterns,
        reason = "DOCX is the only paragraph variant in a docx-only feature build"
    )]
    pub(super) fn build(
        elements: &[DocumentElement],
        document: &'p litchi_docx::Document,
        images: &'b ImageBudget,
    ) -> Result<Self> {
        let opc = document.opc_package();
        let main_part = opc.main_document_part()?;
        let package = PackageContext {
            in_cell: false,
            relationships: main_part.rels(),
            opc,
            images,
        };
        let mut paragraphs = Vec::new();
        paragraphs
            .try_reserve_exact(elements.len())
            .map_err(|source| allocation("Markdown DOCX inline projection", source))?;
        let mut used_notes = Vec::new();

        let mut continuing = None;
        for element in elements {
            let projection = match element {
                DocumentElement::Paragraph(paragraph) => match paragraph.as_ref() {
                    Paragraph::Docx(paragraph) => {
                        let projection = project_paragraph(paragraph, &package, &mut continuing)?;
                        for run in &projection.runs {
                            if let RunProjection::Note(key) = run
                                && !used_notes.contains(key)
                            {
                                used_notes.push(*key);
                            }
                        }
                        Some(projection)
                    },
                    _ => None,
                },
                _ => None,
            };
            if projection.is_none() && continuing.is_some() {
                return Err(unfinished_link());
            }
            paragraphs.push(projection);
        }
        if continuing.is_some() {
            return Err(unfinished_link());
        }

        let mut notes = Vec::new();
        if !used_notes.is_empty() {
            let mut defined = BTreeMap::new();
            for note in document.footnotes()? {
                defined.insert(NoteKey::Footnote(note.id()), note);
            }
            for note in document.endnotes()? {
                defined.insert(NoteKey::Endnote(note.id()), note);
            }
            let footnotes = note_part(
                opc,
                main_part,
                litchi_opc::constants::relationship_type::FOOTNOTES,
            )?;
            let endnotes = note_part(
                opc,
                main_part,
                litchi_opc::constants::relationship_type::ENDNOTES,
            )?;
            for key in used_notes {
                let note = defined.remove(&key).ok_or_else(|| missing_note(key))?;
                let part = match key {
                    NoteKey::Footnote(_) => footnotes,
                    NoteKey::Endnote(_) => endnotes,
                }
                .ok_or_else(|| missing_note(key))?;
                let package = PackageContext {
                    relationships: part.rels(),
                    ..package
                };
                let mut projected = Vec::new();
                let mut note_link = None;
                for paragraph in note.paragraphs()? {
                    let projection = project_paragraph(&paragraph, &package, &mut note_link)?;
                    if projection
                        .runs
                        .iter()
                        .any(|run| matches!(run, RunProjection::Note(_)))
                    {
                        return Err(unrepresentable(
                            "Markdown export cannot place a DOCX note reference inside a note",
                        ));
                    }
                    projected.push((paragraph, projection));
                }
                if note_link.is_some() {
                    return Err(unfinished_link());
                }
                if projected.is_empty() {
                    return Err(unrepresentable(format!(
                        "DOCX {} has no paragraph content for Markdown",
                        key.label()
                    )));
                }
                notes.push((key, projected));
            }
        }

        Ok(Self {
            package,
            paragraphs,
            notes,
        })
    }

    pub(super) fn render_note_definitions(
        &self,
        options: &MarkdownOptions,
        omit_empty: bool,
    ) -> Result<String> {
        let mut output = String::new();
        for (key, paragraphs) in &self.notes {
            // Consecutive code paragraphs share a fence within this note.
            let mut writer = MarkdownWriter::new(*options);
            writer.omit_empty = omit_empty;
            for (paragraph, projection) in paragraphs {
                writer.write_paragraph_with_projection(
                    &Paragraph::Docx(paragraph.clone()),
                    None,
                    None,
                    Some(projection),
                    #[cfg(feature = "doc")]
                    None,
                    #[cfg(feature = "rtf")]
                    None,
                )?;
            }
            let body = writer.finish();
            super::inline::append_note_definition(
                &mut output,
                *key,
                super::inline::strip_note_separator(body.trim_end()),
            );
        }
        Ok(output)
    }
}

/// The notes part the main document part relates to with `relationship`,
/// if it has one.
fn note_part<'p>(
    opc: &'p litchi_opc::OpcPackage,
    main_part: &dyn litchi_opc::Part,
    relationship: &str,
) -> Result<Option<&'p dyn litchi_opc::Part>> {
    let Ok(target) = main_part.rels().part_with_reltype(relationship) else {
        return Ok(None);
    };
    let name = target.target_partname()?;
    Ok(Some(opc.get_part(&name)?))
}

/// The body references a note the package does not define.
fn missing_note(key: NoteKey) -> Error {
    Error::new(
        Code::CorruptFile,
        format!("the DOCX body references the missing note {}", key.label()),
    )
}

fn unfinished_link() -> Error {
    unrepresentable(
        "Markdown export cannot place a DOCX HYPERLINK field without an end in the same sequence of paragraphs",
    )
}

impl<'p> PackageContext<'p, '_> {
    /// Only extend the text-only cell projection for paragraphs with
    /// equation objects. Keep its fallback for unsupported inline content.
    pub(super) fn cell_objects(
        &self,
        paragraph: &litchi_docx::Paragraph,
    ) -> Option<ParagraphProjection<'p>> {
        self.images.export?;
        // The addressed object list excludes runs in inline content controls.
        if paragraph.equation_objects().ok()?.is_empty() {
            return None;
        }
        let cell = Self {
            in_cell: true,
            ..*self
        };
        project_paragraph(paragraph, &cell, &mut None).ok()
    }
}

fn project_paragraph<'p>(
    paragraph: &litchi_docx::Paragraph,
    package: &PackageContext<'p, '_>,
    continuing: &mut Option<Link>,
) -> Result<ParagraphProjection<'p>> {
    let inlines = paragraph.inlines_with_relationships(package.relationships)?;
    let mut projection = ParagraphProjection {
        runs: Vec::new(),
        links: Vec::new(),
        omitted: false,
        equations: Vec::new(),
    };
    let mut fields = continuing.is_some().then(FieldScan::default);
    project_inlines(inlines, false, package, &mut fields, &mut projection)?;
    if let Some(fields) = fields {
        fields.apply(&mut projection, continuing)?;
    }

    let wrapper_run_count = paragraph.runs()?.len();
    if wrapper_run_count != projection.runs.len() {
        return Err(invariant(
            "the DOCX typed inline projection is not aligned with the paragraph runs",
        ));
    }
    // Field instructions are hidden before any object spends the export budget.
    if package.images.export.is_some() {
        for projected in &mut projection.runs {
            if let RunProjection::Pieces(pieces) = projected {
                for piece in pieces {
                    if let RunPiece::Image(image) = piece {
                        image.prepare(package.images);
                        projection.omitted |= image.is_placeholder();
                    }
                    #[cfg(feature = "markdown-equations")]
                    if let RunPiece::Pending(source) = piece {
                        *piece = equation_rendering(source, package);
                    }
                }
            }
        }
    }
    Ok(projection)
}

/// Project paragraph children in order, the children of wrappers among
/// them. Inside a tracked deletion (`deleted`), runs are projected as
/// deleted.
fn project_inlines<'p>(
    inlines: Vec<litchi_docx::Inline>,
    deleted: bool,
    package: &PackageContext<'p, '_>,
    fields: &mut Option<FieldScan<'p>>,
    projection: &mut ParagraphProjection<'p>,
) -> Result<()> {
    use litchi_docx::InlineKind;

    for inline in inlines {
        match inline {
            litchi_docx::Inline::Run(run) => {
                let index = projection.runs.len();
                projection.runs.push(if deleted {
                    RunProjection::Deleted
                } else {
                    project_run(&run, package, fields, index, &mut projection.omitted)?
                });
            },
            litchi_docx::Inline::Hyperlink(hyperlink) => {
                project_hyperlink(&hyperlink, deleted, package, fields, projection)?;
            },
            litchi_docx::Inline::BookmarkStart(_) | litchi_docx::Inline::BookmarkEnd(_) => {
                // Bookmark boundaries are invisible anchors with no Markdown
                // representation; dropping them loses no content.
            },
            // Cells use inline delimiters even for display equations.
            // The body writer handles display paragraphs separately.
            litchi_docx::Inline::Unknown(child)
                if child.kind() == InlineKind::MathParagraph && !package.in_cell => {},
            litchi_docx::Inline::Unknown(child)
                if matches!(child.kind(), InlineKind::Math | InlineKind::MathParagraph) =>
            {
                if deleted {
                    continue;
                }
                let omml = String::from_utf8(child.self_contained_xml()?.into_owned())
                    .map_err(|_| invariant("a DOCX equation is not UTF-8"))?;
                projection.equations.push(Equation {
                    before: projection.runs.len(),
                    link_start: None,
                    omml,
                });
            },
            // Proofing, permission, comment, move and custom-XML range
            // markers, and unreadable bookmark boundaries, are empty
            // anchors; Markdown has nothing to place for them.
            litchi_docx::Inline::Unknown(child) if is_empty_marker(child.kind()) => {},
            // Wrappers show their children: smart tags, custom XML, the
            // cached result of a simple field, tracked insertions and moves
            // and bidirectional embeddings. A tracked deletion or the
            // source of a move is no longer shown.
            litchi_docx::Inline::Unknown(child) => {
                if child.kind() == InlineKind::ContentControl && !package.in_cell {
                    return Err(refused_child(child.kind()));
                }
                let removed =
                    deleted || matches!(child.kind(), InlineKind::Deletion | InlineKind::MoveFrom);
                let Some(children) = child.children_with_relationships(package.relationships)?
                else {
                    return Err(refused_child(child.kind()));
                };
                let simple_field = (child.kind() == InlineKind::SimpleField && !removed)
                    .then(|| simple_field_instruction(&child))
                    .transpose()?;
                let start_run = projection.runs.len();
                project_inlines(children, removed, package, fields, projection)?;
                let end_run = projection.runs.len();
                if let Some(instruction) = simple_field {
                    let shows_result = projection.runs[start_run..end_run]
                        .iter()
                        .any(|run| !matches!(run, RunProjection::Deleted));
                    if let Some((destination, title)) = field_link(&instruction)? {
                        if shows_result {
                            check_link_runs(&projection.runs[start_run..end_run])?;
                            projection.links.push(Link {
                                start_run,
                                end_run,
                                destination,
                                title,
                            });
                        }
                    } else if !shows_result {
                        if unseparated_field(&instruction)?.is_some_and(|text| !text.is_empty()) {
                            return Err(unrepresentable(
                                "Markdown export cannot place the text of a DOCX simple field with no result",
                            ));
                        }
                    }
                }
            },
            _ => {
                return Err(unrepresentable(
                    "Markdown export cannot preserve a future DOCX paragraph child",
                ));
            },
        }
    }
    Ok(())
}

/// Markdown cannot nest links. Give each run its innermost target, resuming
/// the parent's link after each child. A target frame only affects which
/// window opens the destination.
fn project_hyperlink<'p>(
    hyperlink: &litchi_docx::InlineHyperlink,
    deleted: bool,
    package: &PackageContext<'p, '_>,
    fields: &mut Option<FieldScan<'p>>,
    projection: &mut ParagraphProjection<'p>,
) -> Result<()> {
    let runs = hyperlink.runs();
    let nested = hyperlink.nested_hyperlinks();
    let empty = runs.is_empty() && nested.is_empty();
    if !deleted {
        if hyperlink.has_unmodeled_content_besides_equations() {
            return Err(unrepresentable(
                "Markdown export cannot preserve unmodeled DOCX hyperlink children",
            ));
        }
        if empty {
            let Some(export) = package
                .images
                .export
                .filter(|_| hyperlink.equations().is_empty())
            else {
                return Err(unrepresentable(
                    "Markdown export cannot place a DOCX hyperlink with no runs",
                ));
            };
            if export.omit_empty {
                projection.omitted = true;
                return Ok(());
            }
        }
        if !nested.is_empty() && !hyperlink.equations().is_empty() {
            return Err(unrepresentable(
                "Markdown export cannot order equations among nested DOCX hyperlinks",
            ));
        }
        for (before, omml) in hyperlink.equations() {
            projection.equations.push(Equation {
                before: projection.runs.len() + before,
                link_start: Some(projection.runs.len()),
                omml: omml.clone(),
            });
        }
    }
    let mut from = 0;
    for (to, child) in nested
        .iter()
        .map(|(at, child)| (*at, Some(child)))
        .chain(std::iter::once((runs.len(), None)))
    {
        let start_run = projection.runs.len();
        for run in &runs[from..to] {
            let index = projection.runs.len();
            projection.runs.push(if deleted {
                RunProjection::Deleted
            } else {
                project_run(run, package, fields, index, &mut projection.omitted)?
            });
        }
        if (from < to || empty) && !deleted {
            check_link_runs(&projection.runs[start_run..])?;
            projection.links.push(Link {
                start_run,
                end_run: projection.runs.len(),
                destination: hyperlink_destination(
                    hyperlink.link(),
                    hyperlink.document_location(),
                    package.images.export.is_some(),
                )?,
                title: hyperlink.link().tooltip().map(str::to_owned),
            });
        }
        if let Some(child) = child {
            project_hyperlink(child, deleted, package, fields, projection)?;
        }
        from = to;
    }
    Ok(())
}

/// Refuse a link around a note reference or a page or column break, which
/// Markdown cannot place inside link text.
fn check_link_runs(runs: &[RunProjection<'_>]) -> Result<()> {
    for run in runs {
        match run {
            RunProjection::Note(_) => {
                return Err(unrepresentable(
                    "Markdown export cannot nest a DOCX note reference inside a hyperlink",
                ));
            },
            RunProjection::Pieces(pieces)
                if pieces
                    .iter()
                    .any(|piece| matches!(piece, RunPiece::ParagraphBreak)) =>
            {
                return Err(unrepresentable(
                    "Markdown export cannot break a DOCX hyperlink across paragraphs",
                ));
            },
            _ => {},
        }
    }
    Ok(())
}

/// A complex field's mark ([ECMA-376] Part 1 §17.16.18, `w:fldChar`) or a
/// piece of its instruction (§17.16.23, `w:instrText`).
#[derive(Clone, Debug)]
enum FieldMark {
    Begin,
    Separate,
    End,
    Instruction(String),
}

/// The complex fields of one paragraph as its runs were projected.
#[derive(Default)]
struct FieldScan<'p> {
    /// The marks in source order, each with its run and the number of the
    /// run's shown items before it.
    marks: Vec<(usize, usize, FieldMark)>,
    /// The number of shown items of each run holding a mark.
    shown: HashMap<usize, usize>,
    /// The pieces of each run holding an end mark, the end marks among
    /// them.
    ends: HashMap<usize, Vec<RunPiece<'p>>>,
}

/// A complex field read so far.
struct OpenField {
    instruction: String,
    /// The run holding its separator.
    separate: Option<usize>,
}

impl<'p> FieldScan<'p> {
    /// Apply the paragraph's complex fields to `projection`: a `HYPERLINK`
    /// field becomes a link around its result, and a field with no result
    /// shows its button text or symbol, or is refused when it draws its
    /// text. A field's instruction is never shown, nor the runs inside it
    /// (the results of fields nested in it among them), and its cached
    /// result shows as the runs that hold it. A hyperlink result spanning
    /// paragraphs has a separate link for each nonempty run range.
    fn apply(
        self,
        projection: &mut ParagraphProjection<'p>,
        continuing: &mut Option<Link>,
    ) -> Result<()> {
        let Self {
            marks,
            shown,
            mut ends,
        } = self;
        let in_instruction =
            |stack: &[OpenField]| stack.iter().any(|field| field.separate.is_none());
        let shows = |run: usize| shown.get(&run).copied().unwrap_or(0) > 0;
        let mut stack: Vec<OpenField> = Vec::new();
        // The number of end marks consumed in each run, to find the next.
        let mut ends_seen: HashMap<usize, usize> = HashMap::new();
        let mut links = Vec::new();
        // Runs whose content is all inside a field instruction, and the
        // shown items of each run holding marks inside and outside one.
        let mut hidden = Vec::new();
        let mut inside: HashMap<usize, usize> = HashMap::new();
        let mut outside: HashMap<usize, usize> = HashMap::new();
        let mut placed = HashSet::new();
        let mut count = |stack: &[OpenField], run: usize, from: usize, to: usize| {
            if to > from {
                let side = if in_instruction(stack) {
                    &mut inside
                } else {
                    &mut outside
                };
                *side.entry(run).or_insert(0) += to - from;
            }
        };
        let mut current: Option<(usize, usize)> = None;
        for (run, at, mark) in marks {
            match current {
                Some((previous, from)) if previous == run => count(&stack, run, from, at),
                Some((previous, from)) => {
                    let total = shown.get(&previous).copied().unwrap_or(0);
                    count(&stack, previous, from, total);
                    if in_instruction(&stack) {
                        hidden.extend(previous + 1..run);
                    }
                    count(&stack, run, 0, at);
                },
                None => count(&stack, run, 0, at),
            }
            current = Some((run, at));
            match mark {
                FieldMark::Begin => stack.push(OpenField {
                    instruction: String::new(),
                    separate: None,
                }),
                FieldMark::Instruction(text) => {
                    if let Some(field) = stack.last_mut()
                        && field.separate.is_none()
                    {
                        field.instruction.push_str(&text);
                    }
                },
                FieldMark::Separate => {
                    if let Some(field) = stack.last_mut()
                        && field.separate.is_none()
                    {
                        field.separate = Some(run);
                    }
                },
                FieldMark::End => {
                    let ordinal = ends_seen.entry(run).or_insert(0);
                    let this_end = *ordinal;
                    *ordinal += 1;
                    let Some(field) = stack.pop() else {
                        if let Some(mut link) = continuing.take() {
                            if shows(run) {
                                return Err(shared_link_mark());
                            }
                            if run > 0 {
                                link.end_run = run;
                                check_link_runs(&projection.runs[..run])?;
                                links.push(link);
                            }
                        }
                        continue;
                    };
                    // A field inside another field's instruction is not
                    // shown.
                    if in_instruction(&stack) {
                        continue;
                    }
                    let text = if let Some(separate) = field.separate {
                        let keyword = super::inline::field_keyword(&field.instruction);
                        let link = field_link(&field.instruction)?;
                        if link.is_some() && (shows(separate) || shows(run)) {
                            return Err(shared_link_mark());
                        }
                        let start_run = separate + 1;
                        if start_run >= run && !shows(separate) && !shows(run) {
                            // A field Word draws whose stored result is empty.
                            if keyword == "SYMBOL"
                                || super::inline::draws_from_instruction(&keyword)
                            {
                                unseparated_field(&field.instruction)?
                            } else {
                                None
                            }
                        } else {
                            if let Some((destination, title)) = link
                                && start_run < run
                            {
                                check_link_runs(&projection.runs[start_run..run])?;
                                links.push(Link {
                                    start_run,
                                    end_run: run,
                                    destination,
                                    title,
                                });
                            }
                            None
                        }
                    } else {
                        unseparated_field(&field.instruction)?
                    };
                    if let Some(text) = text
                        && !text.is_empty()
                    {
                        place_field_text(projection, &mut ends, run, this_end, &text)?;
                        placed.insert(run);
                    }
                },
            }
        }
        if let Some((run, from)) = current {
            let total = shown.get(&run).copied().unwrap_or(0);
            count(&stack, run, from, total);
            if in_instruction(&stack) {
                hidden.extend(run + 1..projection.runs.len());
            }
        }
        if let Some(link) = continuing {
            if !stack.is_empty() {
                return Err(unfinished_link());
            }
            link.end_run = projection.runs.len();
        } else if let Some(field) = stack.iter().find(|field| is_hyperlink(&field.instruction)) {
            let Some(separate) = field.separate else {
                return Err(unfinished_link());
            };
            if stack.len() != 1 {
                return Err(unfinished_link());
            }
            if shows(separate) {
                return Err(shared_link_mark());
            }
            if let Some((destination, title)) = field_link(&field.instruction)? {
                *continuing = Some(Link {
                    start_run: separate + 1,
                    end_run: projection.runs.len(),
                    destination,
                    title,
                });
            }
        }
        if let Some(link) = continuing {
            if link.start_run < link.end_run {
                check_link_runs(&projection.runs[link.start_run..])?;
                links.push(link.clone());
            }
            link.start_run = 0;
        }
        for &run in inside.keys() {
            if outside.contains_key(&run) || placed.contains(&run) {
                return Err(unrepresentable(
                    "Markdown export cannot split a DOCX run between a field instruction and shown text",
                ));
            }
            hidden.push(run);
        }
        for run in hidden {
            if let Some(projected) = projection.runs.get_mut(run) {
                *projected = RunProjection::Deleted;
            }
        }
        if !links.is_empty() {
            projection.links.extend(links);
            projection.links.sort_by_key(|link| link.start_run);
            if projection
                .links
                .windows(2)
                .any(|pair| pair[1].start_run < pair[0].end_run)
            {
                return Err(unrepresentable(
                    "Markdown export cannot nest a DOCX HYPERLINK field and a hyperlink",
                ));
            }
        }
        Ok(())
    }
}

/// Put `text` where the `ordinal`-th end mark of run `run` stands.
fn place_field_text<'p>(
    projection: &mut ParagraphProjection<'p>,
    ends: &mut HashMap<usize, Vec<RunPiece<'p>>>,
    run: usize,
    ordinal: usize,
    text: &str,
) -> Result<()> {
    let refuse = || {
        unrepresentable("Markdown export cannot place the text of a DOCX field without a result")
    };
    if !matches!(
        projection.runs.get(run),
        Some(RunProjection::Ordinary | RunProjection::Pieces(_))
    ) {
        return Err(refuse());
    }
    let pieces = ends.get_mut(&run).ok_or_else(refuse)?;
    let at = pieces
        .iter()
        .enumerate()
        .filter(|(_, piece)| matches!(piece, RunPiece::FieldEnd))
        .nth(ordinal)
        .map(|(at, _)| at)
        .ok_or_else(refuse)?;
    pieces.insert(at, RunPiece::Text(text.to_owned()));
    let mut shown = pieces.clone();
    shown.retain(|piece| match piece {
        RunPiece::FieldEnd => false,
        RunPiece::Text(text) => !text.is_empty(),
        _ => true,
    });
    projection.runs[run] = RunProjection::Pieces(shown);
    Ok(())
}
/// The instruction of the simple field `child` (`w:fldSimple`, [ECMA-376]
/// Part 1 §17.16.19): its `w:instr` attribute.
fn simple_field_instruction(child: &litchi_docx::OpaqueInline) -> Result<String> {
    use quick_xml::events::Event;

    let xml = child.self_contained_xml()?;
    let mut reader = quick_xml::Reader::from_reader(xml.as_ref());
    let malformed = || invariant("a DOCX simple field is not well-formed XML");
    loop {
        match reader.read_event().map_err(|_| malformed())? {
            Event::Start(start) | Event::Empty(start) => {
                for attribute in start.attributes().flatten() {
                    if attribute.key.local_name().as_ref() == b"instr" {
                        return attribute
                            .normalized_value(quick_xml::XmlVersion::Implicit1_0)
                            .map(Cow::into_owned)
                            .map_err(|_| malformed());
                    }
                }
                return Ok(String::new());
            },
            Event::Eof => return Err(malformed()),
            _ => {},
        }
    }
}

/// The complex-field mark or instruction text the run child `xml` holds:
/// a `w:fldChar` of type `begin`, `separate` or `end`, or a `w:instrText`.
fn field_mark(xml: &[u8]) -> Option<FieldMark> {
    use quick_xml::events::Event;

    let mut reader = quick_xml::Reader::from_reader(xml);
    // The instruction text read so far, inside a `w:instrText`.
    let mut text: Option<String> = None;
    loop {
        let event = reader.read_event().ok()?;
        match (event, text.as_mut()) {
            (Event::Start(start) | Event::Empty(start), None)
                if start.local_name().as_ref() == b"fldChar" =>
            {
                let kind = start
                    .attributes()
                    .flatten()
                    .find(|attribute| attribute.key.local_name().as_ref() == b"fldCharType")?;
                return match kind.value.as_ref() {
                    b"begin" => Some(FieldMark::Begin),
                    b"separate" => Some(FieldMark::Separate),
                    b"end" => Some(FieldMark::End),
                    _ => None,
                };
            },
            (Event::Empty(start), None) if start.local_name().as_ref() == b"instrText" => {
                return Some(FieldMark::Instruction(String::new()));
            },
            (Event::Start(start), None) if start.local_name().as_ref() == b"instrText" => {
                text = Some(String::new());
            },
            (Event::Start(_) | Event::Empty(_), None) => return None,
            (Event::Text(content), Some(text)) => {
                text.push_str(
                    &content
                        .xml_content(quick_xml::XmlVersion::Implicit1_0)
                        .ok()?,
                );
            },
            (Event::CData(content), Some(text)) => {
                text.push_str(&content.decode().ok()?);
            },
            (Event::GeneralRef(reference), Some(text)) => {
                if let Ok(Some(character)) = reference.resolve_char_ref() {
                    text.push(character);
                } else {
                    let name = reference.decode().ok()?;
                    text.push_str(quick_xml::escape::resolve_predefined_entity(&name)?);
                }
            },
            (Event::End(_) | Event::Eof, _) => return text.map(FieldMark::Instruction),
            _ => {},
        }
    }
}

/// Whether a paragraph child of `kind` is an empty range marker.
fn is_empty_marker(kind: litchi_docx::InlineKind) -> bool {
    use litchi_docx::InlineKind;

    matches!(
        kind,
        InlineKind::ProofError
            | InlineKind::PermissionStart
            | InlineKind::PermissionEnd
            | InlineKind::BookmarkStart
            | InlineKind::BookmarkEnd
            | InlineKind::CommentRangeStart
            | InlineKind::CommentRangeEnd
            | InlineKind::MoveFromRangeStart
            | InlineKind::MoveFromRangeEnd
            | InlineKind::MoveToRangeStart
            | InlineKind::MoveToRangeEnd
            | InlineKind::CustomXmlInsertionRangeStart
            | InlineKind::CustomXmlInsertionRangeEnd
            | InlineKind::CustomXmlDeletionRangeStart
            | InlineKind::CustomXmlDeletionRangeEnd
            | InlineKind::CustomXmlMoveFromRangeStart
            | InlineKind::CustomXmlMoveFromRangeEnd
            | InlineKind::CustomXmlMoveToRangeStart
            | InlineKind::CustomXmlMoveToRangeEnd
    )
}

/// The refusal of a paragraph child of `kind` that Markdown cannot hold.
fn refused_child(kind: litchi_docx::InlineKind) -> Error {
    use litchi_docx::InlineKind;

    unrepresentable(match kind {
        InlineKind::SubDocument => "Markdown export cannot preserve a DOCX subdocument anchor",
        InlineKind::ContentControl => {
            "Markdown export cannot preserve an inline DOCX content control"
        },
        InlineKind::AlternateContent => {
            "Markdown export cannot preserve unprocessed DOCX alternate content"
        },
        _ => "Markdown export cannot preserve an unmodeled DOCX paragraph child",
    })
}

fn object_preview<'p>(
    object: &litchi_docx::object::EmbeddedObject,
    package: &PackageContext<'p, '_>,
) -> PackageImage<'p> {
    let preview = object.preview_image();
    preview
        .and_then(|image| package_image(image, package).ok())
        .unwrap_or_else(|| {
            PackageImage::placeholder(
                preview
                    .map(|image| image.description().to_owned())
                    .filter(|alt| !alt.is_empty())
                    .or_else(|| object.prog_id().map(str::to_owned))
                    .unwrap_or_default(),
            )
        })
}

#[cfg(feature = "markdown-equations")]
fn object_latex(
    object: &litchi_docx::object::EmbeddedObject,
    package: &PackageContext<'_, '_>,
) -> Option<Rc<str>> {
    if object
        .object_type()
        .is_some_and(|kind| !kind.eq_ignore_ascii_case("Embed"))
    {
        return None;
    }
    let rel = package.relationships.get(object.ole_r_id()?)?;
    let target = rel.target_partname().ok()?;
    // Relationships in different stories can name the same part, even with
    // different capitalization. Cache the package's stored name.
    let name = package.opc.part_metadata(&target)?.partname();
    let key = if name == &target {
        target
    } else {
        name.clone()
    };
    let mut cache = package.images.equations.borrow_mut();
    let latex = cache.entry(key).or_insert_with(|| {
        let part = package.opc.get_part(name).ok()?;
        let native = litchi_equation::equation_object_native(part.blob()).ok()?;
        litchi_equation::mtef_to_latex(&native, &litchi_equation::Limits::DEFAULT)
            .ok()
            .filter(|latex| !latex.trim().is_empty())
            .map(Rc::from)
    });
    // The remaining budget only decreases. Once a rendering no longer
    // fits, remember the failure without retaining the oversized string.
    if !package.images.spend(latex.as_ref()?.len()) {
        *latex = None;
    }
    latex.clone()
}

#[cfg(feature = "markdown-equations")]
fn equation_rendering<'p>(
    object: &litchi_docx::object::EmbeddedObject,
    package: &PackageContext<'p, '_>,
) -> RunPiece<'p> {
    if let Some(latex) = object_latex(object, package) {
        let omit = object.preview_matches_object()
            && package
                .images
                .export
                .is_some_and(|export| export.omit_preview(&latex));
        let preview = (!omit && object.preview_image().is_some()).then(|| {
            let mut image = object_preview(object, package);
            image.prepare(package.images);
            Box::new(image)
        });
        return RunPiece::Math(latex, preview);
    }
    let mut image = object_preview(object, package);
    image.prepare(package.images);
    // Even an unlabeled preview must leave a placeholder when the budget
    // cannot cover either representation.
    if image.is_empty() {
        image.alt = object.prog_id().unwrap_or("Equation").to_owned();
    }
    RunPiece::Image(Box::new(image))
}

fn project_run<'p>(
    run: &litchi_docx::Run,
    package: &PackageContext<'p, '_>,
    fields: &mut Option<FieldScan<'p>>,
    run_index: usize,
    omitted: &mut bool,
) -> Result<RunProjection<'p>> {
    let contents = run.contents()?;
    // Ordinary text is read with its formatting by the writer. It has
    // neither field marks nor breaks that need a separate text buffer.
    if matches!(contents.as_slice(), [] | [litchi_docx::RunContent::Text(_)]) {
        return Ok(RunProjection::Ordinary);
    }
    let mut marks = Vec::new();
    // How many shown items the run holds so far, to place its field marks
    // among them.
    let mut shown_items = 0usize;
    let mut has_object = false;
    #[cfg(feature = "markdown-equations")]
    let mut has_equation = false;
    #[cfg(not(feature = "markdown-equations"))]
    let has_equation = false;
    let mut note = None;
    let mut has_visible_text = false;
    let mut has_omml = false;
    // The run's text piece by piece, kept only when the run needs it.
    let mut pieces = vec![RunPiece::Text(String::new())];
    let mut needs_pieces = false;
    let push_text = |pieces: &mut Vec<RunPiece<'p>>, text: &str| match pieces.last_mut() {
        Some(RunPiece::Text(current)) => current.push_str(text),
        _ => pieces.push(RunPiece::Text(text.to_owned())),
    };

    for content in contents {
        let shows = match &content {
            litchi_docx::RunContent::Text(text) => !text.is_empty(),
            litchi_docx::RunContent::FootnoteMark | litchi_docx::RunContent::EndnoteMark => false,
            litchi_docx::RunContent::Unknown(child) => !matches!(
                run_child(child.xml_bytes()),
                RunChild::Silent | RunChild::Field(_)
            ),
            _ => true,
        };
        if shows {
            shown_items += 1;
        }
        match content {
            litchi_docx::RunContent::Text(text) => {
                has_visible_text |= !text.is_empty();
                push_text(&mut pieces, &text);
            },
            litchi_docx::RunContent::Tab => {
                has_visible_text = true;
                push_text(&mut pieces, "\t");
            },
            litchi_docx::RunContent::CarriageReturn => {
                has_visible_text = true;
                push_text(&mut pieces, "\n");
            },
            litchi_docx::RunContent::NoBreakHyphen => {
                has_visible_text = true;
                push_text(&mut pieces, "\u{2011}");
            },
            litchi_docx::RunContent::SoftHyphen => {
                has_visible_text = true;
                push_text(&mut pieces, "\u{ad}");
            },
            litchi_docx::RunContent::Break(run_break) => {
                has_visible_text = true;
                if matches!(
                    run_break.break_type,
                    litchi_docx::RunBreakType::TextWrapping
                ) {
                    push_text(&mut pieces, "\n");
                } else {
                    // A page or column break ends the Markdown paragraph;
                    // the text after it starts a new one.
                    needs_pieces = true;
                    pieces.push(RunPiece::ParagraphBreak);
                }
            },
            litchi_docx::RunContent::Image(image) => {
                has_object = true;
                pieces.push(RunPiece::Image(Box::new(
                    if package.images.export.is_some() {
                        resolved_image(&image, package)
                    } else {
                        package_image(&image, package)?
                    },
                )));
            },
            litchi_docx::RunContent::EmbeddedObject(object) => {
                has_object = true;
                #[cfg(feature = "markdown-equations")]
                if package.images.export.is_some()
                    && object
                        .prog_id()
                        .is_some_and(litchi_docx::object::is_equation_prog_id)
                {
                    has_equation = true;
                    pieces.push(RunPiece::Pending(object));
                    continue;
                }
                pieces.push(RunPiece::Image(Box::new(object_preview(&object, package))));
            },
            // A note's own mark: the definition's label stands for it.
            litchi_docx::RunContent::FootnoteMark | litchi_docx::RunContent::EndnoteMark => {},
            litchi_docx::RunContent::FootnoteReference(id) => {
                set_note(&mut note, NoteKey::Footnote(id))?;
            },
            litchi_docx::RunContent::EndnoteReference(id) => {
                set_note(&mut note, NoteKey::Endnote(id))?;
            },
            litchi_docx::RunContent::Unknown(child) if child.legacy_picture()?.is_some() => {
                let picture = child
                    .legacy_picture()?
                    .ok_or_else(|| invariant("a DOCX VML picture was not read twice alike"))?;
                if picture.has_text() {
                    return Err(unrepresentable(
                        "Markdown export cannot place the text of a DOCX VML text box or WordArt",
                    ));
                }
                // A shape with no picture and no text (a line, a filled
                // rectangle) shows no content Markdown can hold.
                for image in picture.images() {
                    has_object = true;
                    pieces.push(RunPiece::Image(Box::new(resolved_image(image, package))));
                }
            },
            litchi_docx::RunContent::Unknown(child) => match run_child(child.xml_bytes()) {
                RunChild::Silent => {},
                RunChild::Field(mark) => {
                    if matches!(mark, FieldMark::End) {
                        pieces.push(RunPiece::FieldEnd);
                    }
                    marks.push((shown_items, mark));
                },
                RunChild::Shown(text) => {
                    has_visible_text = true;
                    needs_pieces = true;
                    push_text(&mut pieces, &text);
                },
                RunChild::Unmodeled => {
                    if let Some(text) = child.shape_text()? {
                        needs_pieces = true;
                        if text.is_empty() {
                            *omitted = true;
                            if let Some(warn) = package.images.export.and_then(|e| e.warning) {
                                warn(&unrepresentable(
                                    "skipped a DOCX drawing shape without text",
                                ));
                            }
                        } else {
                            has_visible_text = true;
                            push_text(&mut pieces, &text);
                        }
                        continue;
                    }
                    let Some(omml) = run.omml_equation()?.filter(|_| !has_omml) else {
                        return Err(unrepresentable(
                            "Markdown export cannot preserve an unmodeled DOCX run child",
                        ));
                    };
                    has_omml = true;
                    pieces.push(RunPiece::Omml(omml));
                },
            },
            _ => {
                return Err(unrepresentable(
                    "Markdown export cannot preserve a future DOCX run child",
                ));
            },
        }
    }

    if has_object
        && (has_visible_text || note.is_some())
        && package.images.export.is_some_and(|e| e.omit_empty)
    {
        pieces.retain(|p| !matches!(p, RunPiece::Image(image) if image.is_placeholder()));
        has_object = has_equation || pieces.iter().any(|p| matches!(p, RunPiece::Image(_)));
    }
    if ((has_object && !has_equation) || note.is_some()) && has_visible_text {
        return Err(unrepresentable(
            "Markdown export cannot preserve interleaved DOCX text and embedded semantics in one run",
        ));
    }
    if (has_object || has_omml) && note.is_some() {
        return Err(unrepresentable(
            "Markdown export cannot combine a DOCX note reference and image in one run",
        ));
    }
    if !marks.is_empty() {
        let fields = fields.get_or_insert_with(FieldScan::default);
        fields.shown.insert(run_index, shown_items);
        if pieces
            .iter()
            .any(|piece| matches!(piece, RunPiece::FieldEnd))
        {
            fields.ends.insert(run_index, pieces.clone());
        }
        fields
            .marks
            .extend(marks.into_iter().map(|(at, mark)| (run_index, at, mark)));
    }
    pieces.retain(|piece| !matches!(piece, RunPiece::FieldEnd));
    if let Some(note) = note {
        Ok(RunProjection::Note(note))
    } else if needs_pieces || has_omml || has_object {
        pieces.retain(|piece| !matches!(piece, RunPiece::Text(text) if text.is_empty()));
        Ok(RunProjection::Pieces(pieces))
    } else {
        Ok(RunProjection::Ordinary)
    }
}

/// The image `image` shows, or its alternative-text placeholder when its
/// bytes cannot be read (a linked or missing part) or the export's image
/// budget is spent.
fn resolved_image<'p>(
    image: &litchi_docx::image::InlineImage,
    package: &PackageContext<'p, '_>,
) -> PackageImage<'p> {
    package_image(image, package)
        .unwrap_or_else(|_| PackageImage::placeholder(image.description().to_owned()))
}

fn package_image<'p>(
    image: &litchi_docx::image::InlineImage,
    package: &PackageContext<'p, '_>,
) -> Result<PackageImage<'p>> {
    // The OPC owner keeps the decoded part alive through all body and note
    // projections. Its canonical name also keys the conversion cache.
    let part = if package.images.export.is_some() {
        package
            .relationships
            .get(image.r_embed())
            .and_then(|r| r.target_partname().ok())
            .and_then(|uri| package.opc.get_part(&uri).ok())
    } else {
        None
    };
    let bytes = match part {
        Some(part) => Cow::Borrowed(part.blob()),
        None => image.data(package.opc, package.relationships)?,
    };
    // PICT has no fixed magic. A damaged metafile can also lose its signature.
    let fallback = package.images.export.and_then(|_| {
        let target = package.relationships.get(image.r_embed())?.target_path();
        match target.rsplit_once('.')?.1.to_ascii_lowercase().as_str() {
            "wmf" => Some("image/x-wmf"),
            "emf" => Some("image/x-emf"),
            "pict" | "pct" => Some("image/x-pict"),
            _ => None,
        }
    });
    let mime = match litchi_docx::ImageFormat::detect_from_bytes(&bytes) {
        Some(format) => format.mime_type(),
        None => match fallback {
            Some(mime) => mime,
            None => image
                .format(package.opc, package.relationships)?
                .mime_type(),
        },
    };
    Ok(PackageImage::new(
        package.images,
        image.description().to_owned(),
        (!image.name().is_empty()).then(|| image.name().to_owned()),
        mime,
        bytes,
        part.map_or("", |p| p.partname().as_str()),
    ))
}

/// What a run child the typed model does not cover shows.
enum RunChild {
    /// Nothing: deleted text and instructions, the last rendered page
    /// break, comment anchors and the page number block.
    Silent,
    /// Text: a symbol's character or a positional tab.
    Shown(String),
    /// A complex field's mark or instruction text.
    Field(FieldMark),
    /// Something Markdown cannot place.
    Unmodeled,
}

/// Classify the run child `xml` by its WordprocessingML local name.
fn run_child(xml: &[u8]) -> RunChild {
    let Some(name) = element_name(xml) else {
        return RunChild::Unmodeled;
    };
    let local = name.rsplit(|byte| *byte == b':').next().unwrap_or(name);
    match local {
        b"fldChar" | b"instrText" => field_mark(xml).map_or(RunChild::Silent, RunChild::Field),
        b"delInstrText"
        | b"delText"
        | b"lastRenderedPageBreak"
        | b"commentReference"
        | b"annotationRef"
        | b"pgNum" => RunChild::Silent,
        b"ptab" => RunChild::Shown("\t".to_owned()),
        b"sym" => symbol(xml).map_or(RunChild::Unmodeled, |character| {
            RunChild::Shown(character.to_string())
        }),
        _ => RunChild::Unmodeled,
    }
}

/// The qualified name of the element `xml` starts with.
fn element_name(xml: &[u8]) -> Option<&[u8]> {
    let start = xml.iter().position(|byte| *byte == b'<')? + 1;
    let rest = xml.get(start..)?;
    let end = rest
        .iter()
        .position(|byte| byte.is_ascii_whitespace() || matches!(byte, b'/' | b'>'))
        .unwrap_or(rest.len());
    (end > 0).then(|| &rest[..end])
}

/// The character of a `w:sym` element ([ECMA-376] 17.3.3.30): its `w:char`
/// code in its symbol font. A code in `F000`-`F0FF` is the private-use
/// form Word stores for a symbol-font character.
fn symbol(xml: &[u8]) -> Option<char> {
    let text = std::str::from_utf8(xml).ok()?;
    let at = text.find(":char=").or_else(|| text.find(" char="))?;
    let rest = &text[at..];
    let quote_at = rest.find(['"', '\''])?;
    let quote = rest[quote_at..].chars().next()?;
    let value = &rest[quote_at + 1..];
    let value = &value[..value.find(quote)?];
    char::from_u32(u32::from_str_radix(value, 16).ok()?)
}

fn set_note(slot: &mut Option<NoteKey>, key: NoteKey) -> Result<()> {
    if slot.replace(key).is_some() {
        return Err(unrepresentable(
            "Markdown export cannot preserve multiple DOCX note references in one run",
        ));
    }
    Ok(())
}

pub(super) fn hyperlink_destination(
    link: &litchi_docx::Hyperlink,
    document_location: Option<&str>,
    allow_empty: bool,
) -> Result<String> {
    if document_location.is_some() && link.anchor().is_some() {
        return Err(unrepresentable(
            "Markdown export cannot combine DOCX hyperlink anchor and document location",
        ));
    }
    let mut destination = match (link.url(), link.anchor()) {
        (Some(url), _) => url.to_owned(),
        (None, Some("")) if allow_empty => String::new(),
        (None, Some(anchor)) => format!("#{anchor}"),
        (None, None) if allow_empty || document_location.is_some() => String::new(),
        (None, None) => {
            return Err(unrepresentable(
                "Markdown export cannot resolve a DOCX hyperlink target",
            ));
        },
    };
    if link.url().is_some()
        && let Some(anchor) = link.anchor()
    {
        destination.push('#');
        destination.push_str(anchor);
    }
    if let Some(location) = document_location {
        destination.push('#');
        destination.push_str(location);
    }
    Ok(escape::link_destination(&destination).into_owned())
}

pub(super) fn requires_package_context(paragraph: &litchi_docx::Paragraph) -> Result<bool> {
    for inline in paragraph.inlines()? {
        match inline {
            litchi_docx::Inline::Run(run) => {
                let contents = run.contents()?;
                let unknowns = contents
                    .iter()
                    .filter(|content| matches!(content, litchi_docx::RunContent::Unknown(_)))
                    .count();
                if contents.iter().any(|content| {
                    matches!(
                        content,
                        litchi_docx::RunContent::Image(_)
                            | litchi_docx::RunContent::EmbeddedObject(_)
                            | litchi_docx::RunContent::FootnoteReference(_)
                            | litchi_docx::RunContent::EndnoteReference(_)
                    )
                }) || (unknowns > 0 && !(unknowns == 1 && run.omml_equation()?.is_some()))
                {
                    return Ok(true);
                }
            },
            litchi_docx::Inline::Unknown(_) | litchi_docx::Inline::Hyperlink(_) => return Ok(true),
            _ => return Ok(true),
        }
    }
    Ok(false)
}

/// The text a `MACROBUTTON` or `GOTOBUTTON` field without a result shows:
/// its instruction after the field type and the macro name or target.
/// `None` for other fields.
fn button_text(instruction: &str) -> Option<String> {
    if !matches!(
        super::inline::field_keyword(instruction).as_str(),
        "MACROBUTTON" | "GOTOBUTTON"
    ) {
        return None;
    }
    let mut rest = instruction.trim_start();
    for _ in 0..2 {
        let end = rest.find(char::is_whitespace).unwrap_or(rest.len());
        rest = rest[end..].trim_start();
    }
    Some(rest.trim_end().to_owned())
}

/// What a field without a result shows: the button text of a
/// `MACROBUTTON` or `GOTOBUTTON` field and the character of a `SYMBOL`
/// field, or `None`. A field that draws its text from its instruction, or
/// a `SYMBOL` field whose character cannot be read, is refused.
fn unseparated_field(instruction: &str) -> Result<Option<String>> {
    let keyword = super::inline::field_keyword(instruction);
    if super::inline::draws_from_instruction(&keyword) {
        return Err(unrepresentable(format!(
            "Markdown export cannot show a DOCX {keyword} field, which draws its text from its instruction"
        )));
    }
    if keyword == "SYMBOL" {
        return super::inline::symbol_field_text(instruction)
            .map(Some)
            .ok_or_else(|| {
                unrepresentable("Markdown export cannot read the character of a DOCX SYMBOL field")
            });
    }
    Ok(button_text(instruction))
}

fn shared_link_mark() -> Error {
    unrepresentable(
        "Markdown export cannot place a DOCX HYPERLINK field whose result shares a run with its field marks",
    )
}

fn is_hyperlink(instruction: &str) -> bool {
    instruction
        .trim_start()
        .split(|c: char| c.is_whitespace() || matches!(c, '"' | '\\'))
        .next()
        .is_some_and(|word| word.eq_ignore_ascii_case("HYPERLINK"))
}

/// The Markdown destination and title of a `HYPERLINK` field, or `None`
/// for another field: its target, then `#` and its bookmark, with its
/// screen tip as the title.
fn field_link(instruction: &str) -> Result<Option<(String, Option<String>)>> {
    if !is_hyperlink(instruction) {
        return Ok(None);
    }
    // Word caches its visible error text for a bare HYPERLINK. A lone
    // MERGEFORMAT switch affects formatting and supplies no destination.
    let arguments = instruction.trim_start()["HYPERLINK".len()..].trim();
    if arguments.is_empty()
        || arguments
            .strip_prefix(r"\*")
            .is_some_and(|value| value.trim_start().eq_ignore_ascii_case("MERGEFORMAT"))
    {
        return Ok(None);
    }
    let field = litchi_docx::Field::new(instruction.to_owned(), None, false);
    let link = field.hyperlink_field().ok().flatten().ok_or_else(|| {
        unrepresentable("Markdown export cannot read the target of a DOCX HYPERLINK field")
    })?;
    let mut destination = link.external_target().unwrap_or_default().to_owned();
    if let Some(bookmark) = link.bookmark() {
        destination.push('#');
        destination.push_str(bookmark);
    }
    Ok(Some((
        escape::link_destination(&destination).into_owned(),
        link.screen_tip().map(str::to_owned),
    )))
}

#[cfg(all(test, feature = "markdown-equations"))]
#[test]
fn repeated_equation_parts_share_decodes_but_spend_per_rendering() -> Result<()> {
    let data = include_bytes!(
        "../../../../test-data/libreoffice-core/sw/qa/extras/ooxmlexport/data/mathtype.docx"
    );
    let opc = litchi_opc::OpcPackage::from_bytes(data, Default::default())?;
    let mut export = super::MarkdownExport::new();
    export.omit_empty = true;
    export.omit_equation_previews = true;
    let mut images = ImageBudget::with_limit(32);
    images.export = Some(export);
    let package = PackageContext {
        in_cell: false,
        relationships: opc.main_document_part()?.rels(),
        opc: &opc,
        images: &images,
    };
    let paragraph = |id| {
        let run = format!(
            r#"<w:r><w:object><v:shape id="s"><v:imagedata r:id="rId4"/></v:shape><o:OLEObject Type="Embed" ProgID="Equation.3" ShapeID="s" r:id="{id}"/></w:object></w:r>"#
        );
        litchi_docx::Paragraph::new(format!(r#"<w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">{}</w:p>"#, run.repeat(256)).into_bytes())
    };
    let body = project_paragraph(&paragraph("rId5"), &package, &mut None)?;
    let mut written = 0;
    for run in &body.runs {
        let RunProjection::Pieces(pieces) = run else {
            return Err(invariant("missing equation run"));
        };
        match pieces.as_slice() {
            [RunPiece::Math(latex, None)] => {
                written += latex.len();
                assert!(Rc::strong_count(latex) > 1);
            },
            [RunPiece::Image(image)] => assert!(image.is_placeholder() && !image.is_empty()),
            _ => return Err(invariant("unexpected equation rendering")),
        }
    }
    assert!((17..=32).contains(&written));
    let cell = package
        .cell_objects(&paragraph("rId5"))
        .ok_or_else(|| invariant("missing cell projection"))?;
    let mut fallback = 0;
    cell.visit(&mut |item| {
        assert!(matches!(item, Item::Image(_)));
        fallback += 1;
        Ok(())
    })?;
    assert_eq!(fallback, 256);
    // An image part cannot decode as an equation.
    project_paragraph(&paragraph("rId4"), &package, &mut None)?;
    let cache = images.equations.borrow();
    assert_eq!(cache.len(), 2);
    assert!(cache.values().all(Option::is_none));
    Ok(())
}
