//! Paragraph and run insertion and removal in existing text bodies.
//!
//! A [`TextBody`] names a shape's text body (`p:txBody`), a table cell's
//! (`a:tc/a:txBody`) or a notes-page shape's. Paragraph positions count the
//! body's direct `a:p` children and run positions a paragraph's
//! `a:r`/`a:br`/`a:fld` children, exactly as [`super::TextTarget`] counts
//! them, so a position read from the text-body reader addresses the same
//! element here.
//!
//! Every edit is a byte splice: the inserted element is new markup in the
//! body's own `DrawingML` prefix, a removed element's bytes are cut, and
//! every other byte of the part is kept. A new paragraph or run carries only
//! the formatting the caller assigns (no language or template is copied
//! from its neighbours, unlike `PowerPoint`'s editor). The candidate part is
//! read back as a complete shape scene with unchanged shape identities.

use litchi_core::Position;
use quick_xml::name::NamespaceResolver;

use super::{
    Node, Splices, TextProperties, child, invalid, is_run, qualified, rewrite_cell_frame,
    rewrite_paragraph, rewrite_rpr, rewrite_run, root,
};
use crate::{Error, Result};

/// The text body a paragraph or run edit changes.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
#[non_exhaustive]
pub enum TextBody {
    /// The text body of a slide shape (`p:sp`, by positional scene index).
    Shape {
        /// Positional scene index of the shape.
        shape: Position,
    },
    /// The text body of one cell of a table graphic frame.
    Cell {
        /// Positional scene index of the table frame.
        shape: Position,
        /// Position among the table's `a:tr` rows.
        row: Position,
        /// Position among the row's `a:tc` cells.
        column: Position,
    },
    /// The text body of a shape of the slide's notes page (by positional
    /// scene index of the notes page).
    Notes {
        /// Positional scene index of the notes-page shape.
        shape: Position,
    },
}

impl TextBody {
    pub(crate) const fn shape(self) -> Position {
        match self {
            Self::Shape { shape } | Self::Cell { shape, .. } | Self::Notes { shape } => shape,
        }
    }
}

/// One structural change of a text body.
#[derive(Debug, Clone, Copy)]
pub(crate) enum Change<'a> {
    /// Insert a paragraph before `position` (the paragraph count appends).
    InsertParagraph {
        position: usize,
        properties: &'a TextProperties<'a>,
    },
    /// Remove the paragraph at `paragraph`; a body keeps one paragraph.
    RemoveParagraph { paragraph: usize },
    /// Insert a text run before run child `position` of `paragraph` (the
    /// run count appends).
    InsertRun {
        paragraph: usize,
        position: usize,
        properties: &'a [TextProperties<'a>],
    },
    /// Remove run child `run` of `paragraph`.
    RemoveRun { paragraph: usize, run: usize },
}

impl Change<'_> {
    pub(crate) fn operation(&self) -> &'static str {
        match self {
            Change::InsertParagraph { .. } => "insert_paragraph",
            Change::RemoveParagraph { .. } => "remove_paragraph",
            Change::InsertRun { .. } => "insert_run",
            Change::RemoveRun { .. } => "remove_run",
        }
    }
}

/// Check the assignments a new paragraph or run may carry.
fn validate(change: &Change<'_>, max_text_bytes: usize) -> Result<()> {
    match change {
        Change::InsertParagraph { properties, .. } => {
            validate_properties(properties, false, max_text_bytes)
        },
        Change::InsertRun { properties, .. } => properties
            .iter()
            .try_for_each(|p| validate_properties(p, true, max_text_bytes)),
        Change::RemoveParagraph { .. } | Change::RemoveRun { .. } => Ok(()),
    }
}

fn validate_properties(
    properties: &TextProperties<'_>,
    run: bool,
    max_text_bytes: usize,
) -> Result<()> {
    if properties.frame != super::TextFrameFormat::default()
        || properties.has_cell_properties()
        || properties.has_shape_properties()
        || (run && properties.has_paragraph_properties())
    {
        return Err(Error::Invalid(
            if run {
                "a new run takes text and character formatting only"
            } else {
                "a new paragraph takes text, character formatting and paragraph properties only"
            }
            .into(),
        ));
    }
    let text = properties.text.unwrap_or("");
    if text.len() > max_text_bytes {
        return Err(Error::Limit {
            kind: crate::opened::LimitKind::Codec(crate::opened::CodecLimitKind::TextBytes),
            observed: text.len(),
            maximum: max_text_bytes,
        });
    }
    if run && text.contains(['\n', '\r']) {
        return Err(Error::Invalid(
            "run text cannot contain a line break".into(),
        ));
    }
    // The property checks of a formatting edit (font size range, typeface
    // bounds, XML characters) apply to the new element's formatting.
    let check = TextProperties {
        text: properties.text.filter(|text| !text.is_empty()),
        ..*properties
    };
    if !check.is_empty() {
        super::validate(&super::TextAssignment::new(
            super::TextTarget::Shape {
                shape: Position::new(0),
            },
            check,
        ))?;
    }
    Ok(())
}

/// The markup of a new paragraph holds its properties and one text run per line
/// (line breaks between them), or, for empty text, the end-of-paragraph
/// properties carrying the character formatting (as `PowerPoint` sizes an
/// empty line by them).
fn new_paragraph(prefix: &[u8], properties: &TextProperties<'_>) -> Result<Vec<u8>> {
    let p = qualified(prefix, "p");
    let mut empty = b"<".to_vec();
    empty.extend_from_slice(&p);
    empty.extend_from_slice(b"></");
    empty.extend_from_slice(&p);
    empty.push(b'>');
    let text = properties.text.filter(|text| !text.is_empty());
    let formatting = TextProperties {
        text,
        // The explicit mark below carries all character properties once.
        include_paragraph_mark: false,
        character: if text.is_some() {
            properties.character
        } else {
            Default::default()
        },
        ..*properties
    };
    let mut paragraph = if formatting.is_empty() {
        empty
    } else {
        rewrite_paragraph(&empty, None, None, &formatting)?
    };
    if text.is_none() && properties.has_run_properties() {
        let mut end = b"<".to_vec();
        end.extend_from_slice(&qualified(prefix, "endParaRPr"));
        end.extend_from_slice(b"/>");
        let end = rewrite_rpr(&end, prefix, properties)?;
        let close = paragraph.len() - (p.len() + 3);
        paragraph.splice(close..close, end);
    }
    Ok(paragraph)
}

/// The markup of a new text run.
fn new_run(prefix: &[u8], properties: &TextProperties<'_>) -> Result<Vec<u8>> {
    let r = qualified(prefix, "r");
    let t = qualified(prefix, "t");
    let mut run = b"<".to_vec();
    run.extend_from_slice(&r);
    run.extend_from_slice(b"><");
    run.extend_from_slice(&t);
    run.extend_from_slice(b"/></");
    run.extend_from_slice(&r);
    run.push(b'>');
    let text = properties.text.unwrap_or("");
    let formatting = TextProperties {
        text: None,
        ..*properties
    };
    rewrite_run(&run, &formatting, Some(text))
}

/// Apply `change` to the bytes of one text body element.
fn change_body(
    body: &[u8],
    change: &Change<'_>,
    inherited: &NamespaceResolver,
    inserted: &mut Option<Position>,
) -> Result<Vec<u8>> {
    let node = root(body)?;
    if node.empty {
        return Err(invalid("an empty text body holds no paragraphs"));
    }
    let kids = super::drawing_children(body, &node, Some(inherited))?;
    let scope = super::element_scope(body, &node, inherited)?;
    let paragraphs: Vec<&Node> = kids.iter().filter(|kid| kid.local(body) == b"p").collect();
    let out_of_bounds = |index: usize, len: usize| Error::IndexOutOfBounds { index, len };
    let mut splices = Splices::new();
    match *change {
        Change::InsertParagraph {
            position,
            properties,
        } => {
            if position > paragraphs.len() {
                return Err(out_of_bounds(position, paragraphs.len()));
            }
            let sibling = super::DrawingSibling::new(
                body,
                child(body, &kids, b"bodyPr").or_else(|| paragraphs.first().copied()),
                properties.strict,
            );
            let at = match (paragraphs.get(position), paragraphs.last()) {
                (Some(next), _) => next.span.start,
                (None, Some(last)) => last.span.end,
                (None, None) => node.close_start,
            };
            *inserted = Some(Position::new(
                paragraphs.iter().take_while(|p| p.span.start < at).count(),
            ));
            splices.insert(
                at,
                sibling.bind(new_paragraph(sibling.prefix, properties)?)?,
            );
        },
        Change::RemoveParagraph { paragraph } => {
            let target = paragraphs
                .get(paragraph)
                .ok_or_else(|| out_of_bounds(paragraph, paragraphs.len()))?;
            if paragraphs.len() == 1 {
                return Err(Error::refused(
                    litchi_core::edit::RefusalKind::UnsupportedOperation,
                    "remove_paragraph",
                    "a text body keeps at least one paragraph",
                ));
            }
            splices.replace(target.span.clone(), Vec::new());
        },
        Change::InsertRun {
            paragraph,
            position,
            properties,
        } => {
            let target = paragraphs
                .get(paragraph)
                .ok_or_else(|| out_of_bounds(paragraph, paragraphs.len()))?;
            let element = &body[target.span.clone()];
            let (replaced, path) = insert_run(element, position, properties, &scope)?;
            *inserted = Some(path);
            splices.replace(target.span.clone(), replaced);
        },
        Change::RemoveRun { paragraph, run } => {
            let target = paragraphs
                .get(paragraph)
                .ok_or_else(|| out_of_bounds(paragraph, paragraphs.len()))?;
            let element = &body[target.span.clone()];
            let local = root(element)?;
            let inner = super::drawing_children(element, &local, Some(&scope))?;
            let runs: Vec<&Node> = inner
                .iter()
                .filter(|kid| is_run(kid.local(element)))
                .collect();
            let removed = runs
                .get(run)
                .ok_or_else(|| out_of_bounds(run, runs.len()))?;
            let mut paragraph_splices = Splices::new();
            paragraph_splices.replace(removed.span.clone(), Vec::new());
            splices.replace(target.span.clone(), paragraph_splices.apply(element)?);
        },
    }
    splices.apply(body)
}

/// Insert a new text run into one paragraph element.
fn insert_run(
    paragraph: &[u8],
    position: usize,
    properties: &[TextProperties<'_>],
    inherited: &NamespaceResolver,
) -> Result<(Vec<u8>, Position)> {
    let node = root(paragraph)?;
    let prefix = node.prefix(paragraph).to_vec();
    let (first, rest) = properties
        .split_first()
        .ok_or_else(|| invalid("a run insertion needs at least one run"))?;
    let mut run = new_run(&prefix, first)?;
    for p in rest {
        run.extend_from_slice(&new_run(&prefix, p)?);
    }
    if node.empty {
        if position > 0 {
            return Err(Error::IndexOutOfBounds {
                index: position,
                len: 0,
            });
        }
        // `<a:p/>` → `<a:p>run</a:p>`.
        let mut output = paragraph[..paragraph.len() - 2].to_vec();
        output.push(b'>');
        output.extend_from_slice(&run);
        output.extend_from_slice(b"</");
        output.extend_from_slice(node.qname(paragraph));
        output.push(b'>');
        return Ok((output, Position::new(0)));
    }
    let kids = super::drawing_children(paragraph, &node, Some(inherited))?;
    let runs: Vec<&Node> = kids
        .iter()
        .filter(|kid| is_run(kid.local(paragraph)))
        .collect();
    if position > runs.len() {
        return Err(Error::IndexOutOfBounds {
            index: position,
            len: runs.len(),
        });
    }
    // Before the run at the position; else after the last run; else after
    // the paragraph properties; and always before `a:endParaRPr`.
    let at = match (runs.get(position), runs.last()) {
        (Some(next), _) => next.span.start,
        (None, Some(last)) => last.span.end,
        (None, None) => child(paragraph, &kids, b"pPr").map_or_else(
            || {
                child(paragraph, &kids, b"endParaRPr")
                    .map_or(node.close_start, |end| end.span.start)
            },
            |ppr| ppr.span.end,
        ),
    };
    let mut splices = Splices::new();
    splices.insert(at, run);
    let ordinal = runs
        .iter()
        .take_while(|node| node.span.start < at)
        .filter(|node| node.local(paragraph) == b"r")
        .count();
    Ok((splices.apply(paragraph)?, Position::new(ordinal)))
}

pub(crate) fn stage_text_structure_with_limits(
    xml: &[u8],
    body: TextBody,
    change: &Change<'_>,
    max_text_bytes: usize,
    max_output_bytes: usize,
    shape_limits: crate::shape::Limits,
) -> Result<(Vec<u8>, Option<Position>)> {
    super::expanded::refuse_unwritten_namespace_forms(xml, change.operation())?;
    let mut inserted = None;
    let mut strict_change;
    let strict_paragraph;
    let mut strict_runs;
    let change = if super::strict_part(xml)? {
        strict_change = *change;
        match &mut strict_change {
            Change::InsertParagraph { properties, .. } => {
                strict_paragraph = TextProperties {
                    strict: true,
                    ..**properties
                };
                *properties = &strict_paragraph;
            },
            Change::InsertRun { properties, .. } => {
                strict_runs = properties.to_vec();
                for run in &mut strict_runs {
                    run.strict = true;
                }
                *properties = &strict_runs;
            },
            _ => {},
        }
        &strict_change
    } else {
        change
    };
    let operation = change.operation();
    validate(change, max_text_bytes)?;
    let original = crate::shape::Scene::read(xml, shape_limits)?;
    if original.is_rewritten() {
        return Err(Error::refused(
            litchi_core::edit::RefusalKind::UnsupportedContent,
            operation,
            "text structure edits do not support markup-compatibility branch selection",
        ));
    }
    let shape = original.at(body.shape().get())?;
    let span = shape.common().span()?.range(xml.len())?;
    crate::namespace::positions::check(
        xml,
        span.clone(),
        if matches!(
            change,
            Change::InsertRun { .. } | Change::InsertParagraph { .. }
        ) {
            crate::namespace::positions::Selection::InsertText
        } else {
            crate::namespace::positions::Selection::Text
        },
        operation,
    )?;
    let is_table = matches!(shape, crate::shape::Shape::Table(_));
    let element = &xml[span.clone()];
    let replacement = match body {
        TextBody::Cell { row, column, .. } => {
            if !is_table {
                return Err(Error::refused(
                    litchi_core::edit::RefusalKind::UnsupportedTarget,
                    operation,
                    "a table cell body requires a table graphic frame",
                ));
            }
            rewrite_cell_frame(
                xml,
                span.clone(),
                row.get(),
                column.get(),
                |cell, inherited| {
                    let node = root(cell)?;
                    if node.empty {
                        return Err(invalid("an empty a:tc has no text body"));
                    }
                    let kids = super::drawing_children(cell, &node, Some(inherited))?;
                    let text = child(cell, &kids, b"txBody").ok_or(Error::refused(
                        litchi_core::edit::RefusalKind::UnsupportedTarget,
                        operation,
                        "the table cell has no text body",
                    ))?;
                    let scope = super::element_scope(cell, &node, inherited)?;
                    let rewritten =
                        change_body(&cell[text.span.clone()], change, &scope, &mut inserted)?;
                    let mut splices = Splices::new();
                    splices.replace(text.span.clone(), rewritten);
                    splices.apply(cell)
                },
            )?
        },
        TextBody::Shape { .. } | TextBody::Notes { .. } => {
            if is_table {
                return Err(Error::refused(
                    litchi_core::edit::RefusalKind::UnsupportedTarget,
                    operation,
                    "a table frame's text lives in its cells",
                ));
            }
            let node = root(element)?;
            let inherited = crate::table::shape::navigation_scope(xml, span.start)?;
            let kids = super::shape_children(element, &node, &inherited)?;
            let text = child(element, &kids, b"txBody").ok_or(Error::refused(
                litchi_core::edit::RefusalKind::UnsupportedTarget,
                operation,
                "the shape has no text body",
            ))?;
            let scope = super::element_scope(element, &node, &inherited)?;
            let rewritten =
                change_body(&element[text.span.clone()], change, &scope, &mut inserted)?;
            let mut splices = Splices::new();
            splices.replace(text.span.clone(), rewritten);
            splices.apply(element)?
        },
    };
    let length = xml.len() - span.len() + replacement.len();
    if length > max_output_bytes {
        return Err(Error::Limit {
            kind: crate::opened::LimitKind::Codec(crate::opened::CodecLimitKind::OutputBytes),
            observed: length,
            maximum: max_output_bytes,
        });
    }
    let mut candidate = Vec::new();
    candidate
        .try_reserve_exact(length)
        .map_err(|source| Error::Allocation {
            resource: "opened-presentation text structure output",
            source,
        })?;
    candidate.extend_from_slice(&xml[..span.start]);
    candidate.extend_from_slice(&replacement);
    candidate.extend_from_slice(&xml[span.end..]);
    let published = crate::shape::Scene::read(&candidate, shape_limits)?;
    if published.is_rewritten() || published.len() != original.len() {
        return Err(Error::Invalid(
            "opened-presentation text structure edit changed the semantic shape graph".into(),
        ));
    }
    for index in 0..original.len() {
        if original.at(index)?.id() != published.at(index)?.id() {
            return Err(Error::Invalid(
                "opened-presentation text structure edit changed shape identities".into(),
            ));
        }
    }
    Ok((candidate, inserted))
}
