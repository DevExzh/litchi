//! The runs a positional run address (`r[N]`) counts.

use litchi_core::xml::ReaderOrigin;
use quick_xml::events::{BytesStart, Event};
use quick_xml::name::ResolveResult;
use quick_xml::reader::NsReader;
use smallvec::SmallVec;

use crate::error::{Error, Result};

use super::super::model::{Paragraph, Run};
use super::symbol::is_removed;
use super::xml::is_fragment_word_name;

/// Deepest element nesting accepted, as [`Paragraph::inlines`] accepts.
const MAX_DEPTH: usize = 128;
/// Most elements visited, as [`Paragraph::inlines`] visits.
const MAX_ELEMENTS: usize = 1_000_000;

/// An open element of the paragraph.
#[derive(Clone, Copy)]
enum Frame {
    /// A candidate run, by its index in the candidate list.
    Run(usize),
    Wrapper,
    Hyperlink(usize, usize),
    /// First candidate in a link when resolving a paragraph-relative add.
    LinkEdge(usize),
    /// A tracked deletion or the source of a move.
    Removed,
    /// An element whose runs are not addressed as the paragraph's runs.
    Excluding,
    /// Anything else.
    Other,
}

/// The physical owner of a positional run in a paragraph.
#[derive(Debug, Clone, PartialEq, Eq)]
#[non_exhaustive]
pub enum RunLocation {
    /// A direct run, including earlier direct comment-reference runs in its position.
    Direct(litchi_core::Position),
    /// A direct hyperlink and its direct run, each counted among physical siblings.
    Hyperlink(litchi_core::Position, litchi_core::Position),
    /// A run inside smart tags, insertions or custom XML. The byte range is relative
    /// to this paragraph's source and may only be used with those same bytes.
    Wrapped(std::ops::Range<usize>),
}

#[derive(Clone, Copy, PartialEq, Eq)]
enum EditKind {
    Format,
    Structure,
    ParagraphAfter,
}

/// A run found in document order, with whether it is addressable.
struct Candidate {
    location: Option<RunLocation>,
    start: usize,
    end: usize,
    addressable: bool,
    removed: bool,
    namespaces: Option<crate::namespace::NamespaceBindings>,
}

/// How the walk treats an element.
enum Role {
    Run,
    Excluding,
    CommentReference,
    Other,
}

fn role(
    reader: &NsReader<&[u8]>,
    element: &BytesStart<'_>,
    fragment_prefix: &Option<Option<Vec<u8>>>,
) -> Role {
    let local = element.local_name();
    match local.as_ref() {
        // `OfficeCLI` matches these by local name in any namespace.
        b"AlternateContent" | b"Choice" | b"Fallback" => Role::Excluding,
        name @ (b"r" | b"sdt" | b"fldSimple" | b"txbxContent" | b"commentReference") => {
            let (namespace, _) = reader.resolver().resolve_element(element.name());
            if !is_fragment_word_name(&namespace, element.name(), name, fragment_prefix) {
                return Role::Other;
            }
            match name {
                b"r" => Role::Run,
                b"commentReference" => Role::CommentReference,
                _ => Role::Excluding,
            }
        },
        _ => Role::Other,
    }
}

impl Paragraph {
    /// Return the runs a positional run address (`r[N]`) counts, in
    /// document order.
    ///
    /// This is the run set `OfficeCLI` resolves `/…/p[N]/r[M]` against: every
    /// WordprocessingML run inside the paragraph, at any depth, except
    ///
    /// - a run with a direct `w:commentReference` child (a comment's
    ///   reference mark);
    /// - a run inside an inline content control (`w:sdt`);
    /// - a run inside a simple field (`w:fldSimple`);
    /// - a run inside a text box (`w:txbxContent`) within the paragraph;
    /// - a run inside markup-compatibility alternatives
    ///   (`AlternateContent`, `Choice` or `Fallback`, matched by local name
    ///   as `OfficeCLI` matches them).
    ///
    /// Runs inside hyperlinks, tracked changes, smart tags, custom XML,
    /// bidirectional wrappers and Office Math are counted, and so are the
    /// base and guide runs of a phonetic guide (`w:ruby`), each after the
    /// run that contains it. Only the paragraph's own XML is consulted: a
    /// paragraph inside a text box that itself sits in an inline content
    /// control keeps its runs here, where `OfficeCLI`, which also inspects
    /// the ancestors outside the paragraph, would drop them.
    ///
    /// [`Self::runs`] is a different set, the outermost runs of the
    /// paragraph; it keeps comment-reference runs and runs inside content
    /// controls, simple fields and alternatives, and never returns a run
    /// nested in another run.
    ///
    /// ```
    /// use litchi_docx::Paragraph;
    ///
    /// let paragraph = Paragraph::new(
    ///     br#"<w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:r><w:t>one</w:t></w:r><w:fldSimple w:instr="PAGE"><w:r><w:t>2</w:t></w:r></w:fldSimple><w:hyperlink w:anchor="a"><w:r><w:t>three</w:t></w:r></w:hyperlink><w:r><w:commentReference w:id="0"/></w:r></w:p>"#.to_vec(),
    /// );
    /// let texts: Vec<String> = paragraph
    ///     .addressable_runs()?
    ///     .iter()
    ///     .map(|run| run.text())
    ///     .collect::<Result<_, _>>()?;
    /// assert_eq!(texts, ["one", "three"]);
    /// assert_eq!(paragraph.runs()?.len(), 4);
    /// # Ok::<(), litchi_docx::Error>(())
    /// ```
    ///
    /// # Errors
    ///
    /// Returns an error for paragraph XML that is malformed, unterminated,
    /// nested deeper than 128 elements, larger than a million elements, or
    /// whose root is not a WordprocessingML `w:p`, or for an execution limit
    /// of a source-backed paragraph.
    pub fn addressable_runs(&self) -> Result<SmallVec<[Run; 8]>> {
        let source = self.xml_data.xml_ref()?;
        let candidates = self.run_candidates::<false>(EditKind::Format)?;
        let mut runs = SmallVec::new();
        for candidate in candidates.iter().filter(|candidate| candidate.addressable) {
            Self::push_run_slice(&mut runs, &source, candidate.start, candidate.end)?;
            if let Some(run) = runs.last_mut() {
                run.namespaces.clone_from(&candidate.namespaces);
                run.removed = candidate.removed;
            }
        }
        Ok(runs)
    }

    /// The path ordinal of a new run inserted before a direct run, or at
    /// the end for `None`. Tracked runs count here and comment references do not.
    ///
    /// # Errors
    /// Returns the same XML and resource errors as [`Self::addressable_runs`].
    pub fn run_insertion_ordinal(
        &self,
        before: Option<litchi_core::Position>,
    ) -> Result<litchi_core::Position> {
        self.run_anchor_ordinal(before.into())
    }

    /// Count visible runs before the physical insertion point. For an
    /// `After` anchor, include the base and guide runs inside a ruby run.
    ///
    /// # Errors
    /// Returns the same XML and resource errors as [`Self::addressable_runs`].
    #[doc(hidden)]
    pub fn run_anchor_ordinal(
        &self,
        anchor: crate::document::RunAnchor,
    ) -> Result<litchi_core::Position> {
        use crate::document::RunAnchor;
        let candidates = self.run_candidates::<true>(EditKind::Format)?;
        let at = match anchor {
            RunAnchor::End => None,
            RunAnchor::Before(run) | RunAnchor::After(run) => candidates
                .iter()
                .find(|c| c.location == Some(RunLocation::Direct(run)))
                .map(|c| {
                    if matches!(anchor, RunAnchor::After(_)) {
                        c.end
                    } else {
                        c.start
                    }
                }),
        };
        let count = candidates
            .iter()
            .take_while(|candidate| at.is_none_or(|edge| candidate.start < edge))
            .filter(|candidate| candidate.addressable)
            .count();
        Ok(litchi_core::Position::new(count))
    }

    /// Locate an addressable run in this paragraph's own markup. Returns `None`
    /// for a missing run or a wrapper whose edit ownership is ambiguous.
    ///
    /// # Errors
    /// Returns the same XML and resource errors as [`Self::addressable_runs`].
    pub fn run_location(&self, position: litchi_core::Position) -> Result<Option<RunLocation>> {
        Ok(self
            .run_candidates::<true>(EditKind::Format)?
            .into_iter()
            .filter(|c| c.addressable)
            .nth(position.get())
            .and_then(|c| {
                c.location.map(|location| match location {
                    RunLocation::Wrapped(_) => RunLocation::Wrapped(c.start..c.end),
                    other => other,
                })
            }))
    }

    /// A new run can share its anchor's insertion. Moving an existing
    /// run across that revision boundary would change its history.
    pub(crate) fn structural_run(
        &self,
        position: litchi_core::Position,
        insertion: Option<crate::document::RunAnchor>,
    ) -> Result<Option<(std::ops::Range<usize>, litchi_core::Position)>> {
        let kind = match insertion {
            Some(crate::document::RunAnchor::After(_)) => EditKind::ParagraphAfter,
            Some(_) => EditKind::Format,
            None => EditKind::Structure,
        };
        let candidates = self.run_candidates::<true>(kind)?;
        let mut visible = candidates.iter().filter(|c| c.addressable);
        let Some(run) = visible.nth(position.get()).filter(|c| c.location.is_some()) else {
            return Ok(None);
        };
        // A ruby run may itself contain other addressable runs.
        let after = position.get() + 1 + visible.take_while(|c| c.start < run.end).count();
        Ok(Some((
            run.start..run.end,
            litchi_core::Position::new(after),
        )))
    }

    /// Byte offsets of [`Self::addressable_runs`] in this paragraph's XML.
    /// Use only with the original paragraph bytes and namespace bindings.
    ///
    /// # Errors
    /// Returns the same XML and resource errors as [`Self::addressable_runs`].
    pub fn addressable_run_starts(&self) -> Result<impl Iterator<Item = usize>> {
        Ok(self
            .run_candidates::<true>(EditKind::Structure)?
            .into_iter()
            .filter(|run| run.addressable)
            .map(|run| run.start))
    }

    fn run_candidates<const LOCATE: bool>(
        &self,
        edit: EditKind,
    ) -> Result<SmallVec<[Candidate; 8]>> {
        let xml = self.xml_bytes();
        let source = self.xml_data.xml_ref()?;
        let _parser_admission = source.parser_admission()?;
        let mut reader = NsReader::from_reader(xml);
        let inherited = self.xml_data.inherited_namespaces()?;
        for (prefix, namespace) in inherited.iter() {
            let prefix = prefix.as_deref().map_or(
                quick_xml::name::PrefixDeclaration::Default,
                quick_xml::name::PrefixDeclaration::Named,
            );
            reader
                .resolver_mut()
                .add(prefix, quick_xml::name::Namespace(namespace))
                .map_err(|_| Error::Xml("invalid inherited paragraph namespace".into()))?;
        }
        let origin = ReaderOrigin::of(xml);
        let mut fragment_prefix: Option<Option<Vec<u8>>> = None;
        let mut stack: SmallVec<[Frame; 32]> = SmallVec::new();
        let mut candidates: SmallVec<[Candidate; 8]> = SmallVec::new();
        let mut direct = 0;
        let mut links = 0;
        let mut excluding = 0usize;
        let mut namespaces = crate::namespace::NamespaceCapture::default();
        let mut elements = 0usize;
        let mut saw_root = false;

        loop {
            let event_start = origin.offset(reader.buffer_position()).ok_or_else(|| {
                Error::InvalidFormat("Word paragraph offset does not fit usize".into())
            })?;
            let event = reader
                .read_event()
                .map_err(|_| Error::Xml("malformed addressable-run XML".into()))?;
            let event_end = origin.offset(reader.buffer_position()).ok_or_else(|| {
                Error::InvalidFormat("Word paragraph offset does not fit usize".into())
            })?;
            let (element, empty) = match event {
                Event::Start(element) => (element, false),
                Event::Empty(element) => (element, true),
                Event::End(_) => {
                    match stack.pop() {
                        Some(Frame::Run(index)) => candidates[index].end = event_end,
                        Some(Frame::Excluding) => excluding -= 1,
                        Some(Frame::LinkEdge(first)) => {
                            // Only an add under the paragraph extends the last
                            // visible run's insertion boundary past the link.
                            if let Some(last) =
                                candidates[first..].iter_mut().rfind(|c| c.addressable)
                            {
                                last.location = Some(RunLocation::Wrapped(last.start..event_end));
                                last.end = event_end;
                            }
                        },
                        Some(
                            Frame::Wrapper | Frame::Hyperlink(..) | Frame::Removed | Frame::Other,
                        ) => {},
                        None => {
                            return Err(Error::InvalidFormat(
                                "invalid Word paragraph nesting".into(),
                            ));
                        },
                    }
                    continue;
                },
                Event::Eof if !stack.is_empty() => {
                    return Err(Error::InvalidFormat(
                        "unterminated Word paragraph XML".into(),
                    ));
                },
                Event::Eof => break,
                Event::DocType(_) => {
                    return Err(Error::Xml("DOCTYPE is forbidden in paragraph XML".into()));
                },
                Event::Text(ref text)
                    if stack.is_empty() && !text.as_ref().iter().all(u8::is_ascii_whitespace) =>
                {
                    return Err(Error::Xml("text outside the paragraph XML root".into()));
                },
                Event::CData(_) | Event::GeneralRef(_) if stack.is_empty() => {
                    return Err(Error::Xml("content outside the paragraph XML root".into()));
                },
                Event::Text(_)
                | Event::CData(_)
                | Event::Comment(_)
                | Event::Decl(_)
                | Event::PI(_)
                | Event::GeneralRef(_) => continue,
            };

            crate::properties::audit_attributes(&element, reader.resolver(), reader.decoder())?;
            elements += 1;
            if elements > MAX_ELEMENTS {
                return Err(Error::InvalidFormat(format!(
                    "Word paragraph exceeds {MAX_ELEMENTS} elements"
                )));
            }
            if stack.is_empty() {
                if saw_root {
                    return Err(Error::InvalidFormat(
                        "paragraph fragment contains multiple roots".into(),
                    ));
                }
                let (namespace, _) = reader.resolver().resolve_element(element.name());
                if !matches!(namespace, ResolveResult::Bound(_)) {
                    fragment_prefix = Some(
                        element
                            .name()
                            .prefix()
                            .map(|prefix| prefix.into_inner().to_vec()),
                    );
                }
                if !is_fragment_word_name(&namespace, element.name(), b"p", &fragment_prefix) {
                    return Err(Error::InvalidFormat(
                        "paragraph XML has no WordprocessingML root".into(),
                    ));
                }
                saw_root = true;
                if !empty {
                    stack.push(Frame::Other);
                }
                continue;
            }
            if !empty && stack.len() >= MAX_DEPTH {
                return Err(Error::InvalidFormat(format!(
                    "Word paragraph nesting exceeds the {MAX_DEPTH} depth limit"
                )));
            }

            let frame = match role(&reader, &element, &fragment_prefix) {
                Role::Run => {
                    let location = if !LOCATE {
                        None
                    } else if stack.len() == 1 {
                        let position = litchi_core::Position::new(direct);
                        direct += 1;
                        Some(RunLocation::Direct(position))
                    } else if let Some(Frame::Hyperlink(link, next)) = stack.last_mut() {
                        let position = litchi_core::Position::new(*next);
                        *next += 1;
                        Some(RunLocation::Hyperlink(
                            litchi_core::Position::new(*link),
                            position,
                        ))
                    } else if matches!(stack.last(), Some(Frame::LinkEdge(_)))
                        || stack[1..]
                            .iter()
                            .all(|frame| matches!(frame, Frame::Wrapper))
                    {
                        Some(RunLocation::Wrapped(0..0))
                    } else {
                        None
                    };
                    candidates.push(Candidate {
                        location,
                        start: event_start,
                        end: event_end,
                        addressable: excluding == 0,
                        removed: stack.iter().any(|frame| matches!(frame, Frame::Removed)),
                        namespaces: if !LOCATE && excluding == 0 {
                            Some(namespaces.capture_reusing(reader.resolver(), Some(&inherited))?)
                        } else {
                            None
                        },
                    });
                    Frame::Run(candidates.len() - 1)
                },
                Role::Excluding => {
                    if !empty {
                        excluding += 1;
                    }
                    Frame::Excluding
                },
                Role::CommentReference => {
                    if let Some(Frame::Run(index)) = stack.last() {
                        candidates[*index].addressable = false;
                    }
                    Frame::Other
                },
                Role::Other if LOCATE => {
                    let (namespace, local) = reader.resolver().resolve_element(element.name());
                    if !is_fragment_word_name(
                        &namespace,
                        element.name(),
                        local.as_ref(),
                        &fragment_prefix,
                    ) {
                        Frame::Other
                    } else if local.as_ref() == b"hyperlink"
                        && edit == EditKind::ParagraphAfter
                        && stack[1..]
                            .iter()
                            .all(|frame| matches!(frame, Frame::Wrapper))
                    {
                        Frame::LinkEdge(candidates.len())
                    } else if local.as_ref() == b"hyperlink" && stack.len() == 1 {
                        let link = links;
                        links += 1;
                        Frame::Hyperlink(link, 0)
                    } else if matches!(local.as_ref(), b"customXml" | b"smartTag")
                        || (edit != EditKind::Structure && local.as_ref() == b"ins")
                    {
                        Frame::Wrapper
                    } else {
                        Frame::Other
                    }
                },
                Role::Other if is_removed(element.local_name().as_ref()) => Frame::Removed,
                Role::Other => Frame::Other,
            };
            if !empty {
                stack.push(frame);
            }
        }

        if !saw_root {
            return Err(Error::InvalidFormat(
                "paragraph XML has no WordprocessingML root".into(),
            ));
        }
        Ok(candidates)
    }
}

#[cfg(test)]
#[path = "addressable_tests.rs"]
mod tests;
