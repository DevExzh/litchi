#![expect(
    clippy::shadow_reuse,
    reason = "parser bindings are intentionally refined after validation"
)]
//! Zero-copy paragraph child traversal.

use crate::error::{Error, Result};
use crate::smart_tag::SmartTag;
use litchi_core::XmlSlice;
use litchi_core::xml::ReaderOrigin;
use quick_xml::events::Event;
use quick_xml::name::ResolveResult;
use quick_xml::reader::NsReader;
use smallvec::SmallVec;
use std::sync::Arc;

use super::super::model::{Paragraph, Run, XmlRef};
use super::symbol::is_removed;
use super::xml::is_fragment_word_name;

impl Paragraph {
    /// Get an iterator over the runs in this paragraph.
    ///
    /// Each run represents a `<w:r>` element and may have different formatting.
    ///
    /// # Performance
    ///
    /// Uses namespace-aware streaming boundary detection and shared XML slices.
    ///
    /// # Errors
    ///
    /// Returns an error if the operation cannot be completed.
    pub fn runs(&self) -> Result<SmallVec<[Run; 8]>> {
        enum RunEvent {
            Start,
            NestedStart,
            Empty,
            End,
            Eof,
            Other,
        }

        let xml_bytes = self.xml_bytes();
        let source = self.xml_data.xml_ref()?;
        let _parser_admission = source.parser_admission()?;
        let mut reader = NsReader::from_reader(xml_bytes);
        let inherited = self.xml_data.inherited_namespaces()?;
        for (prefix, namespace) in inherited.iter() {
            let prefix = prefix.as_deref().map_or(
                quick_xml::name::PrefixDeclaration::Default,
                quick_xml::name::PrefixDeclaration::Named,
            );
            reader
                .resolver_mut()
                .add(prefix, quick_xml::name::Namespace(namespace))
                .map_err(|_| Error::Xml("invalid inherited run namespace".into()))?;
        }
        let mut namespaces = crate::namespace::NamespaceCapture::with_inherited(&inherited);
        let origin = ReaderOrigin::of(xml_bytes);
        let mut runs = SmallVec::new();
        let mut run_start = None;
        let mut run_depth = 0usize;
        let mut removed = 0usize;
        let mut fragment_prefix: Option<Option<Vec<u8>>> = None;

        loop {
            let event_start = origin.offset(reader.buffer_position()).ok_or_else(|| {
                Error::InvalidFormat("Word paragraph offset does not fit usize".to_string())
            })?;
            let event = {
                let (namespace, event) = reader
                    .read_resolved_event()
                    .map_err(|error| Error::Xml(error.to_string()))?;
                match event {
                    Event::Start(ref element)
                        if fragment_prefix.is_none()
                            && element.local_name().as_ref() == b"p"
                            && !matches!(namespace, ResolveResult::Bound(_)) =>
                    {
                        fragment_prefix = Some(
                            element
                                .name()
                                .prefix()
                                .map(|prefix| prefix.into_inner().to_vec()),
                        );
                        RunEvent::Other
                    },
                    Event::Start(_) if run_start.is_some() => RunEvent::NestedStart,
                    Event::Start(element)
                        if is_fragment_word_name(
                            &namespace,
                            element.name(),
                            b"r",
                            &fragment_prefix,
                        ) =>
                    {
                        RunEvent::Start
                    },
                    Event::Start(ref element) if is_removed(element.local_name().as_ref()) => {
                        removed += 1;
                        RunEvent::Other
                    },
                    Event::End(ref element)
                        if run_start.is_none() && is_removed(element.local_name().as_ref()) =>
                    {
                        removed = removed.saturating_sub(1);
                        RunEvent::Other
                    },
                    Event::Empty(element)
                        if run_start.is_none()
                            && is_fragment_word_name(
                                &namespace,
                                element.name(),
                                b"r",
                                &fragment_prefix,
                            ) =>
                    {
                        RunEvent::Empty
                    },
                    Event::End(_) if run_start.is_some() => RunEvent::End,
                    Event::Eof => RunEvent::Eof,
                    Event::Start(_)
                    | Event::End(_)
                    | Event::Empty(_)
                    | Event::Text(_)
                    | Event::CData(_)
                    | Event::Comment(_)
                    | Event::Decl(_)
                    | Event::PI(_)
                    | Event::DocType(_)
                    | Event::GeneralRef(_) => RunEvent::Other,
                }
            };
            let event_end = origin.offset(reader.buffer_position()).ok_or_else(|| {
                Error::InvalidFormat("Word paragraph offset does not fit usize".to_string())
            })?;

            match event {
                RunEvent::Start => {
                    run_start = Some(event_start);
                    run_depth = 1;
                },
                RunEvent::NestedStart => {
                    run_depth = run_depth.checked_add(1).ok_or_else(|| {
                        Error::InvalidFormat("Word run nesting is too deep".to_string())
                    })?;
                },
                RunEvent::Empty => {
                    Self::push_run_slice(&mut runs, &source, event_start, event_end)?;
                    if let Some(run) = runs.last_mut() {
                        run.namespaces = Some(namespaces.capture(reader.resolver())?);
                        run.removed = removed > 0;
                    }
                },
                RunEvent::End => {
                    run_depth = run_depth.checked_sub(1).ok_or_else(|| {
                        Error::InvalidFormat("invalid Word run nesting".to_string())
                    })?;
                    if run_depth == 0 {
                        let Some(start) = run_start.take() else {
                            return Err(Error::InvalidFormat(
                                "missing Word run start offset".to_string(),
                            ));
                        };
                        Self::push_run_slice(&mut runs, &source, start, event_end)?;
                        if let Some(run) = runs.last_mut() {
                            run.namespaces = Some(namespaces.capture(reader.resolver())?);
                            run.removed = removed > 0;
                        }
                    }
                },
                RunEvent::Eof if run_start.is_some() => {
                    return Err(Error::InvalidFormat("unterminated Word run".to_string()));
                },
                RunEvent::Eof => break,
                RunEvent::Other => {},
            }
        }

        Ok(runs)
    }

    /// Return all run-level smart tags in document order, including nested tags.
    ///
    /// # Errors
    ///
    /// Returns an error if the operation cannot be completed.
    pub fn smart_tags(&self) -> Result<Vec<SmartTag>> {
        enum SmartTagEvent {
            Start(bool),
            Empty(bool),
            End(bool),
            Eof,
            Other,
        }

        let xml_bytes = self.xml_bytes();
        let source = self.xml_data.xml_ref()?;
        let _parser_admission = source.parser_admission()?;
        let Some(source_slice) = source.as_unmanaged_slice() else {
            return Err(Error::refused(
                litchi_core::edit::RefusalKind::UnsupportedOperation,
                "paragraph.smart_tags",
                "managed paragraph views cannot detach smart-tag XmlSlice ownership",
            ));
        };
        let source_arc = source_slice.arc();
        let base_offset = source_slice.start();
        let mut reader = NsReader::from_reader(xml_bytes);
        for (prefix, namespace) in self.xml_data.inherited_namespaces()?.iter() {
            let prefix = prefix.as_deref().map_or(
                quick_xml::name::PrefixDeclaration::Default,
                quick_xml::name::PrefixDeclaration::Named,
            );
            reader
                .resolver_mut()
                .add(prefix, quick_xml::name::Namespace(namespace))
                .map_err(|_| Error::Xml("invalid inherited smart-tag namespace".into()))?;
        }
        let mut namespaces = crate::namespace::NamespaceCapture::default();
        let origin = ReaderOrigin::of(xml_bytes);
        let mut fragment_prefix: Option<Option<Vec<u8>>> = None;
        let mut depth = 0usize;
        let mut open_tags = Vec::new();
        let mut ranges = Vec::new();

        loop {
            let event_start = origin.offset(reader.buffer_position()).ok_or_else(|| {
                Error::InvalidFormat("Word smart-tag offset does not fit usize".into())
            })?;
            let event = {
                let (namespace, event) = reader
                    .read_resolved_event()
                    .map_err(|error| Error::Xml(error.to_string()))?;

                if fragment_prefix.is_none()
                    && let Event::Start(element) = &event
                    && element.local_name().as_ref() == b"p"
                    && !matches!(namespace, ResolveResult::Bound(_))
                {
                    fragment_prefix = Some(
                        element
                            .name()
                            .prefix()
                            .map(|prefix| prefix.into_inner().to_vec()),
                    );
                }

                match event {
                    Event::Start(element) => SmartTagEvent::Start(is_fragment_word_name(
                        &namespace,
                        element.name(),
                        b"smartTag",
                        &fragment_prefix,
                    )),
                    Event::Empty(element) => SmartTagEvent::Empty(is_fragment_word_name(
                        &namespace,
                        element.name(),
                        b"smartTag",
                        &fragment_prefix,
                    )),
                    Event::End(element) => SmartTagEvent::End(is_fragment_word_name(
                        &namespace,
                        element.name(),
                        b"smartTag",
                        &fragment_prefix,
                    )),
                    Event::Eof => SmartTagEvent::Eof,
                    Event::Text(_)
                    | Event::CData(_)
                    | Event::Comment(_)
                    | Event::Decl(_)
                    | Event::PI(_)
                    | Event::DocType(_)
                    | Event::GeneralRef(_) => SmartTagEvent::Other,
                }
            };
            let event_end = origin.offset(reader.buffer_position()).ok_or_else(|| {
                Error::InvalidFormat("Word smart-tag offset does not fit usize".into())
            })?;

            match event {
                SmartTagEvent::Start(is_smart_tag) => {
                    depth = depth.checked_add(1).ok_or_else(|| {
                        Error::InvalidFormat("Word XML nesting is too deep".into())
                    })?;
                    if is_smart_tag {
                        open_tags.push((
                            event_start,
                            depth,
                            namespaces.capture(reader.resolver())?,
                        ));
                    }
                },
                SmartTagEvent::Empty(true) => {
                    ranges.push((
                        event_start,
                        event_end,
                        namespaces.capture(reader.resolver())?,
                    ));
                },
                SmartTagEvent::End(is_smart_tag) => {
                    if is_smart_tag {
                        let Some((start, tag_depth, bindings)) = open_tags.pop() else {
                            return Err(Error::InvalidFormat(
                                "Word smart tag has no opening element".into(),
                            ));
                        };
                        if tag_depth != depth {
                            return Err(Error::InvalidFormat(
                                "invalid nested Word smart tag".into(),
                            ));
                        }
                        ranges.push((start, event_end, bindings));
                    }
                    depth = depth
                        .checked_sub(1)
                        .ok_or_else(|| Error::InvalidFormat("invalid Word XML nesting".into()))?;
                },
                SmartTagEvent::Eof if !open_tags.is_empty() || depth != 0 => {
                    return Err(Error::InvalidFormat(
                        "unterminated Word smart-tag XML".into(),
                    ));
                },
                SmartTagEvent::Eof => break,
                SmartTagEvent::Empty(_) | SmartTagEvent::Other => {},
            }
        }

        ranges.sort_unstable_by_key(|(start, _, _)| *start);
        ranges
            .into_iter()
            .map(|(start, end, bindings)| {
                let start = u32::try_from(start).map_err(|_source_error| {
                    Error::InvalidFormat("Word smart-tag offset exceeds u32".into())
                })?;
                let length = u32::try_from(end.checked_sub(start as usize).ok_or_else(|| {
                    Error::InvalidFormat("invalid Word smart-tag byte range".into())
                })?)
                .map_err(|_source_error| {
                    Error::InvalidFormat("Word smart-tag length exceeds u32".into())
                })?;
                let absolute_start = base_offset.checked_add(start).ok_or_else(|| {
                    Error::InvalidFormat("Word smart-tag absolute offset exceeds u32".into())
                })?;
                SmartTag::parse(
                    XmlSlice::new(Arc::clone(&source_arc), absolute_start, length),
                    bindings,
                )
            })
            .collect()
    }

    pub(super) fn push_run_slice(
        runs: &mut SmallVec<[Run; 8]>,
        source: &XmlRef,
        start: usize,
        end: usize,
    ) -> Result<()> {
        let start = u32::try_from(start).map_err(|_source_error| {
            Error::InvalidFormat("Word run offset exceeds u32".to_string())
        })?;
        let length = u32::try_from(
            end.checked_sub(start as usize)
                .ok_or_else(|| Error::InvalidFormat("invalid Word run byte range".to_string()))?,
        )
        .map_err(|_source_error| Error::InvalidFormat("Word run length exceeds u32".to_string()))?;
        let range = source
            .subrange(start, length)
            .ok_or_else(|| Error::InvalidFormat("Word run range exceeds source XML".to_string()))?;
        runs.push(Run::from_xml_ref(range));
        Ok(())
    }
}
