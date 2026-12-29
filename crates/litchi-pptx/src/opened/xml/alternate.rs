//! A compatibility choice and its fallback represent the same drawing.
//! Their local IDs may coincide, but two IDs in one branch may not.
use super::{
    BytesStart, Event, HashSet, Namespace, NamespaceResolver, NsReader, Range, ReaderOrigin,
    ResolveResult, Result, position,
};

const MC: &[u8] = b"http://schemas.openxmlformats.org/markup-compatibility/2006";

pub(super) fn enclosing(xml: &[u8], start: usize) -> Result<Option<Range<usize>>> {
    if memchr::memmem::find(xml, b"AlternateContent").is_none() {
        return Ok(None);
    }
    let mut reader = NsReader::from_reader(xml);
    let origin = ReaderOrigin::of(xml);
    while position(&reader, origin)? < start {
        let before = position(&reader, origin)?;
        let event = crate::namespace::reader::identity_event(&mut reader)?;
        if let Event::Start(tag) = event {
            if wrapper(reader.resolver(), &tag) {
                reader.read_to_end(tag.name())?;
                let end = position(&reader, origin)?;
                if end > start {
                    return Ok(Some(before..end));
                }
            }
        } else if matches!(event, Event::Eof) {
            break;
        }
    }
    Ok(None)
}

fn wrapper(resolver: &NamespaceResolver, tag: &BytesStart<'_>) -> bool {
    tag.local_name().as_ref() == b"AlternateContent"
        && matches!(
            resolver.resolve_element(tag.name()).0,
            ResolveResult::Bound(Namespace(MC))
        )
}

#[derive(Default)]
pub(super) struct Branches(Vec<Choice>);

struct Choice {
    depth: usize,
    outer: HashSet<u32>,
    members: HashSet<u32>,
}

impl Branches {
    pub(super) fn start(
        &mut self,
        depth: usize,
        resolver: &NamespaceResolver,
        tag: &BytesStart<'_>,
        ids: &mut HashSet<u32>,
    ) {
        if wrapper(resolver, tag) {
            self.0.push(Choice {
                depth,
                outer: std::mem::take(ids),
                members: HashSet::new(),
            });
        }
    }

    pub(super) fn end(&mut self, depth: usize, ids: &mut HashSet<u32>) -> Result<()> {
        if let Some(choice) = self.0.last_mut() {
            if depth == choice.depth + 1 {
                choice.members.extend(ids.drain());
            } else if depth == choice.depth {
                let mut closed = self.0.pop().expect("open compatibility choice");
                if !closed.outer.is_disjoint(&closed.members) {
                    return Err(super::alternate_error());
                }
                closed.outer.extend(closed.members);
                *ids = closed.outer;
            }
        }
        Ok(())
    }
}

/// Only a control's fallback picture may omit the VML shape reference.
/// Track how much of its path is open, including across sibling choices.
#[derive(Default)]
pub(super) struct ControlFallback {
    depth: usize,
    matched: usize,
}

impl ControlFallback {
    pub(super) fn visit(&mut self, ns: &ResolveResult<'_>, event: &Event<'_>) -> bool {
        match event {
            Event::Start(tag) => {
                let parent = self.depth;
                self.depth += 1;
                if self.matched != parent {
                    return false;
                }
                let matches = match (parent, tag.local_name().as_ref()) {
                    (0, b"sld") | (1, b"cSld") | (2, b"controls") => {
                        super::is_presentation_namespace(ns)
                    },
                    (3, b"AlternateContent") | (4, b"Fallback") => {
                        matches!(ns, ResolveResult::Bound(Namespace(MC)))
                    },
                    (5, b"control") => return super::is_presentation_namespace(ns),
                    _ => false,
                };
                self.matched += usize::from(matches);
            },
            Event::End(_) => {
                self.depth = self.depth.saturating_sub(1);
                self.matched = self.matched.min(self.depth);
            },
            _ => {},
        }
        false
    }
}
