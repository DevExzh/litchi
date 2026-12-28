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

/// Outermost wrappers only, in source order, on an admitted slide.
pub(in crate::opened) fn alternate_offsets(xml: &[u8]) -> Result<Vec<usize>> {
    let mut reader = NsReader::from_reader(xml);
    let origin = ReaderOrigin::of(xml);
    let mut starts = Vec::new();
    loop {
        let start = position(&reader, origin)?;
        match reader.read_event()? {
            Event::Start(tag) if wrapper(reader.resolver(), &tag) => {
                starts.push(start);
                reader.read_to_end(tag.name())?;
            },
            Event::Empty(tag) if wrapper(reader.resolver(), &tag) => starts.push(start),
            Event::Eof => return Ok(starts),
            _ => {},
        }
    }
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
