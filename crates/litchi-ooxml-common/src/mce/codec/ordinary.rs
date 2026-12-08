//! Start tags whose names and values survive preprocessing verbatim.

use super::{Frame, Limits, Mode, Scope, UriId, expand_parts, resolver};
use crate::xml::attributes::BytesStartExt as _;
use quick_xml::events::BytesStart;

/// Only short names are cached. Each hit compares the whole qualified name.
/// The cache lives for one part and is invalidated on entering or leaving
/// the full processor's frames, where scope or directives can change.
const NAME_BYTES: usize = 24;
const SLOTS: usize = 32;
const INLINE_ATTRIBUTES: usize = 8;

#[derive(Clone, Copy, Default)]
struct Name {
    bytes: [u8; NAME_BYTES],
    len: usize,
    local_start: usize,
    uri: UriId,
    generation: usize,
}

#[derive(Default)]
pub(super) struct OrdinaryNames {
    elements: [Name; SLOTS],
    attributes: [Name; SLOTS],
    generation: usize,
}

impl OrdinaryNames {
    pub(super) fn reset(&mut self) {
        // Each reset consumes a distinct tag in this byte slice.
        self.generation += 1;
    }

    /// A miss falls back to the full start handler before emitting anything.
    /// The only inherited frame we elide is an active, ordinary emitted
    /// element with exactly its parent's namespace and directive context.
    pub(super) fn can_copy(
        &mut self,
        element: &BytesStart<'_>,
        parent: &Frame,
        scope: &Scope,
        limits: &Limits,
    ) -> bool {
        if !matches!(parent.mode, Mode::Emit) || !parent.active || parent.ctx.opaque {
            return false;
        }
        let name = element.name();
        if self
            .ordinary_name(name.as_ref(), true, parent, scope)
            .is_none()
        {
            return false;
        }
        if element.attributes_raw().is_empty() {
            return true;
        }

        let mut seen = [(0, &[][..]); INLINE_ATTRIBUTES];
        for (index, attribute) in element.unchecked_attributes().enumerate() {
            if index >= INLINE_ATTRIBUTES || index >= limits.max_attributes_per_element {
                return false;
            }
            let Ok(attribute) = attribute else {
                return false;
            };
            let Some(expanded) =
                self.ordinary_name(attribute.key.into_inner(), false, parent, scope)
            else {
                return false;
            };
            // Equality of expanded names covers both a repeated lexical name
            // and two aliases of the same namespace.
            if seen[..index].contains(&expanded) {
                return false;
            }
            seen[index] = expanded;
            // Printable ASCII without markup needs neither decoding nor XML
            // attribute normalization. Anything else takes the checked path,
            // including unknown entities and malformed UTF-8.
            if !attribute
                .value
                .iter()
                .all(|&b| matches!(b, b' '..=b'~') && b != b'&' && b != b'<')
            {
                return false;
            }
        }
        true
    }

    fn ordinary_name<'a>(
        &mut self,
        name: &'a [u8],
        element: bool,
        parent: &Frame,
        scope: &Scope,
    ) -> Option<(UriId, &'a [u8])> {
        let (&last, _) = name.split_last()?;
        let slots = if element {
            &mut self.elements
        } else {
            &mut self.attributes
        };
        let index = (name.len().wrapping_mul(7) ^ usize::from(last)) % SLOTS;
        let slot = &mut slots[index];
        if slot.generation == self.generation && slot.bytes.get(..slot.len) == Some(name) {
            return Some((slot.uri, &name[slot.local_start..]));
        }
        if !element && (name == b"xmlns" || name.starts_with(b"xmlns:")) {
            return None;
        }
        let qname = std::str::from_utf8(name).ok()?;
        let (namespace, local) =
            expand_parts(qname, resolver(scope, &parent.ctx.ns), element).ok()?;
        let uri = namespace.id;
        if scope.is_mce(uri)
            || (element && scope.has_extensions(uri))
            || (!scope.understood(uri) && parent.ctx.is_ignorable(uri))
        {
            return None;
        }
        let local_start = name.len() - local.len();
        if let Some(bytes) = slot.bytes.get_mut(..name.len()) {
            bytes.copy_from_slice(name);
            slot.len = name.len();
            slot.local_start = local_start;
            slot.uri = uri;
            slot.generation = self.generation;
        }
        Some((uri, local.as_bytes()))
    }
}
