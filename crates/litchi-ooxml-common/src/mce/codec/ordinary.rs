//! Start tags whose names and values survive preprocessing verbatim.

use super::{Frame, Limits, Mode, Scope, Uri, UriId};
use crate::mce::admission::split_name;
use crate::xml::attributes::BytesStartExt as _;
use quick_xml::events::BytesStart;

const INLINE_ATTRIBUTES: usize = 8;
const CACHED_TAGS: usize = 128;
const CACHED_LAYOUTS: usize = 32;

#[derive(Clone, Copy, Default)]
struct CachedTag<'a> {
    tag: &'a [u8],
    generation: usize,
}

/// The literal bytes up to and including each opening attribute quote, and
/// the whitespace after the final closing quote. All names and punctuation
/// come from one tag already checked under the current scope and limits.
#[derive(Clone, Copy, Default)]
struct Layout<'a> {
    prefixes: [&'a [u8]; INLINE_ATTRIBUTES],
    count: usize,
    tail: &'a [u8],
    generation: usize,
}

impl<'a> Layout<'a> {
    fn remember(&mut self, mut tag: &'a [u8], generation: usize) {
        self.generation = 0;
        self.count = 0;
        for prefix in &mut self.prefixes {
            let Some(open) = memchr::memchr2(b'"', b'\'', tag) else {
                break;
            };
            let (literal, value) = tag.split_at(open + 1);
            let Some(close) = memchr::memchr(literal[open], value) else {
                return;
            };
            *prefix = literal;
            self.count += 1;
            tag = &value[close + 1..];
        }
        self.tail = tag;
        self.generation = generation;
    }

    fn matches(&self, mut tag: &[u8], generation: usize) -> bool {
        if self.generation != generation || self.count == 0 {
            return false;
        }
        for &prefix in &self.prefixes[..self.count] {
            let Some(value) = tag.strip_prefix(prefix) else {
                return false;
            };
            let quote = prefix[prefix.len() - 1];
            let Some(end) = value.iter().position(|&b| b == quote || !plain_byte(b)) else {
                return false;
            };
            if value[end] != quote {
                return false;
            }
            tag = &value[end + 1..];
        }
        tag == self.tail
    }
}

/// A small per-part cache. A hit compares the whole tag, or verifies its
/// exact punctuation and names while checking each new value. Entries borrow
/// from the source and expire whenever bindings or directives change.
pub(super) struct OrdinaryTags<'a> {
    tags: [CachedTag<'a>; CACHED_TAGS],
    layouts: [Layout<'a>; CACHED_LAYOUTS],
    generation: usize,
}

impl<'a> OrdinaryTags<'a> {
    pub(super) fn new() -> Self {
        Self {
            tags: [CachedTag::default(); CACHED_TAGS],
            layouts: [Layout::default(); CACHED_LAYOUTS],
            generation: 1,
        }
    }

    pub(super) fn reset(&mut self) {
        // Each reset consumes a distinct start or end tag in this byte slice.
        self.generation += 1;
    }

    /// Only an active emitted element can pass its unchanged context to a
    /// child without pushing a frame. On any uncertainty the full handler
    /// starts from the same event before anything has been emitted.
    pub(super) fn can_copy(
        &mut self,
        element: &BytesStart<'_>,
        tag: &'a [u8],
        parent: &Frame,
        scope: &Scope,
        limits: &Limits,
    ) -> bool {
        if !matches!(parent.mode, Mode::Emit) || !parent.active || parent.ctx.opaque {
            return false;
        }
        let Some(&last) = tag.last() else {
            return false;
        };
        let key = tag.len().wrapping_mul(7) ^ usize::from(tag[tag.len() / 2]) ^ usize::from(last);
        let entry = &mut self.tags[key % CACHED_TAGS];
        if entry.generation == self.generation && entry.tag == tag {
            return true;
        }

        let name = element.name();
        let Some(&last) = name.as_ref().last() else {
            return false;
        };
        let layout = &mut self.layouts
            [(name.as_ref().len().wrapping_mul(7) ^ usize::from(last)) % CACHED_LAYOUTS];
        let attributes = !element.attributes_raw().is_empty();
        if !(attributes && layout.matches(tag, self.generation)) {
            if !check(element, parent, scope, limits) {
                return false;
            }
            if attributes {
                layout.remember(tag, self.generation);
            }
        }
        *entry = CachedTag {
            tag,
            generation: self.generation,
        };
        true
    }
}

fn check(element: &BytesStart<'_>, parent: &Frame, scope: &Scope, limits: &Limits) -> bool {
    if ordinary_name(element.name().as_ref(), true, parent, scope).is_none() {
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
        let Some(expanded) = ordinary_name(attribute.key.into_inner(), false, parent, scope) else {
            return false;
        };
        // Equality covers both lexical duplicates and namespace aliases.
        if seen[..index].contains(&expanded) {
            return false;
        }
        seen[index] = expanded;
        if !attribute.value.iter().copied().all(plain_byte) {
            return false;
        }
    }
    true
}

/// Printable ASCII without markup needs neither decoding nor XML attribute
/// normalization. Other values go through the normal decoder, even on a
/// discarded element, retaining its UTF-8 and entity errors.
#[inline]
pub(super) fn plain_byte(b: u8) -> bool {
    matches!(b, b' '..=b'~') && b != b'&' && b != b'<'
}

fn ordinary_name<'a>(
    name: &'a [u8],
    element: bool,
    parent: &Frame,
    scope: &Scope,
) -> Option<(UriId, &'a [u8])> {
    if !element && (name == b"xmlns" || name.starts_with(b"xmlns:")) {
        return None;
    }
    let (prefix, local) = split_name(name).ok()?;
    let uri = if prefix.is_empty() {
        if element {
            scope.resolve("").unwrap_or(Uri::NONE).id
        } else {
            Uri::NONE.id
        }
    } else {
        scope.resolve(std::str::from_utf8(prefix).ok()?)?.id
    };
    if scope.is_mce(uri)
        || (element && scope.has_extensions(uri))
        || (!scope.understood(uri) && parent.ctx.is_ignorable(uri))
    {
        return None;
    }
    Some((uri, local))
}
