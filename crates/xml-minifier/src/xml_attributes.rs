//! Attribute iteration for readers that stop at a start tag's first attribute
//! error, with a worst case that stays bounded on hostile tags.
//!
//! quick-xml 0.41 checks a start tag's attribute names for duplicates by
//! default. It compares each name with the names before it while it has seen
//! at most 32; from the 33rd name on it pre-filters with a hash set and, on
//! every pre-filter hit, scans all the names before it. The pre-filter's
//! hasher is not keyed (`DefaultHasher::new()`), so a name hashes to the same
//! value in every process built with the same standard library: whoever writes
//! the tag chooses how often the pre-filter hits, and each hit costs a scan of
//! the tag's earlier names. The check's worst case therefore grows with the
//! square of the tag, and nothing but the tag's size bounds it where no
//! per-element limit applies.
//!
//! [`BytesStartExt::checked_attributes`] yields what quick-xml's checked
//! iterator (`BytesStart::attributes`) yields up to and including its first
//! error, and nothing after it. Short tags keep their name spans inline.
//! Larger lists use borrowed names, first in a vector and then in an
//! ordered map once there are more than 32 names. This costs `O(n log n)`
//! name comparisons for a tag with `n` attributes and preserves the first
//! error and its byte positions.
//!
//! A reader that skips attribute errors and reads on uses
//! `litchi_ooxml_common::xml::attributes::first_wins` instead, and a reader
//! that needs no duplicate check uses
//! [`BytesStartExt::unchecked_attributes`]. The workspace's `clippy.toml`
//! disallows quick-xml's checked iteration in the crates that read untrusted
//! OOXML and OLE2 XML, so a new call site has to choose one of the three.

use std::borrow::Cow;
use std::collections::btree_map::Entry;
use std::collections::{BTreeMap, BTreeSet};

use quick_xml::events::BytesStart;
use quick_xml::events::attributes::{AttrError, Attribute, Attributes};

/// Match the linear scan limit of quick-xml's checked iterator.
const QUICK_XML_LINEAR_NAMES: usize = 32;

/// Bounded attribute iteration for quick-xml start tags.
pub trait BytesStartExt {
    /// Iterate the tag's attributes as `BytesStart::attributes` does, up to
    /// and including the first error; nothing is yielded after it.
    ///
    /// Items and errors are the ones quick-xml's checked iterator yields,
    /// including `AttrError::Duplicated(position, first_position)` at the
    /// first repeated name, and a repeated name whose value is malformed is
    /// reported as a duplicate, as quick-xml checks a name before reading its
    /// value. The cost is a linear check for the first 32 names and
    /// `O(log n)` name comparisons for each later one; no name is hashed.
    fn checked_attributes(&self) -> CheckedAttributes<'_>;

    /// Iterate the tag's attributes without any duplicate check: quick-xml's
    /// iterator with `with_checks(false)`. Every occurrence of a repeated name
    /// is yielded as `Ok`, and lexical errors are yielded as quick-xml reports
    /// them, with its recovery after each.
    fn unchecked_attributes(&self) -> Attributes<'_>;
}

impl BytesStartExt for BytesStart<'_> {
    #[inline]
    fn checked_attributes(&self) -> CheckedAttributes<'_> {
        CheckedAttributes::new(self)
    }

    // The two calls quick-xml offers for an unchecked iterator.
    #[allow(clippy::disallowed_methods)]
    #[inline]
    fn unchecked_attributes(&self) -> Attributes<'_> {
        let mut attributes = self.attributes();
        attributes.with_checks(false);
        attributes
    }
}

/// The iterator [`BytesStartExt::checked_attributes`] returns.
#[derive(Clone, Debug)]
pub struct CheckedAttributes<'a> {
    tag: &'a BytesStart<'a>,
    attributes: Attributes<'a>,
    phase: Phase<'a>,
}

// Two bytes per span, plus the count, next offset and enum discriminant.
// This keeps the iterator state within two machine words on 32- and 64-bit
// platforms. Both key offsets fit whenever the end of the value fits.
const INLINE_NAMES: usize = size_of::<usize>() - 2;
const INLINE_TAG_BYTES: usize = u8::MAX as usize;

#[derive(Clone, Debug)]
enum Phase<'a> {
    Inline {
        names: [(u8, u8); INLINE_NAMES],
        used: u8,
        next: u8,
    },
    Large(Box<NameIndex<'a>>),
    Done,
}

#[derive(Clone, Debug, Default)]
struct NameIndex<'a> {
    linear: Vec<&'a [u8]>,
    ordered: BTreeMap<Name<'a>, usize>,
    next: usize,
}

impl<'a> NameIndex<'a> {
    fn insert(&mut self, tag: &[u8], key: &'a [u8]) -> Option<usize> {
        if self.ordered.is_empty() {
            if self.linear.len() < QUICK_XML_LINEAR_NAMES {
                if let Some(seen) = self.linear.iter().find(|&&old| old == key) {
                    return Some(offset_in(tag, seen));
                }
                self.linear.push(key);
                return None;
            }
            for name in self.linear.drain(..) {
                self.ordered.insert(Name(name), offset_in(tag, name));
            }
        }
        match self.ordered.entry(Name(key)) {
            Entry::Occupied(first) => Some(*first.get()),
            Entry::Vacant(entry) => {
                entry.insert(offset_in(tag, key));
                None
            },
        }
    }
}

impl<'a> CheckedAttributes<'a> {
    #[inline]
    fn new(tag: &'a BytesStart<'a>) -> Self {
        Self {
            tag,
            attributes: tag.unchecked_attributes(),
            phase: Phase::Inline {
                names: [(0, 0); INLINE_NAMES],
                used: 0,
                next: 0,
            },
        }
    }

    // Convert the saved spans directly to slices of the original start tag.
    // The lexer stays at the next attribute throughout both index changes.
    #[cold]
    fn check_indexed(&mut self, key: &'a [u8], end: usize) -> Option<usize> {
        if let Phase::Inline { names, used, .. } = &self.phase {
            let tag = self.tag;
            let mut index = Box::<NameIndex<'_>>::default();
            // Leave room for the rest of a typical wide tag.
            index.linear.reserve(QUICK_XML_LINEAR_NAMES / 2);
            for &(offset, length) in &names[..usize::from(*used)] {
                let pos = usize::from(offset);
                index.linear.push(&tag[pos..pos + usize::from(length)]);
            }
            self.phase = Phase::Large(index);
        }
        let Phase::Large(index) = &mut self.phase else {
            unreachable!("only an active attribute iterator can add a name");
        };
        index.next = end;
        index.insert(self.tag, key)
    }

    // quick-xml checks the name after the '=' and before the value. Recover
    // just the failing key when its value is malformed.
    #[cold]
    fn failure(&mut self, error: AttrError) -> AttrError {
        let phase = std::mem::replace(&mut self.phase, Phase::Done);
        if !matches!(
            error,
            AttrError::UnquotedValue(_)
                | AttrError::ExpectedValue(_)
                | AttrError::ExpectedQuote(..)
        ) {
            return error;
        }
        let next = match &phase {
            Phase::Inline { next, .. } => usize::from(*next),
            Phase::Large(index) => index.next,
            Phase::Done => return error,
        };
        if next == 0 {
            return error;
        }
        let Some((at, key)) = name_at(self.tag, next) else {
            return error;
        };
        let first = match phase {
            Phase::Inline { names, used, .. } => {
                names[..usize::from(used)].iter().find_map(|&(pos, len)| {
                    let pos = usize::from(pos);
                    (&self.tag[pos..pos + usize::from(len)] == key).then_some(pos)
                })
            },
            Phase::Large(index) => index.ordered.get(&Name(key)).copied().or_else(|| {
                index
                    .linear
                    .iter()
                    .find(|&&n| n == key)
                    .map(|n| offset_in(self.tag, n))
            }),
            Phase::Done => None,
        };
        first.map_or(error, |first| AttrError::Duplicated(at, first))
    }
}

impl<'a> Iterator for CheckedAttributes<'a> {
    type Item = Result<Attribute<'a>, AttrError>;

    #[inline]
    fn next(&mut self) -> Option<Self::Item> {
        if matches!(self.phase, Phase::Done) {
            return None;
        }
        let attr = match self.attributes.next()? {
            Ok(attr) => attr,
            Err(error) => return Some(Err(self.failure(error))),
        };
        let key = attr.key.into_inner();
        let at = offset_in(self.tag, key);
        let end = end_of(self.tag, &attr);
        if let Phase::Inline { names, used, next } = &mut self.phase
            && usize::from(*used) < INLINE_NAMES
            && end <= INLINE_TAG_BYTES
        {
            for &(pos, len) in &names[..usize::from(*used)] {
                let pos = usize::from(pos);
                if usize::from(len) == key.len() && &self.tag[pos..pos + key.len()] == key {
                    self.phase = Phase::Done;
                    return Some(Err(AttrError::Duplicated(at, pos)));
                }
            }
            names[usize::from(*used)] = (at as u8, key.len() as u8);
            *used += 1;
            *next = end as u8;
        } else if let Some(first) = self.check_indexed(key, end) {
            self.phase = Phase::Done;
            return Some(Err(AttrError::Duplicated(at, first)));
        }
        Some(Ok(attr))
    }
}

impl core::iter::FusedIterator for CheckedAttributes<'_> {}

/// The byte offset of `part` within `base`, of which it is a subslice.
fn offset_in(base: &[u8], part: &[u8]) -> usize {
    (part.as_ptr() as usize).wrapping_sub(base.as_ptr() as usize)
}

/// Where quick-xml looks for the attribute after `attribute`: just past the
/// closing quote of its value. quick-xml yields values borrowed from the tag.
fn end_of(base: &[u8], attribute: &Attribute<'_>) -> usize {
    debug_assert!(matches!(attribute.value, Cow::Borrowed(_)));
    let value = attribute.value.as_ref();
    offset_in(base, value)
        .saturating_add(value.len())
        .saturating_add(1)
}

/// The name of the attribute that starts at or after `from`, read the way
/// quick-xml reads it: skip whitespace, consume the first byte, then scan
/// up to `=` or whitespace; return the key and its position.
fn name_at(tag: &[u8], from: usize) -> Option<(usize, &[u8])> {
    let rest = tag.get(from..)?;
    let start = from + rest.iter().position(|byte| !is_whitespace(*byte))?;
    // quick-xml consumes the first non-whitespace byte before looking for
    // the delimiter. A leading `=` therefore belongs to the key.
    let after_first = &tag[start + 1..];
    let length = 1 + after_first
        .iter()
        .position(|byte| *byte == b'=' || is_whitespace(*byte))
        .unwrap_or(after_first.len());
    Some((start, &tag[start..start + length]))
}

/// quick-xml's whitespace: space, tab, carriage return and line feed.
fn is_whitespace(byte: u8) -> bool {
    matches!(byte, b' ' | b'\t' | b'\r' | b'\n')
}

/// A name ordered by its bytes, with every comparison counted in tests.
#[derive(Clone, Copy, Debug)]
struct Name<'a>(&'a [u8]);

impl PartialEq for Name<'_> {
    fn eq(&self, other: &Self) -> bool {
        self.cmp(other).is_eq()
    }
}

impl Eq for Name<'_> {}

impl PartialOrd for Name<'_> {
    fn partial_cmp(&self, other: &Self) -> Option<core::cmp::Ordering> {
        Some(self.cmp(other))
    }
}

impl Ord for Name<'_> {
    fn cmp(&self, other: &Self) -> core::cmp::Ordering {
        #[cfg(test)]
        tests::count_comparison();
        self.0.cmp(other.0)
    }
}

/// A set of one tag's names, for a caller that checks names of its own
/// making (for example expanded names) for duplicates as it reads them.
///
/// Membership costs a linear scan while the set holds at most 32 names and
/// `O(log n)` comparisons after that, so checking every attribute of a tag
/// costs `O(n log n)` rather than the `O(n²)` of scanning a list.
#[derive(Clone, Debug)]
pub struct SeenNames<K> {
    linear: Vec<K>,
    ordered: BTreeSet<K>,
}

impl<K> Default for SeenNames<K> {
    fn default() -> Self {
        Self {
            linear: Vec::new(),
            ordered: BTreeSet::new(),
        }
    }
}

impl<K: Ord> SeenNames<K> {
    /// An empty set.
    #[must_use]
    pub fn new() -> Self {
        Self::default()
    }

    /// Whether `key` has been inserted.
    #[must_use]
    pub fn contains(&self, key: &K) -> bool {
        if self.ordered.is_empty() {
            self.linear.contains(key)
        } else {
            self.ordered.contains(key)
        }
    }

    /// Insert `key`; `false` when it was already present.
    pub fn insert(&mut self, key: K) -> bool {
        if self.ordered.is_empty() {
            if self.linear.contains(&key) {
                return false;
            }
            if self.linear.len() < QUICK_XML_LINEAR_NAMES {
                self.linear.push(key);
                return true;
            }
            self.ordered.extend(self.linear.drain(..));
        }
        self.ordered.insert(key)
    }

    /// The number of names inserted.
    #[must_use]
    pub fn len(&self) -> usize {
        self.linear.len() + self.ordered.len()
    }

    /// Whether no name has been inserted.
    #[must_use]
    pub fn is_empty(&self) -> bool {
        self.len() == 0
    }
}

#[cfg(test)]
mod tests;
