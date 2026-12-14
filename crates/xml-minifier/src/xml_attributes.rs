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
//! error, and nothing after it. Short tags keep their name offsets inline.
//! Longer tags use quick-xml's linear check up to 32 names and an ordered
//! map thereafter. This costs `O(n log n)` name comparisons for a tag with
//! `n` attributes and preserves the first error and its byte positions.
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

/// Maximum number of names quick-xml checks with a linear scan. From
/// the next name on it would hash names with its unkeyed hasher, so this
/// module turns its check off there and checks the names itself.
const QUICK_XML_LINEAR_NAMES: usize = 32;

// One byte per name plus one for the count and one for the discriminant.
// Keep Phase within two machine words, including on 32-bit targets.
const INLINE_NAMES: usize = 2 * size_of::<usize>() - 2;

// Long tags often carry more names than fit inline. Start them with the
// bounded linear check so they never need to replay the prefix. This also
// keeps every inline offset representable as a byte.
const INLINE_TAG_BYTES: usize = 128;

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

#[derive(Clone, Debug)]
enum Phase<'a> {
    /// Byte offset of each name in a short tag.
    Inline { used: u8, names: [u8; INLINE_NAMES] },
    /// quick-xml checks the names; this many have been yielded.
    QuickXml(usize),
    /// quick-xml's check is off; this iterator checks the names.
    Own(Box<OwnCheck<'a>>),
    /// An error or the end has been yielded.
    Done,
}

/// This iterator's check of the names, from the 33rd on.
#[derive(Clone, Debug)]
struct OwnCheck<'a> {
    /// Every name yielded so far, with its position.
    names: BTreeMap<Name<'a>, usize>,
    /// Where quick-xml starts to look for the next attribute: just after the
    /// last one yielded.
    next_start: usize,
}

impl<'a> CheckedAttributes<'a> {
    #[inline]
    #[allow(clippy::disallowed_methods)]
    fn new(tag: &'a BytesStart<'a>) -> Self {
        let mut attributes = tag.attributes();
        let phase = if tag.len() <= INLINE_TAG_BYTES {
            attributes.with_checks(false);
            Phase::Inline {
                used: 0,
                names: [0; INLINE_NAMES],
            }
        } else {
            Phase::QuickXml(0)
        };
        Self {
            tag,
            attributes,
            phase,
        }
    }

    /// Switch duplicate checks at the inline and linear limits.
    #[cold]
    #[inline(never)]
    fn next_slow(&mut self) -> Option<Result<Attribute<'a>, AttrError>> {
        match self.phase {
            Phase::Done => return None,
            Phase::Inline { used, .. } => return self.replay(usize::from(used)),
            // quick-xml would hash the next name: turn its check off first.
            Phase::QuickXml(_) => self.take_over(),
            Phase::Own(_) => {},
        }
        let Some(item) = self.attributes.next() else {
            self.phase = Phase::Done;
            return None;
        };
        let checked = if let Phase::Own(check) = &mut self.phase {
            check.check(self.tag, item)
        } else {
            let mut check = OwnCheck::after_quick_xml(self.tag);
            let checked = check.check(self.tag, item);
            self.phase = Phase::Own(Box::new(check));
            checked
        };
        if checked.is_err() {
            self.phase = Phase::Done;
        }
        Some(checked)
    }

    // Replay a bounded prefix to seed quick-xml's duplicate check. On a
    // malformed value it may report a repeated key before the value error.
    #[cold]
    #[allow(clippy::disallowed_methods)]
    fn replay(&mut self, used: usize) -> Option<Result<Attribute<'a>, AttrError>> {
        self.attributes = self.tag.attributes();
        let item = self.attributes.nth(used);
        self.phase = if matches!(item, Some(Ok(_))) {
            Phase::QuickXml(used + 1)
        } else {
            Phase::Done
        };
        item
    }

    // Turning quick-xml's check off before its hashed check can run.
    #[allow(clippy::disallowed_methods)]
    fn take_over(&mut self) {
        self.attributes.with_checks(false);
    }
}

impl<'a> OwnCheck<'a> {
    /// The 32 names quick-xml has checked, with their positions, and where
    /// the attribute after them starts. Reading them again without the check
    /// yields the same attributes: the check never changes what is read.
    fn after_quick_xml(tag: &'a BytesStart<'a>) -> Self {
        let mut check = Self {
            names: BTreeMap::new(),
            next_start: 0,
        };
        for attribute in tag
            .unchecked_attributes()
            .take(QUICK_XML_LINEAR_NAMES)
            .flatten()
        {
            let name = attribute.key.into_inner();
            check.names.insert(Name(name), offset_in(tag, name));
            check.next_start = end_of(tag, &attribute);
        }
        debug_assert_eq!(check.names.len(), QUICK_XML_LINEAR_NAMES);
        check
    }

    fn check(
        &mut self,
        tag: &'a BytesStart<'a>,
        item: Result<Attribute<'a>, AttrError>,
    ) -> Result<Attribute<'a>, AttrError> {
        let attribute = match item {
            Ok(attribute) => attribute,
            Err(error) => return Err(self.duplicate_before_value(tag, error)),
        };
        let name = attribute.key.into_inner();
        let position = offset_in(tag, name);
        match self.names.entry(Name(name)) {
            Entry::Occupied(first) => Err(AttrError::Duplicated(position, *first.get())),
            Entry::Vacant(entry) => {
                entry.insert(position);
                self.next_start = end_of(tag, &attribute);
                Ok(attribute)
            },
        }
    }

    /// quick-xml checks a name once it has read the name and the `=` after
    /// it, before the value: a repeated name followed by a malformed value is
    /// reported as a duplicate, not as the value's error.
    fn duplicate_before_value(&self, tag: &[u8], error: AttrError) -> AttrError {
        if !matches!(
            error,
            AttrError::UnquotedValue(_)
                | AttrError::ExpectedValue(_)
                | AttrError::ExpectedQuote(..)
        ) {
            return error;
        }
        let Some((position, name)) = name_at(tag, self.next_start) else {
            return error;
        };
        match self.names.get(&Name(name)) {
            Some(first) => AttrError::Duplicated(position, *first),
            None => error,
        }
    }
}

impl<'a> Iterator for CheckedAttributes<'a> {
    type Item = Result<Attribute<'a>, AttrError>;

    #[inline]
    fn next(&mut self) -> Option<Self::Item> {
        if let Phase::Inline { used, names } = &mut self.phase {
            let count = usize::from(*used);
            let attr = match self.attributes.next()? {
                Ok(attr) => attr,
                Err(_) => return self.next_slow(),
            };
            let name = attr.key.into_inner();
            let start = offset_in(self.tag, name);
            let Ok(position) = u8::try_from(start) else {
                return self.next_slow();
            };
            if count == INLINE_NAMES {
                return self.next_slow();
            }
            for &pos in &names[..count] {
                let at = usize::from(pos);
                let rest = &self.tag[at..];
                // A matching prefix is the full name only when followed by
                // a key delimiter. quick-xml has already lexed this key.
                if rest
                    .get(name.len())
                    .is_some_and(|&b| b == b'=' || is_whitespace(b))
                    && rest.starts_with(name)
                {
                    self.phase = Phase::Done;
                    return Some(Err(AttrError::Duplicated(start, at)));
                }
            }
            names[count] = position;
            *used += 1;
            return Some(Ok(attr));
        }
        if let Phase::QuickXml(yielded) = &mut self.phase
            && *yielded < QUICK_XML_LINEAR_NAMES
        {
            let item = self.attributes.next();
            if matches!(item, Some(Ok(_))) {
                *yielded += 1;
            } else {
                self.phase = Phase::Done;
            }
            return item;
        }
        self.next_slow()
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
