//! Root header tables and byte offsets for source-preserving edits.

use super::Error;
use std::ops::Range;

/// One lexical item of the byte scan.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(super) enum Item {
    Open,
    Close,
    /// A control word; `word` indexes its letters.
    Word {
        word: (usize, usize),
        index: Option<usize>,
    },
    /// Text, a control symbol, or a `\bin` payload.
    Other,
}

/// A forward RTF byte scanner: braces, control words (with their
/// parameter and delimiter), control symbols, `\'hh` escapes and `\binN`
/// payloads.
pub(super) struct Scanner<'a> {
    pub(super) bytes: &'a [u8],
    pub(super) pos: usize,
}

impl Scanner<'_> {
    /// The next item and its byte range.
    pub(super) fn next(&mut self) -> Option<(Item, Range<usize>)> {
        let start = self.pos;
        let first = *self.bytes.get(start)?;
        let item = match first {
            b'{' => {
                self.pos += 1;
                Item::Open
            },
            b'}' => {
                self.pos += 1;
                Item::Close
            },
            b'\\' => self.control(),
            _ => {
                while self
                    .bytes
                    .get(self.pos)
                    .is_some_and(|byte| !matches!(byte, b'{' | b'}' | b'\\'))
                {
                    self.pos += 1;
                }
                Item::Other
            },
        };
        Some((item, start..self.pos))
    }

    fn control(&mut self) -> Item {
        let word_start = self.pos + 1;
        let mut end = word_start;
        while self.bytes.get(end).is_some_and(u8::is_ascii_alphabetic) {
            end += 1;
        }
        if end == word_start {
            // A control symbol; `\'hh` carries two hex digits.
            let skip = if self.bytes.get(word_start) == Some(&b'\'') {
                4
            } else {
                2
            };
            self.pos = (self.pos + skip).min(self.bytes.len());
            return Item::Other;
        }
        let word = (word_start, end);
        let mut cursor = end;
        if self.bytes.get(cursor) == Some(&b'-') {
            cursor += 1;
        }
        let digits = cursor;
        while self.bytes.get(cursor).is_some_and(u8::is_ascii_digit) {
            cursor += 1;
        }
        let parameter = std::str::from_utf8(self.bytes.get(digits..cursor).unwrap_or_default())
            .ok()
            .and_then(|text| text.parse::<usize>().ok());
        if cursor == digits && digits != end {
            // A lone `-` is not a parameter.
            cursor = end;
        }
        if self.bytes.get(cursor) == Some(&b' ') {
            cursor += 1;
        }
        self.pos = cursor;
        if self.bytes.get(word.0..word.1) == Some(b"bin".as_slice()) {
            self.pos = self
                .pos
                .saturating_add(parameter.unwrap_or(0))
                .min(self.bytes.len());
            return Item::Other;
        }
        Item::Word {
            word,
            index: parameter,
        }
    }
}

/// The first destination in an information alternate's ANSI branch names
/// the member. Keep the outer range even when the Unicode branch is broken.
pub(super) fn alternate_member(bytes: &[u8], start: usize, key: &[u8]) -> bool {
    let mut input = Scanner { bytes, pos: start };
    let mut depth = 0usize;
    let mut ignore = None;
    while let Some((item, range)) = input.next() {
        match item {
            Item::Open => depth += 1,
            Item::Close if depth <= 1 => break,
            Item::Close => {
                if ignore == Some(depth) {
                    ignore = None;
                }
                depth -= 1;
            },
            _ if ignore.is_some() => {},
            Item::Word { word, .. } if depth > 0 => {
                if bytes.get(word.0..word.1) == Some(key) {
                    return true;
                }
                // Skip other destinations as units. Their nested groups
                // cannot name the enclosing alternate.
                ignore = Some(depth);
            },
            Item::Other
                if bytes
                    .get(range)
                    .is_some_and(|s| s == b"\\*" || s.iter().all(u8::is_ascii_whitespace)) => {},
            _ => break,
        }
    }
    false
}

/// Where the root group's `\info` group and its members are.
pub(super) struct InfoLayout {
    pub(super) style_end: Option<usize>,
    pub(super) next_style: usize,
    pub(super) highest_list: i32,
    pub(super) next_override: i32,
    /// Reserved \ls references, including those in other stories.
    pub(super) list_refs: std::collections::HashSet<i32>,
    pub(super) list_end: Option<usize>,
    pub(super) override_end: Option<usize>,
    pub(super) font_end: Option<usize>,
    pub(super) color_end: Option<usize>,
    pub(super) font_at: usize,
    pub(super) color_at: usize,
    pub(super) next_font: usize,
    pub(super) next_color: usize,
    /// The `\info` group, `{` through `}`, when the root has one.
    pub(super) group: Option<Range<usize>>,
    /// The members: their control word and full byte range (a group, or a
    /// bare numeric control word).
    pub(super) members: Vec<(Range<usize>, Range<usize>)>,
    /// Where a new information group goes: after the last header table, or
    /// after the header's root controls when it has no table.
    pub(super) insertion: usize,
}

/// Header destinations RTF 1.9.1 (`<File>`, `<header>`) places before the
/// information group, and the default-formatting destinations Word writes
/// among them.
pub(super) const HEADER_TABLES: [&[u8]; 18] = [
    b"fonttbl",
    b"filetbl",
    b"colortbl",
    b"stylesheet",
    b"stylerestrictions",
    b"listtable",
    b"listoverridetable",
    b"listpicture",
    b"revtbl",
    b"rsidtbl",
    b"mmathPr",
    b"generator",
    b"pgptbl",
    b"defchp",
    b"defpap",
    b"expandedcolortbl",
    b"pgdsctbl",
    b"protusertbl",
];

/// Root control words that begin the document's paragraphs or sections and
/// so end the run of header controls a new information group follows.
const BODY_RESETS: [&[u8]; 3] = [b"pard", b"plain", b"sectd"];

/// Root control words of the RTF 1.9.1 `<header>`: the character set, the
/// default fonts and languages, and the Unicode fallback count.
pub(super) const HEADER_CONTROLS: [&[u8]; 16] = [
    b"ansi",
    b"mac",
    b"pc",
    b"pca",
    b"ansicpg",
    b"deff",
    b"adeff",
    b"stshfdbch",
    b"stshfloch",
    b"stshfhich",
    b"stshfbi",
    b"deflang",
    b"deflangfe",
    b"adeflang",
    b"uc",
    b"fbidis",
];

pub(super) fn layout(bytes: &[u8]) -> Result<InfoLayout, Error> {
    #[cfg(test)]
    LAYOUT_SCANS.set(LAYOUT_SCANS.get() + 1);
    let malformed = || Error::unsupported_source("the RTF root group could not be scanned");
    let mut scanner = Scanner { bytes, pos: 0 };
    // Find the root group and the end of its `\rtfN` control.
    loop {
        match scanner.next() {
            Some((Item::Open, _)) => break,
            Some((Item::Other, _)) => {},
            _ => return Err(malformed()),
        }
    }
    // RTF 1.9.1 `<File>` is `<header> <document>`, and `<document>` opens
    // with `<info>`: a new group goes after the last header table and the
    // header controls (`\deflang1033`) directly after it, before the first
    // document-formatting control; without header tables, after the last of
    // the header's own root controls, which may follow document properties. Root control words never end the header
    // (producers interleave `\paperw` or `\cocoartf` with the tables); body
    // text or a destination that is not a header table does.
    let mut insertion = match scanner.next() {
        Some((Item::Word { .. }, range)) => range.end,
        _ => return Err(malformed()),
    };
    // Whether the header controls read since the last header table still
    // directly follow it. Before the first table, RTF 1.9.1 lets document
    // properties occur among the header's own controls, so every header
    // control there extends the header.
    let (mut style_end, mut next_style) = (None, 1);
    let mut highest_list = 0;
    let mut list_refs = std::collections::HashSet::new();
    let (mut list_end, mut override_end) = (None, None);
    let (mut font_end, mut color_end, mut file_end) = (None, None, None);
    let mut font_at = insertion;
    // Slot zero is also the implicit font when there is no table.
    let mut next_font = 1;
    let mut next_color = 1;
    let mut extending = true;
    let mut seen_table = false;
    let mut depth = 1usize;
    let mut header_open = true;
    let mut group_start = None;
    let mut keyword = None;
    let mut starred = false;
    let mut unicode_branch = false;
    let mut inner_word = None;
    let mut inner_end = None;
    let mut info: Option<(usize, Option<usize>)> = None;
    let mut members = Vec::new();
    let mut member_start = None;
    let mut member_keyword: Option<(usize, usize)> = None;
    while let Some((item, range)) = scanner.next() {
        match item {
            Item::Open => {
                depth += 1;
                if depth == 2 {
                    group_start = Some(range.start);
                    keyword = None;
                    starred = false;
                    inner_end = None;
                } else if depth == 4 && unicode_branch {
                    inner_word = None;
                } else if depth == 3 && info.is_some_and(|(_, end)| end.is_none()) {
                    member_start = Some(range.start);
                    member_keyword = None;
                }
            },
            Item::Close => {
                // Append entries inside the Unicode table, but put any
                // new sibling destination after the whole alternate.
                if depth == 4
                    && unicode_branch
                    && let Some((from, to)) = inner_word
                    && bytes
                        .get(from..to)
                        .is_some_and(|name| HEADER_TABLES.contains(&name))
                {
                    keyword = inner_word;
                    inner_end = Some(range.start);
                }
                if depth == 3 {
                    unicode_branch = false;
                }
                if depth == 3
                    && let (Some(start), Some(word)) = (member_start.take(), member_keyword.take())
                {
                    members.push((word.0..word.1, start..range.end));
                }
                if depth == 2 {
                    let start = group_start.take().unwrap_or(range.start);
                    let name = keyword.and_then(|(from, to)| bytes.get(from..to));
                    let end = inner_end.unwrap_or(range.start);
                    match name {
                        Some(b"listtable") => list_end = Some(end),
                        Some(b"listoverridetable") => override_end = Some(end),
                        Some(b"fonttbl") if inner_end.is_some() => file_end = Some(range.end),
                        _ => {},
                    }
                    if !starred {
                        match name {
                            Some(b"fonttbl") => font_end = Some(end),
                            Some(b"filetbl") => file_end = Some(range.end),
                            Some(b"colortbl") => color_end = Some(end),
                            Some(b"stylesheet") => style_end = Some(end),
                            _ => {},
                        }
                    }
                    if info == Some((start, None)) {
                        info = Some((start, Some(range.end)));
                        header_open = false;
                    } else if header_open && name.is_some_and(|name| HEADER_TABLES.contains(&name))
                    {
                        insertion = range.end;
                        extending = true;
                        seen_table = true;
                    } else if !starred {
                        // A starred destination the header does not list
                        // is skipped by readers that do not know it; any
                        // other group is document content.
                        header_open = false;
                    }
                }
                depth = depth.checked_sub(1).ok_or_else(malformed)?;
                if depth == 0 {
                    break;
                }
            },
            Item::Word { word, index } => {
                let name = bytes.get(word.0..word.1).unwrap_or_default();
                // Even unresolved references in styles and starred destinations
                // must keep their meaning when a table grows.
                if matches!(name, b"ls" | b"listid")
                    && let Some(id) = index.and_then(|n| i32::try_from(n).ok())
                {
                    let id = if bytes.get(word.1) == Some(&b'-') {
                        -id
                    } else {
                        id
                    };
                    highest_list = highest_list.max(id);
                    if name == b"ls" {
                        list_refs.insert(id);
                    }
                }
                if let Some(id) = index.and_then(|n| u16::try_from(n).ok()) {
                    let next = usize::from(id) + 1;
                    if matches!(
                        name,
                        b"s" | b"cs" | b"ds" | b"ts" | b"sbasedon" | b"snext" | b"slink"
                    ) {
                        next_style = next_style.max(next);
                    }
                    if matches!(
                        name,
                        b"f" | b"deff"
                            | b"af"
                            | b"adeff"
                            | b"pnf"
                            | b"mmathFont"
                            | b"stshfbi"
                            | b"stshfdbch"
                            | b"stshfhich"
                            | b"stshfloch"
                    ) {
                        next_font = next_font.max(next);
                    } else if matches!(
                        name,
                        b"cf" | b"cb" | b"acf" | b"acb" | b"highlight" | b"ulc" | b"aulc" | b"pncf"
                    ) || name.ends_with(b"brdrcf")
                        || name
                            .strip_suffix(b"raw")
                            .unwrap_or(name)
                            .ends_with(b"cfpat")
                        || name
                            .strip_suffix(b"raw")
                            .unwrap_or(name)
                            .ends_with(b"cbpat")
                    {
                        next_color = next_color.max(next);
                    }
                }
                if depth == 2 && group_start.is_some() && keyword.is_none() {
                    if name == b"info" && info.is_none() {
                        info = group_start.map(|start| (start, None));
                    }
                    keyword = Some(word);
                } else if depth == 3
                    && name == b"ud"
                    && keyword.is_some_and(|(a, b)| bytes.get(a..b) == Some(b"upr"))
                {
                    unicode_branch = true;
                } else if depth == 4 && unicode_branch && inner_word.is_none() {
                    inner_word = Some(word);
                } else if depth == 3 && member_start.is_some() && member_keyword.is_none() {
                    member_keyword = Some(word);
                } else if depth == 2 && info.is_some_and(|(_, end)| end.is_none()) {
                    // A bare numeric member (`\version2`).
                    members.push((word.0..word.1, range));
                }
                // Header controls (`\ansi\ansicpg1252\deff0`, `\deflang1033`)
                // that directly follow `\rtfN` or a header table precede the
                // new group; after a table any other root control ends that
                // run, and a paragraph or section reset (`\pard`, `\plain`,
                // `\sectd`) always does: the body has begun.
                else if depth == 1 && header_open && extending {
                    if BODY_RESETS.contains(&name) {
                        extending = false;
                    } else if HEADER_CONTROLS.contains(&name) {
                        if !seen_table {
                            font_at = range.end;
                        }
                        insertion = range.end;
                    } else if seen_table {
                        extending = false;
                    }
                }
            },
            Item::Other => {
                let text = bytes.get(range.clone()).unwrap_or_default();
                if depth == 2 && group_start.is_some() && keyword.is_none() && text == b"\\*" {
                    starred = true;
                } else if depth == 1 && !text.iter().all(u8::is_ascii_whitespace) {
                    header_open = false;
                }
            },
        }
    }
    let group = match info {
        Some((start, Some(end))) => Some(start..end),
        Some((_, None)) => return Err(malformed()),
        None => None,
    };
    Ok(InfoLayout {
        style_end,
        next_style,
        list_refs,
        highest_list,
        next_override: 1,
        list_end,
        override_end,
        font_end,
        color_end,
        font_at,
        next_font,
        next_color,
        color_at: file_end
            .or_else(|| font_end.map(|end| end + 1))
            .unwrap_or(font_at),
        group,
        members,
        insertion,
    })
}

#[cfg(test)]
thread_local! {
    static LAYOUT_SCANS: std::cell::Cell<usize> = const { std::cell::Cell::new(0) };
}

#[test]
#[allow(clippy::unwrap_used, reason = "fixed inline edits")]
fn paragraph_objects_without_header_changes_skip_layout() {
    use crate::edit::{InlineChange, InlineObject, InlinePlaces};

    let source = crate::Package::from_bytes(br"{\rtf1\ansi\pard Text\par}").unwrap();
    for object in [
        InlineObject::bookmark("NewMark".to_owned()).unwrap(),
        InlineObject::field("PAGE", "1".to_owned()).unwrap(),
    ] {
        LAYOUT_SCANS.set(0);
        let places = InlinePlaces::new(&source).unwrap();
        let items = vec![(places.end(0).unwrap(), object)];
        source
            .edit()
            .commit_inline(InlineChange::Insert(&places, items))
            .unwrap();
        assert_eq!(LAYOUT_SCANS.get(), 0);
    }
}
