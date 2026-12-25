//! Tables of contents: their instruction and their entries, which are the
//! headings of the document.

use std::collections::{BTreeMap, BTreeSet, HashMap};

use super::field_code::spaced;
use crate::refresh::Instruction;

/// The levels and switches of a `TOC` instruction.
pub(crate) struct TocSwitches {
    pub(crate) levels: String,
    pub(crate) hyperlinks: bool,
    pub(crate) page_numbers: bool,
}

impl TocSwitches {
    /// OfficeCLI's `TOC \o "levels" [\h] [\n] \u` (with Word's `\n` for
    /// "no page numbers", which the read side reports).
    pub(crate) fn instruction(&self) -> String {
        format!(
            " TOC \\o \"{}\"{}{} \\u ",
            self.levels,
            if self.hyperlinks { " \\h" } else { "" },
            if self.page_numbers { "" } else { " \\n" },
        )
    }
}

/// `instruction` with switch `\name` removed (and its argument, for `o`).
fn without_switch(instruction: &str, name: char) -> String {
    let mut out = String::with_capacity(instruction.len());
    let mut chars = instruction.char_indices().peekable();
    let mut skip_argument = false;
    while let Some((_, character)) = chars.next() {
        if character == '\\'
            && let Some((_, switch)) = chars.peek().copied()
            && switch.eq_ignore_ascii_case(&name)
        {
            chars.next();
            skip_argument = name == 'o';
            continue;
        }
        if skip_argument {
            if character == ' ' && !out.ends_with(' ') {
                out.push(' ');
                continue;
            }
            if character == '"' {
                for (_, inner) in chars.by_ref() {
                    if inner == '"' {
                        break;
                    }
                }
                skip_argument = false;
                continue;
            }
            if character != ' ' {
                skip_argument = false;
            } else {
                continue;
            }
        }
        if character == ' ' && out.ends_with(' ') {
            continue;
        }
        out.push(character);
    }
    out
}

/// A `TOC` instruction with its levels or switches changed, keeping the
/// rest of it.
pub(crate) fn toc_instruction(
    instruction: &str,
    levels: Option<&str>,
    hyperlinks: Option<bool>,
    page_numbers: Option<bool>,
) -> String {
    let mut out = instruction.to_owned();
    if let Some(levels) = levels {
        out = without_switch(&out, 'o');
        out = format!("{} \\o \"{levels}\" ", out.trim_end());
    }
    if let Some(on) = hyperlinks {
        out = without_switch(&out, 'h');
        if on {
            out = format!("{} \\h ", out.trim_end());
        }
    }
    if let Some(on) = page_numbers {
        out = without_switch(&out, 'n');
        if !on {
            out = format!("{} \\n ", out.trim_end());
        }
    }
    spaced(out.trim())
}

/// A table of contents entry as compared for an exact no-op.
#[derive(Debug, PartialEq, Eq)]
pub(crate) struct Entry {
    pub(crate) level: u8,
    pub(crate) text: String,
    pub(crate) anchor: Option<String>,
    pub(crate) page: Option<String>,
}

/// The paragraphs a `TOC` instruction lists and what an entry shows.
pub(crate) struct Sources {
    outline: Option<(u8, u8)>,
    applied: bool,
    custom: Vec<(String, u8)>,
    omit: Option<(u8, u8)>,
    pub(crate) hyperlinks: bool,
    pub(crate) separator: Option<String>,
}

impl Sources {
    pub(crate) fn parse(instruction: &Instruction) -> Result<Self, &'static str> {
        if instruction
            .switches
            .iter()
            .any(|(name, _)| matches!(name, 'b' | 'c' | 'a' | 'f' | 's' | 'd' | 'l' | '#' | '@'))
        {
            return Err(
                "the table of contents uses a switch Litchi does not compute (\\a, \\b, \\c, \\d, \\f, \\l or \\s)",
            );
        }
        let outline = match instruction.switch('o') {
            Some(range) => Some(parse_range(range).ok_or("the \\o level range is malformed")?),
            None if instruction.has('o') => Some((1, 9)),
            None => None,
        };
        let applied = instruction.has('u');
        let mut custom: Vec<(String, u8)> = Vec::new();
        if let Some(list) = instruction.switch('t') {
            let parts: Vec<&str> = list.split([',', ';']).collect();
            for pair in parts.chunks(2) {
                let [style, level] = pair else {
                    return Err("the \\t style list is malformed");
                };
                let level: u8 = level
                    .trim()
                    .parse()
                    .ok()
                    .filter(|level| (1..=9).contains(level))
                    .ok_or("the \\t style list is malformed")?;
                custom.push((style.trim().to_lowercase(), level));
            }
        }
        if outline.is_none() && !applied && custom.is_empty() {
            return Err("the table of contents has no \\o, \\u or \\t source");
        }
        let omit = match (instruction.has('n'), instruction.switch('n')) {
            (false, _) => None,
            (true, None) => Some((1, 9)),
            (true, Some(range)) => {
                Some(parse_range(range).ok_or("the \\n level range is malformed")?)
            },
        };
        let hyperlinks = instruction.has('h');
        let separator = instruction.switch('p').map(str::to_owned);
        Ok(Self {
            outline,
            applied,
            custom,
            omit,
            hyperlinks,
            separator,
        })
    }

    /// The level at which a paragraph is listed: `style` is the id and the
    /// name of its style and the outline level of that, `direct` its own
    /// outline level, both from 1.
    pub(crate) fn level(
        &self,
        style: Option<(&str, Option<&str>, Option<u8>)>,
        direct: Option<u8>,
    ) -> Option<u8> {
        if let Some((id, name, _)) = style
            && !self.custom.is_empty()
        {
            let id = id.to_lowercase();
            let name = name.map(str::to_lowercase);
            // Word matches the style's (possibly localized) name; a
            // localized name is often the id with its spaces.
            let level = self
                .custom
                .iter()
                .find(|(custom, _)| {
                    *custom == id || Some(custom) == name.as_ref() || custom.replace(' ', "") == id
                })
                .map(|(_, level)| *level);
            if level.is_some() {
                return level;
            }
        }
        let in_range = |level: &u8| {
            self.outline
                .is_none_or(|(start, end)| start <= *level && *level <= end)
        };
        direct
            .filter(|level| self.applied && in_range(level))
            .or_else(|| {
                style
                    .and_then(|(_, _, level)| level)
                    .filter(|level| self.outline.is_some() && in_range(level))
            })
    }
}

/// The bookmark names in use, and the `_Toc` bookmark of each paragraph.
pub(crate) struct Anchors {
    names: BTreeSet<String>,
    of: BTreeMap<usize, String>,
    next: u64,
}

impl Default for Anchors {
    fn default() -> Self {
        Self {
            names: BTreeSet::new(),
            of: BTreeMap::new(),
            next: 100_000_000,
        }
    }
}

impl Anchors {
    /// Take in a bookmark of the document and the paragraph it starts in.
    pub(crate) fn insert(&mut self, name: &str, paragraph: Option<usize>) {
        self.names.insert(name.to_owned());
        if let Some(paragraph) = paragraph
            && name.starts_with("_Toc")
        {
            self.of.entry(paragraph).or_insert_with(|| name.to_owned());
        }
    }
}

/// A planned table of contents.
pub(crate) struct Plan {
    pub(crate) entries: Vec<Entry>,
    /// Bookmarks to add around paragraphs.
    pub(crate) bookmarks: Vec<(usize, String)>,
    /// Entries whose page number is not known.
    pub(crate) missing: usize,
    pub(crate) unchanged: bool,
}

/// The entries for `headings` (paragraph, level, text), with the page
/// numbers of the `old` entries.
pub(crate) fn plan<'a>(
    sources: &Sources,
    old: &[Entry],
    headings: impl Iterator<Item = (usize, u8, &'a str)>,
    anchors: &mut Anchors,
) -> Plan {
    // The cached page of an entry: by anchor, else by level and text.
    let mut by_anchor: HashMap<&str, &str> = HashMap::new();
    let mut by_text: HashMap<(u8, &str), &str> = HashMap::new();
    for entry in old {
        let Some(page) = entry.page.as_deref().filter(|page| !page.is_empty()) else {
            continue;
        };
        if let Some(anchor) = entry.anchor.as_deref() {
            by_anchor.entry(anchor).or_insert(page);
        }
        by_text
            .entry((entry.level, entry.text.as_str()))
            .or_insert(page);
    }
    let page_of = |anchor: Option<&str>, level: u8, text: &str| -> Option<String> {
        anchor
            .and_then(|anchor| by_anchor.get(anchor))
            .or_else(|| by_text.get(&(level, text)))
            .map(|page| (*page).to_owned())
    };
    let mut entries: Vec<Entry> = Vec::new();
    let mut bookmarks = Vec::new();
    let mut missing = 0;
    for (paragraph, level, text) in headings {
        let text = text.replace(['\t', '\n'], " ");
        let text = text.trim();
        if text.is_empty() {
            continue;
        }
        let numbered = sources
            .omit
            .is_none_or(|(start, end)| level < start || level > end);
        let anchor = (numbered || sources.hyperlinks).then(|| {
            let Anchors { names, of, next } = &mut *anchors;
            of.entry(paragraph)
                .or_insert_with(|| {
                    loop {
                        *next += 1;
                        let name = format!("_Toc{next}");
                        if names.insert(name.clone()) {
                            bookmarks.push((paragraph, name.clone()));
                            break name;
                        }
                    }
                })
                .clone()
        });
        let page = numbered.then(|| {
            page_of(anchor.as_deref(), level, text).unwrap_or_else(|| {
                missing += 1;
                String::new()
            })
        });
        entries.push(Entry {
            level,
            text: text.to_owned(),
            anchor,
            page,
        });
    }
    let unchanged = bookmarks.is_empty() && old == entries;
    Plan {
        entries,
        bookmarks,
        missing,
        unchanged,
    }
}

fn parse_range(range: &str) -> Option<(u8, u8)> {
    let (start, end) = range.trim().split_once('-')?;
    let start: u8 = start.trim().parse().ok()?;
    let end: u8 = end.trim().parse().ok()?;
    (1 <= start && start <= end && end <= 9).then_some((start, end))
}

#[cfg(test)]
mod tests {
    use super::parse_range;

    #[test]
    fn level_ranges_are_parsed() {
        assert_eq!(parse_range("1-3"), Some((1, 3)));
        assert_eq!(parse_range(" 2 - 2 "), Some((2, 2)));
        assert_eq!(parse_range("3-1"), None);
        assert_eq!(parse_range("0-9"), None);
    }
}
