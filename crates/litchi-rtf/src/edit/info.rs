//! Document-information (`\info`) edits by exact source splicing.
//!
//! [`Package::edit_info`] stages typed values for the members of the root
//! `{\info ...}` group (RTF 1.9.1, "Information Group"): its text
//! destinations, its four timestamps and its numeric statistics. A commit
//! rewrites only the members whose value changes; every other byte of the
//! source, including `\info` members this reader does not interpret, is kept
//! exactly. A member that is set and absent is appended to the group; a
//! document without an information group gets one where RTF 1.9.1 places
//! it, after the last header table. The candidate is reparsed with the
//! source's open options and must read back with exactly the expected
//! information and an unchanged body, or the commit is refused.

use super::{Commit, Error, Package, Refusal, RefusalKind};
use crate::metadata::{Info, Timestamp};
use std::borrow::Cow;
use std::ops::Range;

/// A text member of the information group.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
#[non_exhaustive]
pub enum InfoText {
    /// `\title`.
    Title,
    /// `\subject`.
    Subject,
    /// `\author`.
    Author,
    /// `\manager`.
    Manager,
    /// `\company`.
    Company,
    /// `\operator`, the person who last changed the document.
    Operator,
    /// `\category`.
    Category,
    /// `\keywords`.
    Keywords,
    /// `\comment`, a comment the reader does not display.
    Comment,
    /// `\doccomm`, the document's comments as shown in its properties.
    DocumentComment,
    /// `\hlinkbase`, the base address of relative hyperlinks.
    HyperlinkBase,
}

impl InfoText {
    const fn control(self) -> &'static str {
        match self {
            Self::Title => "title",
            Self::Subject => "subject",
            Self::Author => "author",
            Self::Manager => "manager",
            Self::Company => "company",
            Self::Operator => "operator",
            Self::Category => "category",
            Self::Keywords => "keywords",
            Self::Comment => "comment",
            Self::DocumentComment => "doccomm",
            Self::HyperlinkBase => "hlinkbase",
        }
    }

    /// Whether a new member is written starred, as Word writes the members
    /// RTF 1.0 did not define, so older readers skip them.
    const fn starred(self) -> bool {
        matches!(
            self,
            Self::Manager | Self::Company | Self::Category | Self::HyperlinkBase
        )
    }

    fn slot<'i, 'a>(self, info: &'i mut Info<'a>) -> &'i mut Option<Cow<'a, str>> {
        match self {
            Self::Title => &mut info.title,
            Self::Subject => &mut info.subject,
            Self::Author => &mut info.author,
            Self::Manager => &mut info.manager,
            Self::Company => &mut info.company,
            Self::Operator => &mut info.operator,
            Self::Category => &mut info.category,
            Self::Keywords => &mut info.keywords,
            Self::Comment => &mut info.comment,
            Self::DocumentComment => &mut info.document_comment,
            Self::HyperlinkBase => &mut info.hyperlink_base,
        }
    }
}

/// A timestamp member of the information group.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
#[non_exhaustive]
pub enum InfoTime {
    /// `\creatim`, when the document was created.
    Creation,
    /// `\revtim`, when the document was last revised.
    Revision,
    /// `\printim`, when the document was last printed.
    Print,
    /// `\buptim`, when the document was last backed up.
    Backup,
}

impl InfoTime {
    const fn control(self) -> &'static str {
        match self {
            Self::Creation => "creatim",
            Self::Revision => "revtim",
            Self::Print => "printim",
            Self::Backup => "buptim",
        }
    }

    fn set(self, info: &mut Info<'_>, value: Option<Timestamp>) {
        let legacy = value.map(|timestamp| Cow::Owned(timestamp.legacy_string()));
        let (typed, mirror) = match self {
            Self::Creation => (&mut info.creation_timestamp, &mut info.creation_time),
            Self::Revision => (&mut info.revision_timestamp, &mut info.revision_time),
            Self::Print => (&mut info.print_timestamp, &mut info.print_time),
            Self::Backup => (&mut info.backup_timestamp, &mut info.backup_time),
        };
        *typed = value;
        *mirror = legacy;
    }
}

/// A numeric member of the information group.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
#[non_exhaustive]
pub enum InfoNumber {
    /// `\versionN`, the document's version number.
    Version,
    /// `\vernN`, the internal version of the producing application.
    InternalVersion,
    /// `\edminsN`, the total editing time in minutes.
    EditingMinutes,
    /// `\nofpagesN`.
    Pages,
    /// `\nofwordsN`.
    Words,
    /// `\nofcharsN`.
    Characters,
    /// `\nofcharswsN`, characters including spaces.
    CharactersWithSpaces,
    /// `\idN`, the internal identification number.
    Id,
}

impl InfoNumber {
    const fn control(self) -> &'static str {
        match self {
            Self::Version => "version",
            Self::InternalVersion => "vern",
            Self::EditingMinutes => "edmins",
            Self::Pages => "nofpages",
            Self::Words => "nofwords",
            Self::Characters => "nofchars",
            Self::CharactersWithSpaces => "nofcharsws",
            Self::Id => "id",
        }
    }

    fn slot<'i>(self, info: &'i mut Info<'_>) -> &'i mut Option<u32> {
        match self {
            Self::Version => &mut info.version,
            Self::InternalVersion => &mut info.revision,
            Self::EditingMinutes => &mut info.editing_time,
            Self::Pages => &mut info.pages,
            Self::Words => &mut info.words,
            Self::Characters => &mut info.characters,
            Self::CharactersWithSpaces => &mut info.characters_with_spaces,
            Self::Id => &mut info.id,
        }
    }
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum Member {
    Text(InfoText),
    Time(InfoTime),
    Number(InfoNumber),
}

impl Member {
    const fn control(self) -> &'static str {
        match self {
            Self::Text(member) => member.control(),
            Self::Time(member) => member.control(),
            Self::Number(member) => member.control(),
        }
    }
}

#[derive(Debug, Clone)]
enum Value {
    Text(String),
    Time(Timestamp),
    Number(u32),
}

/// A staged edit of the document information (`\info`), started by
/// [`Package::edit_info`].
///
/// A commit rewrites only the members whose value changes and keeps every
/// other source byte, including `\info` members the reader does not
/// interpret. A member set while absent is appended to the group, and a
/// document without an information group gets one after its last header
/// table, where RTF 1.9.1 places it. The candidate must read back with
/// exactly the staged information and an unchanged body.
///
/// A later value for the same member replaces an earlier one; `None`
/// removes the member.
#[derive(Debug, Clone)]
pub struct InfoEdit {
    source: Package,
    staged: Vec<(Member, Option<Value>)>,
}

/// Refuse a value the information group cannot hold.
const fn invalid(reason: &'static str) -> Error {
    Error::Refused(Refusal::new(RefusalKind::InvalidValue, "metadata", reason))
}

impl InfoEdit {
    pub(super) const fn new(source: Package) -> Self {
        Self {
            source,
            staged: Vec::new(),
        }
    }

    fn stage(&mut self, member: Member, value: Option<Value>) {
        if let Some(slot) = self.staged.iter_mut().find(|(staged, _)| *staged == member) {
            slot.1 = value;
        } else {
            self.staged.push((member, value));
        }
    }

    /// Stage a text member; `None` removes it.
    ///
    /// # Errors
    /// Returns [`Error::InfoTextTooLarge`] for text longer than the 64 KiB a
    /// reader decodes as one text run, and an invalid-value refusal for text
    /// holding control characters (line breaks, tabs), which the information
    /// group's `#PCDATA` does not keep.
    pub fn set_text(&mut self, member: InfoText, value: Option<&str>) -> Result<&mut Self, Error> {
        if let Some(text) = value {
            // The reader decodes one text token of at most this many bytes.
            if text.len() > crate::parser::MAX_TEXT_INTERMEDIATE_BYTES {
                return Err(Error::InfoTextTooLarge {
                    observed: text.len(),
                    limit: crate::parser::MAX_TEXT_INTERMEDIATE_BYTES,
                });
            }
            if text.chars().any(char::is_control) {
                return Err(invalid("RTF info text cannot hold control characters"));
            }
        }
        self.stage(
            Member::Text(member),
            value.map(|text| Value::Text(text.to_owned())),
        );
        Ok(self)
    }

    /// Stage a timestamp member; `None` removes it.
    ///
    /// # Errors
    /// Returns an invalid-value refusal for a timestamp component outside
    /// its calendar range.
    pub fn set_time(
        &mut self,
        member: InfoTime,
        value: Option<Timestamp>,
    ) -> Result<&mut Self, Error> {
        if let Some(timestamp) = value
            && timestamp.validate().is_err()
        {
            return Err(invalid("RTF info timestamp is outside its calendar range"));
        }
        self.stage(Member::Time(member), value.map(Value::Time));
        Ok(self)
    }

    /// Stage a numeric member; `None` removes it.
    ///
    /// # Errors
    /// Returns an invalid-value refusal for a value above the signed 32-bit
    /// range of RTF control-word parameters.
    pub fn set_number(
        &mut self,
        member: InfoNumber,
        value: Option<u32>,
    ) -> Result<&mut Self, Error> {
        if value.is_some_and(|number| number > i32::MAX.cast_unsigned()) {
            return Err(invalid(
                "RTF info number exceeds the signed control-word range",
            ));
        }
        self.stage(Member::Number(member), value.map(Value::Number));
        Ok(self)
    }

    /// Validate and publish the staged information.
    ///
    /// # Errors
    /// Returns a refusal when the document is protected, compressed, or its
    /// information group cannot be located at the root, and an
    /// unsupported-content refusal when the spliced candidate does not read
    /// back with exactly the staged information and an unchanged body.
    pub fn commit(self) -> Result<Commit, Error> {
        let Self { source, staged } = self;
        let current = source.model().info().clone();
        let mut expected = current.clone();
        for (member, value) in &staged {
            apply(&mut expected, *member, value.as_ref());
        }
        if expected == current {
            return Ok(Commit::new(
                source.clone(),
                source,
                staged.len(),
                Vec::new(),
            ));
        }
        super::ensure_changed_publication_allowed(&source)?;
        let bytes = source.source_bytes().ok_or(Error::unsupported_operation(
            "snapshot has no exact RTF source",
        ))?;
        if crate::compressed::is_compressed_rtf(bytes) {
            return Err(Error::unsupported_source(
                "info edits refuse compressed RTF",
            ));
        }
        let changed: Vec<(Member, Option<&Value>)> = staged
            .iter()
            .filter(|(member, _)| member_differs(&current, &expected, *member))
            .map(|(member, value)| (*member, value.as_ref()))
            .collect();
        let candidate = splice(bytes, &changed)?;
        let snapshot =
            Package::from_bytes_with_options(&candidate, source.options()).map_err(|_error| {
                Error::unsupported_source("the edited info group does not parse as RTF")
            })?;
        if snapshot.model().info() != &expected {
            return Err(Error::unsupported_source(
                "the edited info group does not read back as staged",
            ));
        }
        if snapshot.text() != source.text()
            || snapshot.paragraph_count() != source.paragraph_count()
        {
            return Err(Error::unsupported_source(
                "the info edit would change the document body",
            ));
        }
        Ok(Commit::new(source, snapshot, staged.len(), Vec::new()))
    }
}

impl Package {
    /// Start a typed edit of the document information (`\info`).
    #[must_use]
    pub fn edit_info(&self) -> InfoEdit {
        InfoEdit::new(self.clone())
    }
}

fn apply(info: &mut Info<'_>, member: Member, value: Option<&Value>) {
    match (member, value) {
        (Member::Text(text), Some(Value::Text(value))) => {
            *text.slot(info) = Some(Cow::Owned(value.clone()));
        },
        (Member::Text(text), _) => *text.slot(info) = None,
        (Member::Time(time), Some(Value::Time(value))) => time.set(info, Some(*value)),
        (Member::Time(time), _) => time.set(info, None),
        (Member::Number(number), Some(Value::Number(value))) => {
            *number.slot(info) = Some(*value);
        },
        (Member::Number(number), _) => *number.slot(info) = None,
    }
}

fn member_differs(current: &Info<'_>, expected: &Info<'_>, member: Member) -> bool {
    let (mut current, mut expected) = (current.clone(), expected.clone());
    match member {
        Member::Text(text) => text.slot(&mut current) != text.slot(&mut expected),
        Member::Time(time) => {
            let read = |info: &Info<'_>| match time {
                InfoTime::Creation => info.creation_timestamp,
                InfoTime::Revision => info.revision_timestamp,
                InfoTime::Print => info.print_timestamp,
                InfoTime::Backup => info.backup_timestamp,
            };
            read(&current) != read(&expected)
        },
        Member::Number(number) => number.slot(&mut current) != number.slot(&mut expected),
    }
}

/// The RTF spelling of one member with `value`.
fn encode(member: Member, value: &Value, output: &mut Vec<u8>) {
    use std::io::Write as _;
    match (member, value) {
        (Member::Text(text), Value::Text(value)) => {
            output.extend_from_slice(if text.starred() { b"{\\*\\" } else { b"{\\" });
            output.extend_from_slice(text.control().as_bytes());
            if !value.is_ascii() {
                output.extend_from_slice(b"\\uc1");
            }
            output.push(b' ');
            for character in value.chars() {
                match character {
                    '\\' | '{' | '}' => {
                        output.push(b'\\');
                        output.push(character as u8);
                    },
                    character if character.is_ascii() => output.push(character as u8),
                    character => {
                        for unit in character.encode_utf16(&mut [0; 2]) {
                            let _ = write!(output, "\\u{}?", unit.cast_signed());
                        }
                    },
                }
            }
            output.push(b'}');
        },
        (Member::Time(time), Value::Time(timestamp)) => {
            output.extend_from_slice(b"{\\");
            output.extend_from_slice(time.control().as_bytes());
            for (name, component) in [
                ("yr", timestamp.year),
                ("mo", timestamp.month),
                ("dy", timestamp.day),
                ("hr", timestamp.hour),
                ("min", timestamp.minute),
                ("sec", timestamp.second),
            ] {
                if let Some(component) = component {
                    let _ = write!(output, "\\{name}{component}");
                }
            }
            output.push(b'}');
        },
        (Member::Number(number), Value::Number(value)) => {
            let _ = write!(output, "{{\\{}{value}}}", number.control());
        },
        // `apply` pairs every member with its own value kind.
        _ => {},
    }
}

/// One lexical item of the byte scan.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum Item {
    Open,
    Close,
    /// A control word; `word` indexes its letters.
    Word {
        word: (usize, usize),
    },
    /// Text, a control symbol, or a `\bin` payload.
    Other,
}

/// A forward RTF byte scanner: braces, control words (with their
/// parameter and delimiter), control symbols, `\'hh` escapes and `\binN`
/// payloads.
struct Scanner<'a> {
    bytes: &'a [u8],
    pos: usize,
}

impl Scanner<'_> {
    /// The next item and its byte range.
    fn next(&mut self) -> Option<(Item, Range<usize>)> {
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
        Item::Word { word }
    }
}

/// Where the root group's `\info` group and its members are.
pub(super) struct InfoLayout {
    pub(super) font_end: Option<usize>,
    pub(super) color_end: Option<usize>,
    pub(super) font_at: usize,
    pub(super) color_at: usize,
    pub(super) next_font: usize,
    /// The `\info` group, `{` through `}`, when the root has one.
    group: Option<Range<usize>>,
    /// The members: their control word and full byte range (a group, or a
    /// bare numeric control word).
    members: Vec<(Range<usize>, Range<usize>)>,
    /// Where a new information group goes: after the last header table, or
    /// after the header's root controls when it has no table.
    insertion: usize,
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
    let (mut font_end, mut color_end, mut file_end) = (None, None, None);
    let mut font_at = insertion;
    // Slot zero is also the implicit font when there is no table.
    let mut next_font = 1;
    let mut extending = true;
    let mut seen_table = false;
    let mut depth = 1usize;
    let mut header_open = true;
    let mut group_start = None;
    let mut keyword = None;
    let mut starred = false;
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
                } else if depth == 3 && info.is_some_and(|(_, end)| end.is_none()) {
                    member_start = Some(range.start);
                    member_keyword = None;
                }
            },
            Item::Close => {
                if depth == 3
                    && let (Some(start), Some(word)) = (member_start.take(), member_keyword.take())
                {
                    members.push((word.0..word.1, start..range.end));
                }
                if depth == 2 {
                    let start = group_start.take().unwrap_or(range.start);
                    let name = keyword.and_then(|(from, to)| bytes.get(from..to));
                    if !starred {
                        match name {
                            Some(b"fonttbl") => font_end = Some(range.start),
                            Some(b"filetbl") => file_end = Some(range.end),
                            Some(b"colortbl") => color_end = Some(range.start),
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
            Item::Word { word } => {
                let name = bytes.get(word.0..word.1).unwrap_or_default();
                // Include flat font tables and references to undefined fonts.
                if matches!(name, b"f" | b"deff" | b"af" | b"adeff")
                    && (depth == 1 || !starred)
                    && let Some(parameter) = bytes.get(word.1..range.end)
                    && let Ok(digits) = std::str::from_utf8(parameter)
                    && let Ok(id) = digits.trim_end().parse::<u16>()
                {
                    next_font = next_font.max(usize::from(id) + 1);
                }
                if depth == 2 && group_start.is_some() && keyword.is_none() {
                    if name == b"info" && info.is_none() {
                        info = group_start.map(|start| (start, None));
                    }
                    keyword = Some(word);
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
        font_end,
        color_end,
        font_at,
        next_font,
        color_at: file_end
            .or_else(|| font_end.map(|end| end + 1))
            .unwrap_or(font_at),
        group,
        members,
        insertion,
    })
}

fn splice(bytes: &[u8], changed: &[(Member, Option<&Value>)]) -> Result<Vec<u8>, Error> {
    let layout = layout(bytes)?;
    // Replacements in source order, then insertions before the group's
    // closing brace (or a new group).
    let mut replacements: Vec<(Range<usize>, Vec<u8>)> = Vec::new();
    let mut appended = Vec::new();
    for (member, value) in changed {
        let existing = layout
            .members
            .iter()
            .find(|(word, _)| bytes.get(word.clone()) == Some(member.control().as_bytes()));
        let mut encoded = Vec::new();
        if let Some(value) = value {
            encode(*member, value, &mut encoded);
        }
        match existing {
            Some((_, range)) => replacements.push((range.clone(), encoded)),
            None if !encoded.is_empty() => appended.extend_from_slice(&encoded),
            None => {},
        }
    }
    if !appended.is_empty() {
        match &layout.group {
            Some(group) => {
                let close = group
                    .end
                    .checked_sub(1)
                    .ok_or(Error::Internal("the info group has no closing brace"))?;
                replacements.push((close..close, appended));
            },
            None => {
                let mut group = b"{\\info".to_vec();
                group.extend_from_slice(&appended);
                group.push(b'}');
                replacements.push((layout.insertion..layout.insertion, group));
            },
        }
    }
    replacements.sort_by_key(|(range, _)| range.start);
    let mut output = Vec::with_capacity(bytes.len().saturating_add(256));
    let mut cursor = 0usize;
    for (range, replacement) in replacements {
        if range.start < cursor {
            return Err(Error::Internal("info replacements overlap"));
        }
        output.extend_from_slice(bytes.get(cursor..range.start).unwrap_or_default());
        output.extend_from_slice(&replacement);
        cursor = range.end;
    }
    output.extend_from_slice(bytes.get(cursor..).unwrap_or_default());
    Ok(output)
}

#[cfg(test)]
mod tests {
    use super::*;

    fn edit(source: &str) -> InfoEdit {
        Package::parse(source).unwrap().edit_info()
    }

    fn published(edit: InfoEdit) -> String {
        let commit = edit.commit().unwrap();
        String::from_utf8(commit.package().to_bytes().unwrap()).unwrap()
    }

    #[test]
    fn replaces_one_member_and_keeps_every_other_byte() {
        let source = r"{\rtf1{\fonttbl{\f0 Arial;}}{\info{\title Old}{\*\unknown keep}{\nofpages3}}Body\par}";
        let mut staged = edit(source);
        staged.set_text(InfoText::Title, Some("New {x}")).unwrap();
        let output = published(staged);
        assert_eq!(
            output,
            r"{\rtf1{\fonttbl{\f0 Arial;}}{\info{\title New \{x\}}{\*\unknown keep}{\nofpages3}}Body\par}"
        );
        let reopened = Package::parse(&output).unwrap();
        assert_eq!(reopened.info().title.as_deref(), Some("New {x}"));
        assert_eq!(reopened.info().pages, Some(3));
    }

    #[test]
    fn appends_members_and_creates_the_group_after_the_header() {
        let source = r"{\rtf1\ansi{\fonttbl{\f0 Arial;}}{\colortbl;}\pard Body\par}";
        let mut staged = edit(source);
        staged
            .set_text(InfoText::Company, Some("Caf\u{e9}"))
            .unwrap()
            .set_time(
                InfoTime::Creation,
                Some(Timestamp {
                    year: Some(2026),
                    month: Some(10),
                    day: Some(5),
                    hour: Some(9),
                    minute: Some(30),
                    second: None,
                }),
            )
            .unwrap()
            .set_number(InfoNumber::Pages, Some(2))
            .unwrap();
        let output = published(staged);
        assert_eq!(
            output,
            r"{\rtf1\ansi{\fonttbl{\f0 Arial;}}{\colortbl;}{\info{\*\company\uc1 Caf\u233?}{\creatim\yr2026\mo10\dy5\hr9\min30}{\nofpages2}}\pard Body\par}"
        );
        let reopened = Package::parse(&output).unwrap();
        assert_eq!(reopened.info().company.as_deref(), Some("Caf\u{e9}"));
        assert_eq!(reopened.info().pages, Some(2));
    }

    #[test]
    fn removes_members_and_keeps_unchanged_sources_identical() {
        let source = r"{\rtf1{\info{\title T}{\author A}}Body}";
        let mut staged = edit(source);
        staged.set_text(InfoText::Author, None).unwrap();
        assert_eq!(published(staged), r"{\rtf1{\info{\title T}}Body}");

        let mut same = edit(source);
        same.set_text(InfoText::Title, Some("T")).unwrap();
        let commit = same.commit().unwrap();
        assert!(!commit.diagnostics().changed());
        assert_eq!(commit.package().to_bytes().unwrap(), source.as_bytes());
    }

    #[test]
    fn places_a_new_group_after_the_whole_header() {
        for (source, expected) in [
            (
                r"{\rtf1\ansi\ansicpg1251\deff0 \pard Body\par}",
                r"{\rtf1\ansi\ansicpg1251\deff0 {\info{\title T}}\pard Body\par}",
            ),
            (
                r"{\rtf1\ansi{\fonttbl{\f0 Arial;}}{\*\defchp \fs22}{\*\defpap \ql}{\stylesheet{\s0 Normal;}}\paperw12240\pard Body\par}",
                r"{\rtf1\ansi{\fonttbl{\f0 Arial;}}{\*\defchp \fs22}{\*\defpap \ql}{\stylesheet{\s0 Normal;}}{\info{\title T}}\paperw12240\pard Body\par}",
            ),
        ] {
            let mut staged = edit(source);
            staged.set_text(InfoText::Title, Some("T")).unwrap();
            assert_eq!(published(staged), expected);
        }
    }

    /// The source with a title group spliced in at `marker`.
    fn with_title_at(source: &str, marker: &str) -> String {
        let at = source.find(marker).unwrap();
        format!("{}{{\\info{{\\title T}}}}{}", &source[..at], &source[at..])
    }

    #[test]
    fn places_a_new_group_after_every_producer_header_table() {
        let wordpad = "{\\rtf1\\ansi\\ansicpg1252\\deff0\\nouicompat\\deflang1033{\\fonttbl{\\f0\\fnil\\fcharset0 Calibri;}}\r\n{\\*\\generator Riched20 10.0.19041}\\viewkind4\\uc1 \r\n\\pard\\sa200\\sl276\\slmult1\\f0\\fs22\\lang9 Body\\par\r\n}";
        let word = "{\\rtf1\\adeflang1025\\ansi\\ansicpg1252\\uc1\\adeff0\\deff0\\stshfdbch0\\stshfloch31506\\stshfhich31506\\stshfbi0\\deflang1033\\deflangfe1033\\themelang1033\\themelangfe0\\themelangcs0{\\fonttbl{\\f0\\froman\\fcharset0\\fprq2 Times New Roman;}}{\\colortbl;\\red0\\green0\\blue0;}{\\*\\defchp \\fs22 }{\\*\\defpap \\ql }\\noqfpromote {\\stylesheet{\\ql Normal;}}{\\*\\rsidtbl \\rsid1}\\paperw12240\\paperh15840\\margl1800 \\pard Body\\par}";
        let cocoa = "{\\rtf1\\ansi\\ansicpg1252\\cocoartf2580\\cocoatextscaling0\\cocoaplatform0{\\fonttbl\\f0\\fswiss\\fcharset0 Helvetica;}\n{\\colortbl;\\red255\\green255\\blue255;}\n{\\*\\expandedcolortbl;;}\n\\paperw11900\\paperh16840\\margl1440\\margr1440\\vieww11520\\viewh8400\\viewkind0\n\\pard\\tx566\\pardirnatural\\partightenfactor0\n\n\\f0\\fs24 \\cf0 Body}";
        for (source, marker) in [
            (wordpad, "\\viewkind4"),
            (word, "\\paperw12240"),
            (cocoa, "\n\\paperw11900"),
        ] {
            let mut staged = edit(source);
            staged.set_text(InfoText::Title, Some("T")).unwrap();
            assert_eq!(published(staged), with_title_at(source, marker), "{source}");
        }
    }

    #[test]
    fn places_a_new_group_after_header_controls_that_follow_the_last_table() {
        let source = r"{\rtf1\ansi{\fonttbl{\f0 Arial;}}{\colortbl;\red0\green0\blue0;}\deflang1033\pard\plain Body\par}";
        let mut staged = edit(source);
        staged.set_text(InfoText::Title, Some("T")).unwrap();
        assert_eq!(
            published(staged),
            r"{\rtf1\ansi{\fonttbl{\f0 Arial;}}{\colortbl;\red0\green0\blue0;}\deflang1033{\info{\title T}}\pard\plain Body\par}"
        );
        // A header control after a document-formatting control stays with
        // the document.
        let source = r"{\rtf1\ansi{\fonttbl{\f0 Arial;}}\paperw12240\deflang1033\pard Body\par}";
        let mut staged = edit(source);
        staged.set_text(InfoText::Title, Some("T")).unwrap();
        assert_eq!(
            published(staged),
            r"{\rtf1\ansi{\fonttbl{\f0 Arial;}}{\info{\title T}}\paperw12240\deflang1033\pard Body\par}"
        );
    }

    #[test]
    fn places_a_new_group_after_header_controls_among_document_properties_without_tables() {
        let source = r"{\rtf1\ansi\paperw12240\deff0\deflang1033 \pard Body\par}";
        let mut staged = edit(source);
        staged.set_text(InfoText::Title, Some("T")).unwrap();
        assert_eq!(
            published(staged),
            r"{\rtf1\ansi\paperw12240\deff0\deflang1033 {\info{\title T}}\pard Body\par}"
        );
    }

    #[test]
    fn places_a_new_group_before_the_first_paragraph_reset() {
        let source = r"{\rtf1\ansi\deff0\pard\uc1 Body\par}";
        let mut staged = edit(source);
        staged.set_text(InfoText::Title, Some("T")).unwrap();
        assert_eq!(
            published(staged),
            r"{\rtf1\ansi\deff0{\info{\title T}}\pard\uc1 Body\par}"
        );
    }

    #[test]
    fn refuses_text_longer_than_one_reader_text_run() {
        let mut staged = edit(r"{\rtf1 Body}");
        let long = "x".repeat(crate::parser::MAX_TEXT_INTERMEDIATE_BYTES + 1);
        assert!(matches!(
            staged.set_text(InfoText::Title, Some(&long)),
            Err(Error::InfoTextTooLarge { .. })
        ));
        let longest = "x".repeat(crate::parser::MAX_TEXT_INTERMEDIATE_BYTES);
        staged.set_text(InfoText::Title, Some(&longest)).unwrap();
        let reopened = Package::parse(&published(staged)).unwrap();
        assert_eq!(reopened.info().title.as_deref(), Some(longest.as_str()));
    }

    #[test]
    fn refuses_values_the_group_cannot_hold() {
        let mut staged = edit(r"{\rtf1 Body}");
        assert!(
            staged
                .set_text(InfoText::Title, Some("two\nlines"))
                .is_err()
        );
        assert!(
            staged
                .set_number(InfoNumber::Words, Some(u32::MAX))
                .is_err()
        );
        assert!(
            staged
                .set_time(
                    InfoTime::Print,
                    Some(Timestamp {
                        month: Some(13),
                        ..Timestamp::default()
                    })
                )
                .is_err()
        );
    }

    #[test]
    fn reads_word_grouped_numbers_and_starred_text_members() {
        let package = Package::parse(
            r"{\rtf1{\info{\title T}{\version2}{\nofwords9}{\*\company C}{\vern89}}Body}",
        )
        .unwrap();
        let info = package.info();
        assert_eq!(info.version, Some(2));
        assert_eq!(info.words, Some(9));
        assert_eq!(info.revision, Some(89));
        assert_eq!(info.company.as_deref(), Some("C"));
    }
}
