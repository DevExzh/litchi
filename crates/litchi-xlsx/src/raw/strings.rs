//! Streaming parser for the workbook shared-string table.

pub(crate) mod edit;
use std::borrow::Cow;
use std::io::BufRead;

use litchi_ooxml_common::mce::{
    Capabilities, ExpandedName, SemanticElement, SemanticEvent, StreamError, StreamLimits,
    process_markup_compatibility_stream_with_observers,
};
use litchi_ooxml_common::xml::{decode_xml_reference, unqualified_attribute_value};
use quick_xml::encoding::Decoder;
use quick_xml::events::{BytesStart, Event};
use quick_xml::name::ResolveResult;
use quick_xml::reader::NsReader;

use crate::cell::Text;
use crate::error::{Result, allocation, invalid};
use crate::leniency::{Location, SharedStringsDefect, ToleranceReport};
use crate::raw::namespace::{
    SPREADSHEETML_NAMESPACE, STRICT_SPREADSHEETML_NAMESPACE, is_spreadsheetml_name,
};

const MAX_CELL_CHARACTERS: usize = 32_767;
// A supplementary Unicode scalar can occupy two seven-byte `_xHHHH_`
// SpreadsheetML escapes before decoding.
const MAX_ENCODED_TEXT_BYTES: usize = MAX_CELL_CHARACTERS * 14;
const MAX_RUNS: u32 = 32_767;
const MAX_OFFICE_COUNT: u64 = 2_147_483_647;
const MAX_PREALLOCATED_STRINGS: usize = 4_096;

/// The MCE stream and the simple shared string reader supply literal
/// text before XML line-end handling.
/// Normalize literal text events only. A numeric reference or an encoded
/// SpreadsheetML carriage return must survive the later decoding steps.
pub(crate) fn xml_text(text: &str) -> Result<Cow<'_, str>> {
    if !text.as_bytes().contains(&b'\r') {
        return Ok(Cow::Borrowed(text));
    }
    quick_xml::events::BytesText::from_escaped(text)
        .xml10_content()
        .map_err(|error| invalid(error.to_string()))
}

/// Content model of one string item (`CT_Rst`): a shared-string `<si>` or a
/// cell's inline `<is>`. An item holds either one simple `<t>` or any number
/// of rich `<r>` runs, each with at most one `<t>`.
///
/// ```text
/// Empty  --<t>--> Simple
/// Empty  --<r>--> Rich { run_has_text: false }
/// Rich   --<r>--> Rich { run_has_text: false }
/// Rich   --<t> in the open run--> Rich { run_has_text: true }
/// Simple --<t>--> Simple   (DuplicateText)
/// Simple --<r>--> Mixed    (RunAfterText)
/// Rich   --<t>--> Mixed    (TextAfterRun)
/// Mixed  --<t>--> Mixed    (TextAfterRun)
/// Mixed  --<r>--> Mixed    (RunAfterText)
/// Rich/Mixed { run_has_text: true } --<t> in the open run--> unchanged (DuplicateRunText)
/// ```
///
/// A transition that breaks the content model still happens and reports its
/// [`RichTextDefect`]; each reader decides whether that is an error, a
/// recorded repair or a deferral. `Mixed` is only observed by the readers
/// that continue after a defect.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Default)]
pub(crate) enum RichTextState {
    /// No `<t>` and no `<r>` yet.
    #[default]
    Empty,
    /// One simple `<t>`.
    Simple,
    /// One or more `<r>` runs; `run_has_text` belongs to the latest run.
    Rich { run_has_text: bool },
    /// Both a simple `<t>` and an `<r>`; `run_has_text` as in `Rich`.
    Mixed { run_has_text: bool },
}

/// How a string-item child broke the content model of [`RichTextState`].
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum RichTextDefect {
    /// A second simple `<t>`.
    DuplicateText,
    /// A simple `<t>` after an `<r>`.
    TextAfterRun,
    /// An `<r>` after a simple `<t>`.
    RunAfterText,
    /// A second `<t>` inside one `<r>`.
    DuplicateRunText,
}

impl RichTextState {
    /// A `<t>` that is a direct child of the item.
    #[inline]
    pub(crate) fn text(&mut self) -> std::result::Result<(), RichTextDefect> {
        match *self {
            Self::Empty => {
                *self = Self::Simple;
                Ok(())
            },
            Self::Simple => Err(RichTextDefect::DuplicateText),
            Self::Rich { run_has_text } | Self::Mixed { run_has_text } => {
                *self = Self::Mixed { run_has_text };
                Err(RichTextDefect::TextAfterRun)
            },
        }
    }

    /// An `<r>` that is a direct child of the item.
    #[inline]
    pub(crate) fn run(&mut self) -> std::result::Result<(), RichTextDefect> {
        match *self {
            Self::Empty | Self::Rich { .. } => {
                *self = Self::Rich {
                    run_has_text: false,
                };
                Ok(())
            },
            Self::Simple | Self::Mixed { .. } => {
                *self = Self::Mixed {
                    run_has_text: false,
                };
                Err(RichTextDefect::RunAfterText)
            },
        }
    }

    /// A `<t>` inside the latest `<r>`. Readers only report it under a run
    /// they reported through [`Self::run`], so the run-less states ignore it.
    #[inline]
    pub(crate) fn run_text(&mut self) -> std::result::Result<(), RichTextDefect> {
        match self {
            Self::Empty | Self::Simple => Ok(()),
            Self::Rich { run_has_text } | Self::Mixed { run_has_text } => {
                if std::mem::replace(run_has_text, true) {
                    Err(RichTextDefect::DuplicateRunText)
                } else {
                    Ok(())
                }
            },
        }
    }

    /// Whether the item has an `<r>` run.
    #[inline]
    pub(crate) fn is_rich(self) -> bool {
        match self {
            Self::Empty | Self::Simple => false,
            Self::Rich { .. } | Self::Mixed { .. } => true,
        }
    }

    /// Whether the latest `<r>` run has its `<t>`.
    #[inline]
    pub(crate) fn run_has_text(self) -> bool {
        match self {
            Self::Empty | Self::Simple => false,
            Self::Rich { run_has_text } | Self::Mixed { run_has_text } => run_has_text,
        }
    }
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum Context {
    Table,
    Item,
    Run,
    Text,
    Phonetic,
    Other,
}

#[derive(Debug, Default)]
struct Item {
    text: String,
    breaks: TextBreaks,
    runs: u32,
    phonetic_runs: u32,
    state: RichTextState,
}

#[derive(Debug, Default)]
struct Parser<'r> {
    strings: Vec<Text>,
    item: Option<Item>,
    /// Where cataloged repairs are recorded; `None` refuses them.
    tolerance: Option<&'r mut ToleranceReport>,
}

/// Parse a shared-string table, refusing every cataloged defect with its
/// historical error (write-path admission).
pub(crate) fn parse(content: &[u8]) -> Result<Box<[Text]>> {
    parse_with(content, None)
}

/// Parse a shared-string table for a read facade, repairing cataloged
/// defects and recording them in `tolerance` (see `crate::leniency`).
pub(crate) fn parse_repairing(
    content: &[u8],
    tolerance: &mut ToleranceReport,
) -> Result<Box<[Text]>> {
    parse_with(content, Some(tolerance))
}

fn parse_with(content: &[u8], tolerance: Option<&mut ToleranceReport>) -> Result<Box<[Text]>> {
    let processed = litchi_ooxml_common::mce::process_ooxml(content)?;
    let content = std::str::from_utf8(processed.as_ref())
        .map_err(|error| invalid(format!("shared strings XML is not UTF-8: {error}")))?;
    Parser::parse(content, tolerance)
}

/// Result of a bounded MCE-selected shared-string dependency scan.
#[derive(Debug, Clone, PartialEq, Eq)]
pub(crate) struct Selected {
    /// Number of active direct `si` items in the selected semantic stream.
    pub(crate) count: usize,
    /// Requested plain items that exist and are safely representable as plain
    /// text, in requested-index order.
    pub(crate) requested: Vec<(usize, Text)>,
    /// Whether the active stream contained a rich, extension, or foreign
    /// construct that this dependency scan does not model.
    pub(crate) unsupported_rich: bool,
    /// Whether the table carries a defect the materializing parse repairs
    /// and records (a malformed count hint). The caller
    /// must fall back to that parse.
    pub(crate) irregular: bool,
}

/// Scan one MCE-selected shared-string part without materializing its table.
///
/// The stream is consumed through EOF.  Only requested plain items are
/// retained; every active item is still structurally and text-bound validated.
/// Unsupported rich, phonetic, extension, and foreign constructs are reported
/// in [`Selected::unsupported_rich`] rather than approximated as plain text.
#[allow(clippy::result_large_err)]
pub(crate) fn stream_selected(
    input: &mut dyn BufRead,
    capabilities: &Capabilities,
    limits: &StreamLimits,
    requested: &[usize],
) -> std::result::Result<Selected, StreamError<crate::Error, crate::Error>> {
    validate_requested_indexes(requested).map_err(|error| StreamError::Callback {
        raw_error: None,
        active_error: Some(error),
    })?;
    let requested_limit = requested
        .len()
        .min(limits.processing.max_input_bytes)
        .min(limits.max_events);
    let mut parser = SelectedParser::new(requested, requested_limit);
    let _report = process_markup_compatibility_stream_with_observers(
        input,
        capabilities,
        limits,
        |_| Ok::<(), crate::Error>(()),
        |event| parser.event(event),
    )?;
    parser.finish().map_err(|error| StreamError::Callback {
        raw_error: None,
        active_error: Some(error),
    })
}

#[derive(Debug)]
struct SelectedParser<'a> {
    stack: Vec<Context>,
    item: Option<SelectedItem>,
    count: usize,
    requested_indexes: &'a [usize],
    next_requested: usize,
    requested_limit: usize,
    requested: Vec<(usize, Text)>,
    root_seen: bool,
    closed_root: bool,
    unsupported_rich: bool,
    irregular: bool,
}

impl<'a> SelectedParser<'a> {
    fn new(requested_indexes: &'a [usize], requested_limit: usize) -> Self {
        Self {
            stack: Vec::new(),
            item: None,
            count: 0,
            requested_indexes,
            next_requested: 0,
            requested_limit,
            requested: Vec::new(),
            root_seen: false,
            closed_root: false,
            unsupported_rich: false,
            irregular: false,
        }
    }

    fn event(&mut self, event: SemanticEvent<'_>) -> Result<()> {
        match event {
            SemanticEvent::Start(element) => self.start(&element, false),
            SemanticEvent::Empty(element) => self.start(&element, true),
            SemanticEvent::End(element) => self.end(&element),
            SemanticEvent::Text(text) | SemanticEvent::CData(text)
                if self.stack.last() == Some(&Context::Text) =>
            {
                self.push_text(&xml_text(text.text())?)
            },
            SemanticEvent::GeneralRef(reference) if self.stack.last() == Some(&Context::Text) => {
                let name = std::str::from_utf8(reference.name.as_ref()).map_err(|error| {
                    invalid(format!("shared-string XML reference is not UTF-8: {error}"))
                })?;
                let reference = quick_xml::events::BytesRef::new(name);
                let value = decode_xml_reference(&reference)?;
                self.push_text(&value)
            },
            _ => Ok(()),
        }
    }

    fn start(&mut self, element: &SemanticElement<'_>, empty: bool) -> Result<()> {
        if self.stack.is_empty() {
            if self.root_seen || self.closed_root || !is_spreadsheetml_element(element, b"sst") {
                return Err(invalid(
                    "shared strings XML must have one SpreadsheetML sst root",
                ));
            }
            self.parse_root_hints(element);
            self.root_seen = true;
            if empty {
                self.closed_root = true;
            } else {
                self.push_context(Context::Table)?;
            }
            return Ok(());
        }

        let parent = *self
            .stack
            .last()
            .ok_or_else(|| invalid("shared strings XML is missing its root context"))?;
        let child = self.start_context(parent, element)?;
        if marks_unsupported(parent, element) {
            self.mark_unsupported();
        }
        if empty {
            if child == Context::Item {
                self.finish_item()?;
            }
        } else {
            self.push_context(child)?;
        }
        Ok(())
    }

    fn start_context(&mut self, parent: Context, element: &SemanticElement<'_>) -> Result<Context> {
        if parent == Context::Table && is_spreadsheetml_element(element, b"si") {
            if self.item.is_some() {
                return Err(invalid("nested shared-string item"));
            }
            let index = self.count;
            self.count = self
                .count
                .checked_add(1)
                .ok_or_else(|| invalid("shared-string item count overflow"))?;
            let retain_text = self.requested_indexes.get(self.next_requested) == Some(&index);
            if retain_text {
                self.next_requested += 1;
            }
            self.item = Some(SelectedItem::new(index, retain_text));
            return Ok(Context::Item);
        }
        if parent == Context::Item && is_spreadsheetml_element(element, b"t") {
            let item = self
                .item
                .as_mut()
                .ok_or_else(|| invalid("shared-string text outside an item"))?;
            // Mixed or repeated text is repaired and recorded by the
            // materializing parse.
            if item.state.text().is_err() {
                self.irregular = true;
            }
            return Ok(Context::Text);
        }
        if parent == Context::Item && is_spreadsheetml_element(element, b"r") {
            let item = self
                .item
                .as_mut()
                .ok_or_else(|| invalid("shared-string run outside an item"))?;
            if item.state.run().is_err() {
                self.irregular = true;
            }
            item.runs = item
                .runs
                .checked_add(1)
                .filter(|count| *count <= MAX_RUNS)
                .ok_or_else(|| invalid("shared string has too many rich-text runs"))?;
            return Ok(Context::Run);
        }
        if parent == Context::Run && is_spreadsheetml_element(element, b"t") {
            let item = self
                .item
                .as_mut()
                .ok_or_else(|| invalid("shared-string run text outside an item"))?;
            if item.state.run_text().is_err() {
                self.irregular = true;
            }
            return Ok(Context::Text);
        }
        if parent == Context::Item && is_spreadsheetml_element(element, b"rPh") {
            let item = self
                .item
                .as_mut()
                .ok_or_else(|| invalid("phonetic run outside a shared-string item"))?;
            item.phonetic_runs = item
                .phonetic_runs
                .checked_add(1)
                .filter(|count| *count <= MAX_RUNS)
                .ok_or_else(|| invalid("shared string has too many phonetic runs"))?;
            return Ok(Context::Phonetic);
        }
        Ok(Context::Other)
    }

    fn end(&mut self, element: &litchi_ooxml_common::mce::SemanticEnd<'_>) -> Result<()> {
        let context = self
            .stack
            .pop()
            .ok_or_else(|| invalid("shared strings XML has a closing element outside its root"))?;
        match context {
            Context::Item => self.finish_item(),
            Context::Table => {
                if !is_spreadsheetml_element_name(&element.expanded_name, b"sst") {
                    return Err(invalid(
                        "shared strings XML has an invalid root closing element",
                    ));
                }
                if self.item.is_some() {
                    return Err(invalid("shared-string item remained open at the root"));
                }
                self.closed_root = true;
                Ok(())
            },
            Context::Text => self
                .item
                .as_mut()
                .ok_or_else(|| invalid("shared-string text outside an item"))?
                .text_state
                .end_text(),
            Context::Run | Context::Phonetic | Context::Other => Ok(()),
        }
    }

    fn push_text(&mut self, value: &str) -> Result<()> {
        let item = self
            .item
            .as_mut()
            .ok_or_else(|| invalid("shared-string text outside an item"))?;
        item.encoded_bytes = item
            .encoded_bytes
            .checked_add(value.len())
            .filter(|length| *length <= MAX_ENCODED_TEXT_BYTES)
            .ok_or_else(|| invalid("shared-string encoded text is too large"))?;
        item.text_state.push(value)?;
        if let Some(text) = item.text.as_mut() {
            text.try_reserve(value.len())
                .map_err(|source| allocation("shared-string text", source))?;
            text.push_str(value);
        }
        Ok(())
    }

    fn finish_item(&mut self) -> Result<()> {
        let mut item = self
            .item
            .take()
            .ok_or_else(|| invalid("missing shared-string item"))?;
        item.text_state.finish()?;
        if item.text_state.irregular {
            // An unpaired surrogate escape is repaired and recorded by the
            // materializing parse.
            self.irregular = true;
            return Ok(());
        }
        if item.text.is_none() || item.unsupported {
            return Ok(());
        }
        let text = item
            .text
            .take()
            .ok_or_else(|| invalid("missing requested shared-string scratch"))?;
        let text = decode_spreadsheet_text(&text)?;
        if text.chars().count() > MAX_CELL_CHARACTERS {
            return Err(invalid(format!(
                "shared string exceeds {MAX_CELL_CHARACTERS} characters"
            )));
        }
        if self.requested.len() >= self.requested_limit {
            return Err(invalid("shared-string requested output limit exceeded"));
        }
        self.requested
            .try_reserve(1)
            .map_err(|source| allocation("shared-string requested items", source))?;
        self.requested.push((item.index, text.into()));
        Ok(())
    }

    /// Check the advisory count hints. A malformed hint is repaired and
    /// recorded by the materializing parse; this scan
    /// never repairs, so it reports the table as irregular instead.
    fn parse_root_hints(&mut self, element: &SemanticElement<'_>) {
        for name in ["uniqueCount", "count"] {
            if let Some(value) = root_attribute(element, name)
                && parse_count_hint_value(value, name.as_bytes()).is_err()
            {
                self.irregular = true;
            }
        }
    }

    fn push_context(&mut self, context: Context) -> Result<()> {
        self.stack
            .try_reserve(1)
            .map_err(|source| allocation("shared-string element stack", source))?;
        self.stack.push(context);
        Ok(())
    }

    fn mark_unsupported(&mut self) {
        self.unsupported_rich = true;
        if let Some(item) = self.item.as_mut() {
            item.unsupported = true;
        }
    }

    fn finish(self) -> Result<Selected> {
        if !self.root_seen || !self.closed_root || !self.stack.is_empty() || self.item.is_some() {
            return Err(invalid(
                "shared strings XML has an invalid root or element stack",
            ));
        }
        Ok(Selected {
            count: self.count,
            requested: self.requested,
            unsupported_rich: self.unsupported_rich,
            irregular: self.irregular,
        })
    }
}

fn validate_requested_indexes(requested: &[usize]) -> Result<()> {
    if requested.windows(2).any(|window| window[0] >= window[1]) {
        return Err(invalid(
            "requested shared-string indexes must be sorted and strictly unique",
        ));
    }
    Ok(())
}

#[derive(Debug)]
struct SelectedItem {
    index: usize,
    text: Option<String>,
    text_state: SpreadsheetTextState,
    encoded_bytes: usize,
    runs: u32,
    phonetic_runs: u32,
    state: RichTextState,
    unsupported: bool,
}

impl SelectedItem {
    fn new(index: usize, retain_text: bool) -> Self {
        Self {
            index,
            text: retain_text.then(String::new),
            text_state: SpreadsheetTextState::default(),
            encoded_bytes: 0,
            runs: 0,
            phonetic_runs: 0,
            state: RichTextState::Empty,
            unsupported: false,
        }
    }
}

#[derive(Debug, Default)]
struct SpreadsheetTextState {
    candidate: [u8; 7],
    candidate_len: usize,
    high_surrogate: Option<u16>,
    decoded_chars: usize,
    /// An escape encoded an unpaired surrogate; the materializing parse
    /// decodes it to U+FFFD and records it.
    irregular: bool,
}

impl SpreadsheetTextState {
    fn push(&mut self, value: &str) -> Result<()> {
        for character in value.chars() {
            self.push_character(character)?;
        }
        Ok(())
    }

    fn push_character(&mut self, character: char) -> Result<()> {
        if self.candidate_len != 0 {
            if character.is_ascii() && self.candidate_len < self.candidate.len() {
                self.candidate[self.candidate_len] = character as u8;
                self.candidate_len += 1;
                if self.candidate_len == self.candidate.len() {
                    self.resolve_candidate()?;
                }
                return Ok(());
            }
            self.flush_candidate_literal()?;
        }

        if self.high_surrogate.is_some() && character != '_' {
            self.unpaired()?;
        }
        if character == '_' {
            self.candidate[0] = b'_';
            self.candidate_len = 1;
        } else {
            self.add_decoded_chars(1)?;
        }
        Ok(())
    }

    /// Count an unpaired surrogate as the one U+FFFD it decodes to.
    fn unpaired(&mut self) -> Result<()> {
        self.high_surrogate = None;
        self.irregular = true;
        self.add_decoded_chars(1)
    }

    fn end_text(&mut self) -> Result<()> {
        if self.candidate_len != 0 {
            if self.high_surrogate.is_some() {
                self.unpaired()?;
            }
            self.flush_candidate_literal()?;
        }
        Ok(())
    }

    fn finish(&mut self) -> Result<()> {
        self.end_text()?;
        if self.high_surrogate.is_some() {
            self.unpaired()?;
        }
        Ok(())
    }

    fn resolve_candidate(&mut self) -> Result<()> {
        let candidate = self.candidate;
        let unit = spreadsheet_escape_at(&candidate[..candidate.len()], 0).map(|(unit, _)| unit);
        self.candidate_len = 0;
        let Some(unit) = unit else {
            if self.high_surrogate.is_some() {
                self.unpaired()?;
            }
            self.add_decoded_chars(1)?;
            for byte in &candidate[1..] {
                self.push_character(char::from(*byte))?;
            }
            return Ok(());
        };

        if self.high_surrogate.is_some() {
            if (0xDC00..=0xDFFF).contains(&unit) {
                self.high_surrogate = None;
                self.add_decoded_chars(1)?;
                return Ok(());
            }
            self.unpaired()?;
        }
        if (0xD800..=0xDBFF).contains(&unit) {
            self.high_surrogate = Some(unit);
        } else if (0xDC00..=0xDFFF).contains(&unit) {
            self.irregular = true;
            self.add_decoded_chars(1)?;
        } else {
            self.add_decoded_chars(1)?;
        }
        Ok(())
    }

    fn flush_candidate_literal(&mut self) -> Result<()> {
        let length = self.candidate_len;
        self.candidate_len = 0;
        self.add_decoded_chars(length)
    }

    fn add_decoded_chars(&mut self, count: usize) -> Result<()> {
        self.decoded_chars = self
            .decoded_chars
            .checked_add(count)
            .filter(|count| *count <= MAX_CELL_CHARACTERS)
            .ok_or_else(|| {
                invalid(format!(
                    "shared string exceeds {MAX_CELL_CHARACTERS} characters"
                ))
            })?;
        Ok(())
    }
}

fn root_attribute<'a>(element: &'a SemanticElement<'_>, local_name: &str) -> Option<&'a str> {
    element
        .attrs()
        .iter()
        .find(|attribute| {
            attribute.expanded_name.namespace.is_empty()
                && attribute.expanded_name.local_name == local_name
        })
        .map(|attribute| attribute.value())
}

fn marks_unsupported(parent: Context, element: &SemanticElement<'_>) -> bool {
    if !is_spreadsheetml_element(element, b"") {
        return true;
    }
    match parent {
        Context::Table => element.expanded_name.local_name != "si",
        Context::Item | Context::Run => element.expanded_name.local_name != "t",
        Context::Text | Context::Phonetic | Context::Other => true,
    }
}

fn is_spreadsheetml_element(element: &SemanticElement<'_>, local_name: &[u8]) -> bool {
    is_spreadsheetml_element_name(&element.expanded_name, local_name)
}

fn is_spreadsheetml_element_name(name: &ExpandedName, local_name: &[u8]) -> bool {
    (name.namespace.as_bytes() == SPREADSHEETML_NAMESPACE
        || name.namespace.as_bytes() == STRICT_SPREADSHEETML_NAMESPACE)
        && (local_name.is_empty() || name.local_name.as_bytes() == local_name)
}

impl<'r> Parser<'r> {
    fn parse(content: &str, tolerance: Option<&'r mut ToleranceReport>) -> Result<Box<[Text]>> {
        let mut reader = NsReader::from_reader(content.as_bytes());
        let mut parser = Self {
            tolerance,
            ..Self::default()
        };
        let mut stack = Vec::new();
        let mut closed_root = false;

        loop {
            let decoder = reader.decoder();
            let event = reader
                .read_event()
                .map_err(|error| invalid(error.to_string()))?;
            let resolver = reader.resolver();
            let (namespace, event) = resolver.resolve_event(event);
            match event {
                Event::Start(element) if stack.is_empty() => {
                    if closed_root || !is_spreadsheetml_name(&namespace, element.name(), b"sst") {
                        return Err(invalid(
                            "shared strings XML must have one SpreadsheetML sst root",
                        ));
                    }
                    parser.reserve_hint(&element, decoder)?;
                    if element.name().as_ref() == b"sst"
                        && (parser.tolerance.is_some() || content.len() <= 16 * 1024)
                        && parser.literal_items(reader.get_ref())
                    {
                        return Ok(parser.strings.into_boxed_slice());
                    }
                    stack.push(Context::Table);
                },
                Event::Empty(element) if stack.is_empty() => {
                    if closed_root || !is_spreadsheetml_name(&namespace, element.name(), b"sst") {
                        return Err(invalid(
                            "shared strings XML must have one SpreadsheetML sst root",
                        ));
                    }
                    parser.reserve_hint(&element, decoder)?;
                    closed_root = true;
                },
                Event::Start(element) => {
                    let parent = current(&stack)?;
                    let child = parser.start(parent, &namespace, &element)?;
                    stack.push(child);
                },
                Event::Empty(element) => {
                    let parent = current(&stack)?;
                    let child = parser.start(parent, &namespace, &element)?;
                    parser.finish(child)?;
                },
                Event::Text(value) if stack.last() == Some(&Context::Text) => {
                    parser.push_text(
                        &value
                            .xml10_content()
                            .map_err(|error| invalid(error.to_string()))?,
                    )?;
                },
                Event::CData(value) if stack.last() == Some(&Context::Text) => {
                    parser.push_text(
                        &value
                            .xml10_content()
                            .map_err(|error| invalid(error.to_string()))?,
                    )?;
                },
                Event::GeneralRef(value) if stack.last() == Some(&Context::Text) => {
                    parser.push_text(&decode_xml_reference(&value)?)?;
                },
                Event::End(element) => {
                    let ended = stack.pop().ok_or_else(|| {
                        invalid("shared strings XML has a closing element outside its root")
                    })?;
                    parser.finish(ended)?;
                    if ended == Context::Table {
                        if !is_spreadsheetml_name(&namespace, element.name(), b"sst") {
                            return Err(invalid(
                                "shared strings XML has an invalid root closing element",
                            ));
                        }
                        closed_root = true;
                    }
                },
                Event::Eof if !closed_root || !stack.is_empty() => {
                    return Err(invalid(
                        "shared strings XML has a missing or unterminated SpreadsheetML sst root",
                    ));
                },
                Event::Eof => break,
                Event::Text(_)
                | Event::CData(_)
                | Event::Comment(_)
                | Event::Decl(_)
                | Event::PI(_)
                | Event::DocType(_)
                | Event::GeneralRef(_) => {},
            }
        }
        Ok(parser.strings.into_boxed_slice())
    }

    /// A table of literal, unprefixed simple strings inherits the
    /// checked root's default namespace. Counts and their repairs have
    /// already been admitted. Decode all other shapes with the full reader.
    fn literal_items(&mut self, tail: &[u8]) -> bool {
        let Some(mut body) = tail.strip_suffix(b"</sst>") else {
            return false;
        };
        // A late rich-text run would discard the entire literal prefix.
        // Raw '<' cannot occur in a literal, so this probe is unambiguous.
        if self.tolerance.is_some() && memchr::memmem::find(body, b"<r").is_some() {
            return false;
        }
        while !body.is_empty() {
            let Some(rest) = body
                .strip_prefix(b"<si><t>")
                .or_else(|| body.strip_prefix(br#"<si><t xml:space="preserve">"#))
            else {
                break;
            };
            let Some(end) = memchr::memchr(b'<', rest) else {
                break;
            };
            let Some(next) = rest[end..].strip_prefix(b"</t></si>") else {
                break;
            };
            let literal = &rest[..end];
            // The encoded byte length bounds the decoded character count.
            // Defer longer items to the exact character check in finish().
            if literal.len() > MAX_CELL_CHARACTERS || self.strings.try_reserve(1).is_err() {
                break;
            }
            let text = if self.tolerance.is_some() {
                let Ok(text) = std::str::from_utf8(literal) else {
                    break;
                };
                if text.contains("_x") {
                    break;
                }
                if memchr::memchr3(b'\r', b'&', b'>', literal).is_none() {
                    Text::from(text)
                } else {
                    if text.contains("&#") || text.contains('>') {
                        break;
                    }
                    let Ok(text) = xml_text(text) else {
                        break;
                    };
                    // Only the five XML predefined entities are accepted.
                    let Ok(text) = quick_xml::escape::unescape_with(
                        &text,
                        quick_xml::escape::resolve_xml_entity,
                    ) else {
                        break;
                    };
                    Text::from(text.as_ref())
                }
            } else if literal
                .iter()
                .all(|&b| (b' '..=b'~').contains(&b) && !matches!(b, b'&' | b'_' | b'>'))
            {
                Text::from(std::str::from_utf8(literal).expect("literal shared string is ASCII"))
            } else {
                break;
            };
            self.strings.push(text);
            body = next;
        }
        if body.is_empty() {
            true
        } else {
            self.strings.clear();
            false
        }
    }

    fn reserve_hint(&mut self, element: &BytesStart<'_>, decoder: Decoder) -> Result<()> {
        let hint = self
            .count_hint(element, b"uniqueCount", decoder)?
            .unwrap_or(0)
            .min(MAX_PREALLOCATED_STRINGS);
        self.count_hint(element, b"count", decoder)?;
        self.strings
            .try_reserve(hint)
            .map_err(|source| allocation("shared-string table", source))
    }

    /// The location of the item being parsed: the index it will take.
    fn item_location(&self) -> Location {
        Location::SharedStringItem(u32::try_from(self.strings.len()).unwrap_or(u32::MAX))
    }

    /// Accept an item whose text elements break the content model — simple
    /// and rich text mixed, or a repeated `t` — keeping
    /// every text element's characters in document order, as LibreOffice
    /// appends each portion; or refuse it with `error`.
    fn tolerate_run_structure(&mut self, error: crate::Error) -> Result<()> {
        let location = self.item_location();
        let tolerance = self.tolerance.as_deref_mut().ok_or(error)?;
        tolerance.record(SharedStringsDefect::RunStructure, location);
        Ok(())
    }

    /// Read one advisory `sst` count hint.
    ///
    /// ECMA-376 §18.4.9 makes `count`/`uniqueCount` optional informational
    /// attributes that Excel and LibreOffice ignore. When repairs apply, an
    /// unparseable or out-of-range hint is treated as
    /// absent and recorded; the table's items are authoritative either way.
    fn count_hint(
        &mut self,
        element: &BytesStart<'_>,
        name: &[u8],
        decoder: Decoder,
    ) -> Result<Option<usize>> {
        // Attribute decoding failures are XML defects and stay fatal.
        let Some(value) = unqualified_attribute_value(element, name, decoder)? else {
            return Ok(None);
        };
        match parse_count_hint_value(&value, name) {
            Ok(hint) => Ok(Some(hint)),
            Err(error) => {
                let tolerance = self.tolerance.as_deref_mut().ok_or(error)?;
                tolerance.record(SharedStringsDefect::CountHint, Location::SharedStringTable);
                Ok(None)
            },
        }
    }

    fn start(
        &mut self,
        parent: Context,
        namespace: &ResolveResult<'_>,
        element: &BytesStart<'_>,
    ) -> Result<Context> {
        if parent == Context::Table && is_spreadsheetml_name(namespace, element.name(), b"si") {
            if self.item.is_some() {
                return Err(invalid("nested shared-string item"));
            }
            self.item = Some(Item::default());
            return Ok(Context::Item);
        }
        if parent == Context::Item && is_spreadsheetml_name(namespace, element.name(), b"t") {
            let item = self
                .item
                .as_mut()
                .ok_or_else(|| invalid("shared-string text outside an item"))?;
            item.breaks.before_text(&item.text)?;
            if item.state.text().is_err() {
                self.tolerate_run_structure(invalid(
                    "shared-string item mixes or duplicates simple and rich text",
                ))?;
            }
            return Ok(Context::Text);
        }
        if parent == Context::Item && is_spreadsheetml_name(namespace, element.name(), b"r") {
            let item = self
                .item
                .as_mut()
                .ok_or_else(|| invalid("shared-string run outside an item"))?;
            if item.state.run().is_err() {
                self.tolerate_run_structure(invalid(
                    "shared-string item mixes simple and rich text",
                ))?;
            }
            let item = self
                .item
                .as_mut()
                .ok_or_else(|| invalid("shared-string run outside an item"))?;
            item.runs = item
                .runs
                .checked_add(1)
                .filter(|count| *count <= MAX_RUNS)
                .ok_or_else(|| invalid("shared string has too many rich-text runs"))?;
            return Ok(Context::Run);
        }
        if parent == Context::Run && is_spreadsheetml_name(namespace, element.name(), b"t") {
            let item = self
                .item
                .as_mut()
                .ok_or_else(|| invalid("shared-string run text outside an item"))?;
            item.breaks.before_text(&item.text)?;
            if item.state.run_text().is_err() {
                self.tolerate_run_structure(invalid("shared-string run has duplicate text"))?;
            }
            return Ok(Context::Text);
        }
        if parent == Context::Item && is_spreadsheetml_name(namespace, element.name(), b"rPh") {
            let item = self
                .item
                .as_mut()
                .ok_or_else(|| invalid("phonetic run outside a shared-string item"))?;
            item.phonetic_runs = item
                .phonetic_runs
                .checked_add(1)
                .filter(|count| *count <= MAX_RUNS)
                .ok_or_else(|| invalid("shared string has too many phonetic runs"))?;
            return Ok(Context::Phonetic);
        }
        Ok(Context::Other)
    }

    fn push_text(&mut self, value: &str) -> Result<()> {
        let item = self
            .item
            .as_mut()
            .ok_or_else(|| invalid("shared-string text outside an item"))?;
        item.text
            .len()
            .checked_add(value.len())
            .filter(|length| *length <= MAX_ENCODED_TEXT_BYTES)
            .ok_or_else(|| invalid("shared-string encoded text is too large"))?;
        item.text
            .try_reserve(value.len())
            .map_err(|source| allocation("shared-string text", source))?;
        item.text.push_str(value);
        Ok(())
    }

    fn finish(&mut self, context: Context) -> Result<()> {
        if context != Context::Item {
            return Ok(());
        }
        let item = self
            .item
            .take()
            .ok_or_else(|| invalid("missing shared-string item"))?;
        let (text, replaced) = item.breaks.decode(item.text, self.tolerance.is_some())?;
        let location = self.item_location();
        if replaced && let Some(tolerance) = self.tolerance.as_deref_mut() {
            tolerance.record(SharedStringsDefect::UnpairedEscape, location);
        }
        if text.chars().count() > MAX_CELL_CHARACTERS {
            return Err(invalid(format!(
                "shared string exceeds {MAX_CELL_CHARACTERS} characters"
            )));
        }
        self.strings
            .try_reserve(1)
            .map_err(|source| allocation("shared-string table", source))?;
        self.strings.push(text.into());
        Ok(())
    }
}

fn current(stack: &[Context]) -> Result<Context> {
    stack
        .last()
        .copied()
        .ok_or_else(|| invalid("shared strings XML is missing its root context"))
}

fn parse_count_hint_value(value: &str, name: &[u8]) -> Result<usize> {
    let count = value.parse::<u64>().map_err(|_source| {
        invalid(format!(
            "invalid shared-string {} '{value}'",
            String::from_utf8_lossy(name)
        ))
    })?;
    if count > MAX_OFFICE_COUNT {
        return Err(invalid(format!(
            "shared-string {} exceeds {MAX_OFFICE_COUNT}",
            String::from_utf8_lossy(name)
        )));
    }
    usize::try_from(count)
        .map_err(|_source| invalid("shared-string count does not fit this platform"))
}

pub(crate) fn decode_spreadsheet_text(value: &str) -> Result<String> {
    decode_spreadsheet_text_with(value, false, &[]).map(|(decoded, _)| decoded)
}

/// An escape belongs to a single SpreadsheetML text element. XML references
/// and CDATA can split the token within that element. Separate tokens for
/// the two halves of a UTF-16 pair can still be adjacent across runs.
#[derive(Debug, Default)]
pub(crate) struct TextBreaks(Vec<usize>);

impl TextBreaks {
    pub(crate) fn before_text(&mut self, value: &str) -> Result<()> {
        // Only an underscore in the last six bytes can start a split token.
        let start = value
            .len()
            .saturating_sub(6)
            .max(self.0.last().copied().unwrap_or(0));
        if value.as_bytes()[start..].contains(&b'_') {
            self.0
                .try_reserve(1)
                .map_err(|source| allocation("text boundaries", source))?;
            self.0.push(value.len());
        }
        Ok(())
    }

    pub(crate) fn decode(self, value: String, lossy: bool) -> Result<(String, bool)> {
        if value.len() < 7 || !value.as_bytes().contains(&b'_') {
            return Ok((value, false));
        }
        decode_spreadsheet_text_with(&value, lossy, &self.0)
    }
}

/// Decode `_xHHHH_` escapes. With `lossy`, an escape encoding an unpaired
/// surrogate decodes to U+FFFD instead of failing, and
/// the returned flag reports whether any such replacement was made.
fn decode_spreadsheet_text_with(
    value: &str,
    lossy: bool,
    mut breaks: &[usize],
) -> Result<(String, bool)> {
    let mut replaced = false;
    let bytes = value.as_bytes();
    let mut escape_at = |start| {
        let (unit, end) = spreadsheet_escape_at(bytes, start)?;
        while breaks.first().is_some_and(|&at| at <= start) {
            breaks = &breaks[1..];
        }
        breaks
            .first()
            .is_none_or(|&at| end <= at)
            .then_some((unit, end))
    };
    let mut decoded = String::new();
    decoded
        .try_reserve(value.len())
        .map_err(|source| allocation("shared-string decoded text", source))?;
    let mut copied_until = 0;
    let mut index = 0;

    while index + 7 <= bytes.len() {
        let Some(offset) = memchr::memchr(b'_', &bytes[index..]) else {
            break;
        };
        index += offset;
        let Some((unit, end)) = escape_at(index) else {
            index += 1;
            continue;
        };
        decoded.push_str(&value[copied_until..index]);
        if (0xD800..=0xDBFF).contains(&unit) {
            let low = escape_at(end).filter(|(low, _)| (0xDC00..=0xDFFF).contains(low));
            let Some((low, pair_end)) = low else {
                if !lossy {
                    return Err(invalid(format!(
                        "unpaired high surrogate in SpreadsheetML escape at byte {index}"
                    )));
                }
                decoded.push(char::REPLACEMENT_CHARACTER);
                replaced = true;
                index = end;
                copied_until = end;
                continue;
            };
            let scalar = 0x1_0000 + ((u32::from(unit) - 0xD800) << 10) + (u32::from(low) - 0xDC00);
            let character = char::from_u32(scalar).ok_or_else(|| {
                invalid(format!(
                    "invalid surrogate pair in SpreadsheetML escape at byte {index}"
                ))
            })?;
            decoded.push(character);
            index = pair_end;
            copied_until = pair_end;
        } else if (0xDC00..=0xDFFF).contains(&unit) {
            if !lossy {
                return Err(invalid(format!(
                    "unpaired low surrogate in SpreadsheetML escape at byte {index}"
                )));
            }
            decoded.push(char::REPLACEMENT_CHARACTER);
            replaced = true;
            index = end;
            copied_until = end;
        } else {
            let character = char::from_u32(u32::from(unit)).ok_or_else(|| {
                invalid(format!(
                    "invalid code unit in SpreadsheetML escape at byte {index}"
                ))
            })?;
            decoded.push(character);
            index = end;
            copied_until = end;
        }
    }
    decoded.push_str(&value[copied_until..]);
    Ok((decoded, replaced))
}

/// A literal `_xHHHH` may already end in an underscore, or gain one when
/// the next character is encoded as a SpreadsheetML escape.
pub(crate) fn needs_underscore_escape(tail: &str) -> bool {
    let Some((digits, rest)) = tail.strip_prefix("_x").and_then(|s| s.split_at_checked(4)) else {
        return false;
    };
    digits.bytes().all(|b| b.is_ascii_hexdigit())
        && rest.starts_with(|c| c == '_' || needs_spreadsheet_escape(c))
}

pub(crate) fn needs_spreadsheet_escape(c: char) -> bool {
    matches!(c, '\0'..='\u{8}' | '\u{b}'..='\u{1f}' | '\u{fffe}' | '\u{ffff}')
}

/// Encode XML-illegal controls and carriage returns (which XML otherwise
/// normalizes to LF). Protect literal `_xHHHH_` sequences from
/// `SpreadsheetML`'s second decoding layer.
pub(crate) fn encode_spreadsheet_text(value: &str) -> String {
    let mut encoded = String::with_capacity(value.len());
    for (at, character) in value.char_indices() {
        if character == '_' && needs_underscore_escape(&value[at..]) {
            encoded.push_str("_x005F_");
            continue;
        }
        if !needs_spreadsheet_escape(character) {
            encoded.push(character);
            continue;
        }
        let mut units = [0; 2];
        for unit in character.encode_utf16(&mut units) {
            use std::fmt::Write as _;
            write!(encoded, "_x{unit:04X}_").unwrap_or_else(|error| {
                crate::error::panic_error_invariant("writing to a String is infallible", error)
            });
        }
    }
    encoded
}

pub(crate) fn spreadsheet_escape_at(bytes: &[u8], index: usize) -> Option<(u16, usize)> {
    let escape = bytes.get(index..index.checked_add(7)?)?;
    if escape[0] != b'_' || escape[1] != b'x' || escape[6] != b'_' {
        return None;
    }
    let mut value = 0u16;
    for byte in &escape[2..6] {
        value = value.checked_mul(16)?;
        value = value.checked_add(u16::from(hex(*byte)?))?;
    }
    Some((value, index + 7))
}

fn hex(byte: u8) -> Option<u8> {
    match byte {
        b'0'..=b'9' => Some(byte - b'0'),
        b'a'..=b'f' => Some(byte - b'a' + 10),
        b'A'..=b'F' => Some(byte - b'A' + 10),
        _ => None,
    }
}

#[cfg(test)]
mod tests {
    use std::io::Cursor;

    use litchi_ooxml_common::mce::{Capabilities, StreamError, StreamLimits};

    use super::*;
    use crate::pinned_rows::assert_rows;

    #[allow(clippy::result_large_err)]
    fn streaming_run(
        content: &[u8],
        capabilities: &Capabilities,
        limits: &StreamLimits,
        requested: &[usize],
    ) -> std::result::Result<Selected, StreamError<crate::Error, crate::Error>> {
        let mut input = Cursor::new(content);
        stream_selected(&mut input, capabilities, limits, requested)
    }

    #[allow(clippy::result_large_err)]
    fn streaming_default(
        content: &[u8],
        requested: &[usize],
    ) -> std::result::Result<Selected, StreamError<crate::Error, crate::Error>> {
        streaming_run(
            content,
            &Capabilities::default(),
            &StreamLimits::default(),
            requested,
        )
    }

    #[test]
    fn large_simple_tables_observe_decoding_and_per_item_limits() {
        let prefix = "<si><t>A_B &amp; 東京 &lt; C</t></si>".repeat(1000);
        for last in [
            "&quot;last&apos;",
            "a\r\nb\rc",
            "_x0041_",
            "&#65;",
            "bad &unknown;",
        ] {
            let xml = format!(
                r#"<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">{prefix}<si><t>{last}</t></si></sst>"#
            );
            let mut report = ToleranceReport::default();
            let result = parse_repairing(xml.as_bytes(), &mut report);
            if last.contains("unknown") {
                assert!(result.is_err());
            } else {
                assert_eq!(result.unwrap(), parse(xml.as_bytes()).unwrap());
            }
        }
        let oversized = "a".repeat(MAX_CELL_CHARACTERS + 1);
        let xml = format!(
            r#"<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><si><t>{oversized}</t></si></sst>"#
        );
        assert!(parse_repairing(xml.as_bytes(), &mut ToleranceReport::default()).is_err());
    }

    #[test]
    fn streaming_selects_plain_requested_indexes() {
        let xml = br#"<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
            <si><t>first</t></si>
            <si><t>middle</t></si>
            <si><t>last</t></si>
        </sst>"#;

        let first = streaming_default(xml, &[0]).expect("first shared string");
        assert_eq!(first.count, 3);
        assert_eq!(
            first.requested.first().map(|(_, text)| text.as_str()),
            Some("first")
        );
        assert!(!first.unsupported_rich);

        let last = streaming_default(xml, &[2]).expect("last shared string");
        assert_eq!(last.count, 3);
        assert_eq!(
            last.requested.first().map(|(_, text)| text.as_str()),
            Some("last")
        );

        let missing = streaming_default(xml, &[3]).expect("missing shared string");
        assert_eq!(missing.count, 3);
        assert!(missing.requested.is_empty());
    }

    #[test]
    fn streaming_decodes_split_reference_escapes() {
        let xml = br#"<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
            <si><t>_xD83D&#x5f;_xDE00_</t></si>
            <si><t>A&amp;B&#x21;</t></si>
        </sst>"#;

        let split = streaming_default(xml, &[0]).expect("split SpreadsheetML escape");
        assert_eq!(
            split.requested.first().map(|(_, text)| text.as_str()),
            Some("😀")
        );

        let references = streaming_default(xml, &[1]).expect("XML references");
        assert_eq!(
            references.requested.first().map(|(_, text)| text.as_str()),
            Some("A&B!")
        );
    }

    #[test]
    fn rich_text_limits_count_split_escape_fragments_as_literal_text() {
        let xml = |prefix: &str, left: &str, right: &str| {
            format!(
                r#"<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><si><r><t>{prefix}{left}</t></r><r><t>{right}</t></r></si></sst>"#
            )
        };
        let escape = "_x000D_";
        let prefix = "a".repeat(MAX_CELL_CHARACTERS - escape.len());
        for at in 1..escape.len() {
            let (left, right) = escape.split_at(at);
            let exact = xml(&prefix, left, right);
            let parsed = parse(exact.as_bytes()).unwrap();
            assert_eq!(parsed[0].as_str(), format!("{prefix}{escape}"));
            let selected = streaming_default(exact.as_bytes(), &[0]).unwrap();
            assert!(selected.unsupported_rich && !selected.irregular);

            let over = xml(&prefix, left, &format!("{right}!"));
            assert!(parse(over.as_bytes()).is_err());
            assert!(streaming_default(over.as_bytes(), &[]).is_err());
        }
        let pair = xml("a", "_xD83D_", "_xDE00_");
        assert_eq!(parse(pair.as_bytes()).unwrap()[0].as_str(), "a😀");
        assert!(!streaming_default(pair.as_bytes(), &[]).unwrap().irregular);
        let fragment = xml("a", "_xD83D__xDE", "00_");
        assert!(parse(fragment.as_bytes()).is_err());
        assert!(
            streaming_default(fragment.as_bytes(), &[])
                .unwrap()
                .irregular
        );
    }

    #[test]
    fn streaming_marks_unsupported_constructs_without_approximation() {
        let xml = br#"<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:x="urn:foreign">
            <si><t>safe</t></si>
            <si><r><t>rich</t></r></si>
            <si><rPh><t>phonetic</t></rPh></si>
            <si><extLst><ext/></extLst></si>
            <si><x:foreign/></si>
        </sst>"#;

        for index in 1..5 {
            let selected = streaming_default(xml, &[index]).expect("unsupported item");
            assert_eq!(selected.count, 5);
            assert!(selected.requested.is_empty(), "requested index {index}");
            assert!(selected.unsupported_rich);
        }
        let safe = streaming_default(xml, &[0]).expect("plain item");
        assert_eq!(
            safe.requested.first().map(|(_, text)| text.as_str()),
            Some("safe")
        );
        assert!(safe.unsupported_rich);
    }

    #[test]
    fn streaming_selects_mce_choice_or_fallback() {
        let xml = br#"<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
            xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"
            xmlns:x="urn:choice">
            <mc:AlternateContent>
                <mc:Choice Requires="x"><si><t>choice</t></si></mc:Choice>
                <mc:Fallback><si><t>fallback</t></si></mc:Fallback>
            </mc:AlternateContent>
        </sst>"#;

        let fallback = streaming_default(xml, &[0]).expect("fallback branch");
        assert_eq!(fallback.count, 1);
        assert_eq!(
            fallback.requested.first().map(|(_, text)| text.as_str()),
            Some("fallback")
        );
        assert!(!fallback.unsupported_rich);

        let mut capabilities = Capabilities::default();
        capabilities.understand_namespace("urn:choice");
        let choice = streaming_run(xml, &capabilities, &StreamLimits::default(), &[0])
            .expect("choice branch");
        assert_eq!(choice.count, 1);
        assert_eq!(
            choice.requested.first().map(|(_, text)| text.as_str()),
            Some("choice")
        );
        assert!(!choice.unsupported_rich);
    }

    #[test]
    fn streaming_drains_malformed_tail_and_rejects_roots() {
        let malformed_tail =
            br#"<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
            <si><t>requested</t></si><si><t>broken</si></sst>"#;
        assert!(streaming_default(malformed_tail, &[0]).is_err());

        let wrong_root =
            br#"<notSst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"/>"#;
        assert!(streaming_default(wrong_root, &[0]).is_err());

        let trailing_root =
            br#"<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"/><tail/>"#;
        assert!(streaming_default(trailing_root, &[]).is_err());
    }

    #[test]
    fn streaming_enforces_exact_stream_and_text_limits() {
        let empty = br#"<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"/>"#;

        let mut input_exact = StreamLimits::default();
        input_exact.processing.max_input_bytes = empty.len();
        assert!(streaming_run(empty, &Capabilities::default(), &input_exact, &[]).is_ok());
        input_exact.processing.max_input_bytes = empty.len() - 1;
        assert!(streaming_run(empty, &Capabilities::default(), &input_exact, &[]).is_err());

        let event_exact = StreamLimits {
            max_event_bytes: empty.len(),
            ..StreamLimits::default()
        };
        assert!(streaming_run(empty, &Capabilities::default(), &event_exact, &[]).is_ok());
        let event_under = StreamLimits {
            max_event_bytes: empty.len() - 1,
            ..event_exact
        };
        assert!(streaming_run(empty, &Capabilities::default(), &event_under, &[]).is_err());

        let exact_text = "_xD83D__xDE00_".repeat(MAX_CELL_CHARACTERS);
        let exact_xml = format!(
            r#"<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><si><t>{exact_text}</t></si></sst>"#
        );
        assert!(streaming_default(exact_xml.as_bytes(), &[]).is_ok());

        let too_many_chars = "a".repeat(MAX_CELL_CHARACTERS + 1);
        let too_many_xml = format!(
            r#"<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><si><t>{too_many_chars}</t></si></sst>"#
        );
        assert!(streaming_default(too_many_xml.as_bytes(), &[]).is_err());

        let over_encoded = format!("{exact_text}_xD83D__xDE00_");
        let over_encoded_xml = format!(
            r#"<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><si><t>{over_encoded}</t></si></sst>"#
        );
        assert!(streaming_default(over_encoded_xml.as_bytes(), &[]).is_err());
    }

    #[test]
    fn streaming_accepts_advisory_count_mismatches_and_rejects_bad_hints() {
        let mismatch = br#"<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="0" uniqueCount="2"><si><t>x</t></si></sst>"#;
        let selected = streaming_default(mismatch, &[]).expect("advisory mismatch");
        assert_eq!(selected.count, 1);

        assert!(!selected.irregular);

        // A malformed hint is repaired by the materializing parse; the
        // dependency scan reports the table as irregular instead.
        let invalid = br#"<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" uniqueCount="NaN"/>"#;
        assert!(streaming_default(invalid, &[]).expect("scanned").irregular);

        let excessive = br#"<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="2147483648"/>"#;
        assert!(
            streaming_default(excessive, &[])
                .expect("scanned")
                .irregular
        );
    }

    fn streaming_entries(selected: &Selected) -> Vec<(usize, &str)> {
        selected
            .requested
            .iter()
            .map(|(index, text)| (*index, text.as_str()))
            .collect()
    }

    #[test]
    fn simple_shared_strings_normalize_only_literal_carriage_returns() {
        for (text, expected) in [
            ("A\r\nB\rC\nD", "A\nB\nC\nD"),
            ("東京\r&amp;\r\nZ", "東京\n&\nZ"),
            ("&#13;\r\n_x000D_", "\r\n\r"),
        ] {
            let xml = item_table(&format!(r#"<t xml:space="preserve">{text}</t>"#));
            let mut report = ToleranceReport::default();
            let repaired = parse_repairing(xml.as_bytes(), &mut report).unwrap();
            assert_eq!(repaired[0].as_str(), expected);
            assert!(report.is_clean());
            assert_eq!(repaired, parse(xml.as_bytes()).unwrap());
            let selected = streaming_default(xml.as_bytes(), &[0]).unwrap();
            assert_eq!(streaming_entries(&selected), [(0, expected)]);
        }
    }

    #[test]
    fn literal_newlines_are_normalized_before_reference_and_string_decoding() {
        let xml = "<sst xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"><si><t>A\r\nB\rC<![CDATA[D\rE]]>&#13;F_x000D_G</t></si></sst>";
        let expected = "A\nB\nCD\nE\rF\rG";
        assert_eq!(parse(xml.as_bytes()).unwrap()[0].as_str(), expected);
        let selected = streaming_default(xml.as_bytes(), &[0]).unwrap();
        assert_eq!(streaming_entries(&selected), [(0, expected)]);
    }

    #[test]
    fn streaming_accepts_empty_request_without_retaining_items() {
        let xml = br#"<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><si><t>first</t></si><si><t>middle</t></si></sst>"#;

        let selected = streaming_default(xml, &[]).expect("empty request");
        assert_eq!(selected.count, 2);
        assert!(selected.requested.is_empty());
        assert!(!selected.unsupported_rich);
    }

    #[test]
    fn streaming_returns_first_middle_last_in_request_order() {
        let xml = br#"<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><si><t>first</t></si><si><t>ignored</t></si><si><t>middle</t></si><si><t>ignored too</t></si><si><t>last</t></si></sst>"#;

        let selected = streaming_default(xml, &[0, 2, 4]).expect("ordered selection");
        assert_eq!(selected.count, 5);
        assert_eq!(
            streaming_entries(&selected),
            vec![(0, "first"), (2, "middle"), (4, "last")]
        );
    }

    #[test]
    fn streaming_omits_missing_and_out_of_range_indexes() {
        let xml = br#"<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><si><t>first</t></si><si><t>middle</t></si><si><t>last</t></si></sst>"#;

        let selected = streaming_default(xml, &[0, 3, usize::MAX]).expect("out-of-range selection");
        assert_eq!(selected.count, 3);
        assert_eq!(streaming_entries(&selected), vec![(0, "first")]);
    }

    #[test]
    fn streaming_rejects_unsorted_and_duplicate_requests() {
        let xml = br#"<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"/>"#;

        assert!(streaming_default(xml, &[1, 0]).is_err());
        assert!(streaming_default(xml, &[1, 1]).is_err());
    }

    #[test]
    fn streaming_reports_rich_items_for_requested_and_unrequested_indexes() {
        let xml = br#"<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><si><t>safe</t></si><si><r><t>rich</t></r></si></sst>"#;

        let requested_rich = streaming_default(xml, &[1]).expect("requested rich item");
        assert_eq!(requested_rich.count, 2);
        assert!(requested_rich.requested.is_empty());
        assert!(requested_rich.unsupported_rich);

        let unrequested_rich = streaming_default(xml, &[0]).expect("unrequested rich item");
        assert_eq!(streaming_entries(&unrequested_rich), vec![(0, "safe")]);
        assert!(unrequested_rich.unsupported_rich);
    }

    #[test]
    fn streaming_drains_malformed_tail_after_selected_items() {
        let malformed_tail = br#"<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><si><t>first</t></si><si><t>middle</t></si><si><t>broken</si></sst>"#;

        assert!(streaming_default(malformed_tail, &[0, 1]).is_err());
    }

    #[test]
    fn streaming_accepts_exact_input_event_and_request_bounds() {
        let xml = br#"<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><si/><si/></sst>"#;
        let limits = StreamLimits {
            processing: litchi_ooxml_common::mce::Limits {
                max_input_bytes: xml.len(),
                ..StreamLimits::default().processing
            },
            max_events: 4,
            ..StreamLimits::default()
        };

        let selected = streaming_run(xml, &Capabilities::default(), &limits, &[0, 1])
            .expect("exact bounded selection");
        assert_eq!(selected.count, 2);
        assert_eq!(selected.requested.len(), 2);
        assert_eq!(streaming_entries(&selected), vec![(0, ""), (1, "")]);
    }

    #[test]
    fn preserves_indexes_and_resolves_plain_rich_and_escaped_text() {
        let xml = br#"<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" uniqueCount="4">
            <si><t>A &amp; B_x000A__xD83D__xDE00_</t></si>
            <si><t/></si>
            <si><r><rPr><b/></rPr><t>Rich &lt;</t></r><r><t><![CDATA[text>]]></t></r><rPh><t>ignored</t></rPh></si>
            <si/>
        </sst>"#;
        let strings = parse(xml).expect("valid shared strings");
        assert_eq!(strings.len(), 4);
        assert_eq!(strings[0].as_str(), "A & B\n😀");
        assert_eq!(strings[1].as_str(), "");
        assert_eq!(strings[2].as_str(), "Rich <text>");
        assert_eq!(strings[3].as_str(), "");
    }

    #[test]
    fn rejects_mixed_text_and_unpaired_surrogates() {
        let mixed = br#"<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><si><t>a</t><r><t>b</t></r></si></sst>"#;
        assert!(parse(mixed).is_err());
        assert!(decode_spreadsheet_text("_xD83D_").is_err());
        let excessive = br#"<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" uniqueCount="2147483648"/>"#;
        assert!(parse(excessive).is_err());
    }

    /// Mixed or repeated text elements keep every
    /// portion in document order and an unpaired surrogate escape decodes to
    /// U+FFFD, each recorded at the item; the strict parse keeps the errors,
    /// and the dependency scan reports the table as irregular.
    #[test]
    fn repairs_and_records_item_micro_structure_and_unpaired_escapes() {
        use crate::leniency::{Defect, SharedStringsDefect as D};

        let sst = |items: &str| {
            format!(
                r#"<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><si><t>ok</t></si>{items}</sst>"#
            )
        };
        for (items, expected_text, expected) in [
            (
                r#"<si><t>a</t><r><t>b</t></r></si>"#,
                "ab",
                vec![D::RunStructure],
            ),
            (
                r#"<si><r><t>a</t></r><t>b</t></si>"#,
                "ab",
                vec![D::RunStructure],
            ),
            (r#"<si><t>a</t><t>b</t></si>"#, "ab", vec![D::RunStructure]),
            (
                r#"<si><r><t>a</t><t>b</t></r></si>"#,
                "ab",
                vec![D::RunStructure],
            ),
            (
                r#"<si><t>x_xD83D_y</t></si>"#,
                "x\u{FFFD}y",
                vec![D::UnpairedEscape],
            ),
            (
                r#"<si><t>_xDC00__xD800_</t></si>"#,
                "\u{FFFD}\u{FFFD}",
                vec![D::UnpairedEscape],
            ),
        ] {
            let xml = sst(items);
            let mut report = ToleranceReport::default();
            let strings = parse_repairing(xml.as_bytes(), &mut report)
                .unwrap_or_else(|error| panic!("{items}: {error}"));
            assert_eq!(strings[1].as_str(), expected_text, "{items}");
            let recorded = report
                .iter()
                .map(|entry| {
                    assert_eq!(entry.location, Location::SharedStringItem(1), "{items}");
                    entry.defect
                })
                .collect::<Vec<_>>();
            let expected = expected
                .into_iter()
                .map(Defect::SharedStrings)
                .collect::<Vec<_>>();
            assert_eq!(recorded, expected, "{items}");
            assert!(
                parse(xml.as_bytes()).is_err(),
                "strict parse accepted {items}"
            );
            let selected = streaming_default(xml.as_bytes(), &[0, 1]).expect("scanned");
            assert!(selected.irregular, "{items}");
        }

        // A conformant table repairs nothing and stays regular.
        let xml = sst(r#"<si><r><t>a</t></r><r><t>_xD83D__xDE00_</t></r></si>"#);
        let mut report = ToleranceReport::default();
        let strings = parse_repairing(xml.as_bytes(), &mut report).expect("conformant");
        assert_eq!(strings[1].as_str(), "a😀");
        assert!(report.is_clean());
        assert!(
            !streaming_default(xml.as_bytes(), &[1])
                .expect("scanned")
                .irregular
        );
    }

    #[test]
    fn text_encoding_round_trips_controls_and_literal_escape_syntax() {
        let original = "literal _x0041_\u{1} and 😀\r\n";
        let encoded = encode_spreadsheet_text(original);
        assert_eq!(encoded, "literal _x005F_x0041__x0001_ and 😀_x000D_\n");
        assert_eq!(
            decode_spreadsheet_text(&encoded).expect("decode encoded text"),
            original
        );
    }

    #[test]
    fn encoded_controls_cannot_complete_a_literal_escape() {
        use crate::source_attributes::{escaped_xstring, escaped_xstring_len, try_escaped_xstring};

        for original in [
            "_x0041\u{b}",
            "_x0041\r",
            "_xD800\u{fffe}",
            "_x0000\u{ffff}",
            "_x0041_x005F_",
            "_x00😀_\t&<_x004A\n",
        ] {
            let encoded = encode_spreadsheet_text(original);
            assert_eq!(
                crate::workbook::Patch::inline_string_xml_len(original),
                litchi_core::xml::escape_xml(&encoded).len()
            );
            assert!(!encoded.contains(['\u{b}', '\r', '\u{fffe}', '\u{ffff}']));
            assert_eq!(decode_spreadsheet_text(&encoded).unwrap(), original);

            let attribute = try_escaped_xstring(original).unwrap();
            assert_eq!(attribute.len(), escaped_xstring_len(original).unwrap());
            assert_eq!(attribute, escaped_xstring(original));
            let xml = std::str::from_utf8(&attribute).unwrap();
            let unescaped = quick_xml::escape::unescape(xml).unwrap();
            assert_eq!(decode_spreadsheet_text(&unescaped).unwrap(), original);
        }
    }

    fn scalar_decode_spreadsheet_text(value: &str) -> Result<String> {
        let bytes = value.as_bytes();
        let mut decoded = String::with_capacity(value.len());
        let mut copied_until = 0;
        let mut index = 0;

        while index + 7 <= bytes.len() {
            let Some((unit, end)) = spreadsheet_escape_at(bytes, index) else {
                index += 1;
                continue;
            };
            decoded.push_str(&value[copied_until..index]);
            if (0xD800..=0xDBFF).contains(&unit) {
                let Some((low, pair_end)) = spreadsheet_escape_at(bytes, end) else {
                    return Err(invalid(format!(
                        "unpaired high surrogate in SpreadsheetML escape at byte {index}"
                    )));
                };
                if !(0xDC00..=0xDFFF).contains(&low) {
                    return Err(invalid(format!(
                        "unpaired high surrogate in SpreadsheetML escape at byte {index}"
                    )));
                }
                let scalar =
                    0x1_0000 + ((u32::from(unit) - 0xD800) << 10) + (u32::from(low) - 0xDC00);
                let character = char::from_u32(scalar).ok_or_else(|| {
                    invalid(format!(
                        "invalid surrogate pair in SpreadsheetML escape at byte {index}"
                    ))
                })?;
                decoded.push(character);
                index = pair_end;
                copied_until = pair_end;
            } else if (0xDC00..=0xDFFF).contains(&unit) {
                return Err(invalid(format!(
                    "unpaired low surrogate in SpreadsheetML escape at byte {index}"
                )));
            } else {
                let character = char::from_u32(u32::from(unit)).ok_or_else(|| {
                    invalid(format!(
                        "invalid code unit in SpreadsheetML escape at byte {index}"
                    ))
                })?;
                decoded.push(character);
                index = end;
                copied_until = end;
            }
        }
        decoded.push_str(&value[copied_until..]);
        Ok(decoded)
    }

    #[test]
    fn decode_spreadsheet_text_matches_scalar_reference() {
        let cases = [
            "".to_owned(),
            "plain ASCII without escape markers".to_owned(),
            "Unicode café 日本語 😀 e\u{301}".to_owned(),
            "_x0041_".to_owned(),
            "literal __x0041_ and _x12G4_".to_owned(),
            "truncated _x0041".to_owned(),
            "_xD83D__xDE00_".to_owned(),
            "prefixé_xD83D__xDE00_suffix".to_owned(),
            "é_xD800_".to_owned(),
            "_xD800__x0041_".to_owned(),
            "_xDC00_".to_owned(),
            format!("{} tail", "x".repeat(4096)),
        ];

        for value in cases {
            let actual = decode_spreadsheet_text(&value).map_err(|error| error.to_string());
            let expected =
                scalar_decode_spreadsheet_text(&value).map_err(|error| error.to_string());
            assert_eq!(actual, expected, "input: {value:?}");
        }
    }

    #[test]
    fn decode_spreadsheet_text_keeps_surrogate_error_byte_offsets() {
        let high = decode_spreadsheet_text("é_xD800_").expect_err("unpaired high surrogate");
        assert!(high.to_string().contains("at byte 2"));

        let wrong_low =
            decode_spreadsheet_text("_xD800__x0041_").expect_err("wrong surrogate pair");
        assert!(wrong_low.to_string().contains("at byte 0"));

        let low = decode_spreadsheet_text("😀_xDC00_").expect_err("unpaired low surrogate");
        assert!(low.to_string().contains("at byte 4"));
    }

    fn item_table(body: &str) -> String {
        format!(
            r#"<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><si>{body}</si></sst>"#
        )
    }

    // The three tables below share their item bodies: every transition of the
    // simple/rich item machine (valid orders, each mixed pair, duplicates,
    // runs without text, phonetic runs).

    #[test]
    fn item_machine_strict_parse_outcomes_are_pinned() {
        const EXPECTED: &[(&str, &str)] = &[
            (r#""#, "ok \"\""),
            (r#"<t>a</t>"#, "ok \"a\""),
            (r#"<t/>"#, "ok \"\""),
            (r#"<r><t>a</t></r>"#, "ok \"a\""),
            (r#"<r><t>a</t></r><r><t>b</t></r>"#, "ok \"ab\""),
            (
                r#"<t>a</t><t>b</t>"#,
                "invalid XLSX structure: shared-string item mixes or duplicates simple and rich text",
            ),
            (
                r#"<t>a</t><r><t>b</t></r>"#,
                "invalid XLSX structure: shared-string item mixes simple and rich text",
            ),
            (
                r#"<r><t>a</t></r><t>b</t>"#,
                "invalid XLSX structure: shared-string item mixes or duplicates simple and rich text",
            ),
            (
                r#"<r><t>a</t><t>b</t></r>"#,
                "invalid XLSX structure: shared-string run has duplicate text",
            ),
            (
                r#"<r><t>a</t></r><r><t>b</t><t>c</t></r>"#,
                "invalid XLSX structure: shared-string run has duplicate text",
            ),
            (
                r#"<t>a</t><r><t>b</t></r><r><t>c</t></r>"#,
                "invalid XLSX structure: shared-string item mixes simple and rich text",
            ),
            (
                r#"<r><t>a</t></r><t>b</t><r><t>c</t></r>"#,
                "invalid XLSX structure: shared-string item mixes or duplicates simple and rich text",
            ),
            (
                r#"<r><t>a</t></r><t>b</t><t>c</t>"#,
                "invalid XLSX structure: shared-string item mixes or duplicates simple and rich text",
            ),
            (
                r#"<t>a</t><r><t>b</t><t>c</t></r>"#,
                "invalid XLSX structure: shared-string item mixes simple and rich text",
            ),
            (
                r#"<t>a</t><t>b</t><r><t>c</t></r>"#,
                "invalid XLSX structure: shared-string item mixes or duplicates simple and rich text",
            ),
            (r#"<r/>"#, "ok \"\""),
            (r#"<r></r>"#, "ok \"\""),
            (r#"<r><rPr/></r>"#, "ok \"\""),
            (
                r#"<t>a</t><r/>"#,
                "invalid XLSX structure: shared-string item mixes simple and rich text",
            ),
            (
                r#"<r><t>a</t></r><rPh sb="0" eb="1"><t>p</t></rPh>"#,
                "ok \"a\"",
            ),
            (
                r#"<t>a</t><rPh sb="0" eb="1"><t>p</t></rPh><t>b</t>"#,
                "invalid XLSX structure: shared-string item mixes or duplicates simple and rich text",
            ),
            (
                r#"<rPh sb="0" eb="1"><t>p</t></rPh><r><t>a</t></r>"#,
                "ok \"a\"",
            ),
        ];
        assert_rows(EXPECTED, |body| match parse(item_table(body).as_bytes()) {
            Ok(strings) => format!("ok {:?}", strings[0].as_str()),
            Err(error) => error.to_string(),
        });
    }

    #[test]
    fn item_machine_repairing_parse_outcomes_are_pinned() {
        const EXPECTED: &[(&str, &str)] = &[
            (r#""#, "ok \"\" "),
            (r#"<t>a</t>"#, "ok \"a\" "),
            (r#"<t/>"#, "ok \"\" "),
            (r#"<r><t>a</t></r>"#, "ok \"a\" "),
            (r#"<r><t>a</t></r><r><t>b</t></r>"#, "ok \"ab\" "),
            (
                r#"<t>a</t><t>b</t>"#,
                "ok \"ab\" SharedStrings(RunStructure)",
            ),
            (
                r#"<t>a</t><r><t>b</t></r>"#,
                "ok \"ab\" SharedStrings(RunStructure)",
            ),
            (
                r#"<r><t>a</t></r><t>b</t>"#,
                "ok \"ab\" SharedStrings(RunStructure)",
            ),
            (
                r#"<r><t>a</t><t>b</t></r>"#,
                "ok \"ab\" SharedStrings(RunStructure)",
            ),
            (
                r#"<r><t>a</t></r><r><t>b</t><t>c</t></r>"#,
                "ok \"abc\" SharedStrings(RunStructure)",
            ),
            (
                r#"<t>a</t><r><t>b</t></r><r><t>c</t></r>"#,
                "ok \"abc\" SharedStrings(RunStructure),SharedStrings(RunStructure)",
            ),
            (
                r#"<r><t>a</t></r><t>b</t><r><t>c</t></r>"#,
                "ok \"abc\" SharedStrings(RunStructure),SharedStrings(RunStructure)",
            ),
            (
                r#"<r><t>a</t></r><t>b</t><t>c</t>"#,
                "ok \"abc\" SharedStrings(RunStructure),SharedStrings(RunStructure)",
            ),
            (
                r#"<t>a</t><r><t>b</t><t>c</t></r>"#,
                "ok \"abc\" SharedStrings(RunStructure),SharedStrings(RunStructure)",
            ),
            (
                r#"<t>a</t><t>b</t><r><t>c</t></r>"#,
                "ok \"abc\" SharedStrings(RunStructure),SharedStrings(RunStructure)",
            ),
            (r#"<r/>"#, "ok \"\" "),
            (r#"<r></r>"#, "ok \"\" "),
            (r#"<r><rPr/></r>"#, "ok \"\" "),
            (r#"<t>a</t><r/>"#, "ok \"a\" SharedStrings(RunStructure)"),
            (
                r#"<r><t>a</t></r><rPh sb="0" eb="1"><t>p</t></rPh>"#,
                "ok \"a\" ",
            ),
            (
                r#"<t>a</t><rPh sb="0" eb="1"><t>p</t></rPh><t>b</t>"#,
                "ok \"ab\" SharedStrings(RunStructure)",
            ),
            (
                r#"<rPh sb="0" eb="1"><t>p</t></rPh><r><t>a</t></r>"#,
                "ok \"a\" ",
            ),
        ];
        assert_rows(EXPECTED, |body| {
            let mut report = ToleranceReport::default();
            match parse_repairing(item_table(body).as_bytes(), &mut report) {
                Ok(strings) => {
                    let defects = report
                        .iter()
                        .map(|entry| format!("{:?}", entry.defect))
                        .collect::<Vec<_>>();
                    format!("ok {:?} {}", strings[0].as_str(), defects.join(","))
                },
                Err(error) => error.to_string(),
            }
        });
    }

    #[test]
    fn item_machine_selected_scan_outcomes_are_pinned() {
        const EXPECTED: &[(&str, &str)] = &[
            (
                r#""#,
                "irregular=false unsupported_rich=false requested=[(0, \"\")]",
            ),
            (
                r#"<t>a</t>"#,
                "irregular=false unsupported_rich=false requested=[(0, \"a\")]",
            ),
            (
                r#"<t/>"#,
                "irregular=false unsupported_rich=false requested=[(0, \"\")]",
            ),
            (
                r#"<r><t>a</t></r>"#,
                "irregular=false unsupported_rich=true requested=[]",
            ),
            (
                r#"<r><t>a</t></r><r><t>b</t></r>"#,
                "irregular=false unsupported_rich=true requested=[]",
            ),
            (
                r#"<t>a</t><t>b</t>"#,
                "irregular=true unsupported_rich=false requested=[(0, \"ab\")]",
            ),
            (
                r#"<t>a</t><r><t>b</t></r>"#,
                "irregular=true unsupported_rich=true requested=[]",
            ),
            (
                r#"<r><t>a</t></r><t>b</t>"#,
                "irregular=true unsupported_rich=true requested=[]",
            ),
            (
                r#"<r><t>a</t><t>b</t></r>"#,
                "irregular=true unsupported_rich=true requested=[]",
            ),
            (
                r#"<r><t>a</t></r><r><t>b</t><t>c</t></r>"#,
                "irregular=true unsupported_rich=true requested=[]",
            ),
            (
                r#"<t>a</t><r><t>b</t></r><r><t>c</t></r>"#,
                "irregular=true unsupported_rich=true requested=[]",
            ),
            (
                r#"<r><t>a</t></r><t>b</t><r><t>c</t></r>"#,
                "irregular=true unsupported_rich=true requested=[]",
            ),
            (
                r#"<r><t>a</t></r><t>b</t><t>c</t>"#,
                "irregular=true unsupported_rich=true requested=[]",
            ),
            (
                r#"<t>a</t><r><t>b</t><t>c</t></r>"#,
                "irregular=true unsupported_rich=true requested=[]",
            ),
            (
                r#"<t>a</t><t>b</t><r><t>c</t></r>"#,
                "irregular=true unsupported_rich=true requested=[]",
            ),
            (
                r#"<r/>"#,
                "irregular=false unsupported_rich=true requested=[]",
            ),
            (
                r#"<r></r>"#,
                "irregular=false unsupported_rich=true requested=[]",
            ),
            (
                r#"<r><rPr/></r>"#,
                "irregular=false unsupported_rich=true requested=[]",
            ),
            (
                r#"<t>a</t><r/>"#,
                "irregular=true unsupported_rich=true requested=[]",
            ),
            (
                r#"<r><t>a</t></r><rPh sb="0" eb="1"><t>p</t></rPh>"#,
                "irregular=false unsupported_rich=true requested=[]",
            ),
            (
                r#"<t>a</t><rPh sb="0" eb="1"><t>p</t></rPh><t>b</t>"#,
                "irregular=true unsupported_rich=true requested=[]",
            ),
            (
                r#"<rPh sb="0" eb="1"><t>p</t></rPh><r><t>a</t></r>"#,
                "irregular=false unsupported_rich=true requested=[]",
            ),
        ];
        assert_rows(EXPECTED, |body| {
            match streaming_default(item_table(body).as_bytes(), &[0]) {
                Ok(selected) => format!(
                    "irregular={} unsupported_rich={} requested={:?}",
                    selected.irregular,
                    selected.unsupported_rich,
                    selected
                        .requested
                        .iter()
                        .map(|(index, text)| (*index, text.as_str()))
                        .collect::<Vec<_>>()
                ),
                Err(error) => error.to_string(),
            }
        });
    }
}
