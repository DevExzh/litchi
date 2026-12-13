//! Bounded semantic plain-text output to caller-owned sequential sinks.

use std::error::Error as StdError;
use std::fmt;
use std::io::{self, Write};

/// Conservative default ceiling for one semantic text conversion.
pub const DEFAULT_MAX_TEXT_OUTPUT_BYTES: u64 = 64 * 1024 * 1024;
/// Conservative default ceiling for semantic objects emitted by one conversion.
pub const DEFAULT_MAX_TEXT_OUTPUT_OBJECTS: u64 = 1_000_000;
/// Conservative default ceiling for cells visited while projecting a dense
/// rectangular worksheet to text.
pub const DEFAULT_MAX_TEXT_OUTPUT_CELLS: u64 = 4_000_000;

/// How a worksheet's cells are laid out as text.
///
/// The dense layout follows the used range, so a sparse worksheet whose used
/// range is huge (a single value in `IU65536`, for example) lays out millions
/// of empty cells; the sparse layout writes only the cells that hold text,
/// each with its position. [`Self::Automatic`], the default, keeps the dense
/// layout whenever it fits the cell budget.
///
/// ```
/// use litchi_core::text_output::{SheetTextLayout, TextOutputOptions};
///
/// let options = TextOutputOptions::default();
/// assert_eq!(options.sheet_layout(), SheetTextLayout::Automatic);
/// let sparse = options.with_sheet_layout(SheetTextLayout::Sparse);
/// assert_eq!(sparse.sheet_layout(), SheetTextLayout::Sparse);
///
/// let mut line = String::new();
/// litchi_core::text_output::push_sparse_cell_reference(&mut line, "Q1 '24", 7, 3);
/// assert_eq!(line, "'Q1 ''24'!C7\t");
/// ```
///
/// The layout applies to the worksheet text of XLS, XLSX and XLSB
/// workbooks (their `File::text` and `File::text_to`), and to the streamed
/// text of every workbook view other than Numbers. The `File::text` of an
/// ODS spreadsheet stays dense, bounded by the output bytes, and Numbers
/// tables are written by their own table text, which no layout changes.
#[derive(Clone, Copy, Debug, Default, PartialEq, Eq, Hash)]
#[non_exhaustive]
pub enum SheetTextLayout {
    /// [`Self::Dense`] when the dense layout of the whole workbook, the sum
    /// of every worksheet's used-range rectangle, fits
    /// [`TextOutputOptions::max_cells`] (and, where a format charges it,
    /// [`TextOutputOptions::max_output_bytes`]); [`Self::Sparse`] for the
    /// whole workbook otherwise. Every workbook the dense layout can write
    /// is written exactly as [`Self::Dense`] writes it.
    ///
    /// A streaming writer holds the stored cells of the worksheets it has
    /// read until it knows which layout applies; they are at most
    /// `max_cells` cells, because the stored cells of a worksheet lie inside
    /// its used range, and the writer of a source-backed XLS workbook also
    /// charges the held cells' text to `max_output_bytes`, which every
    /// layout writes in full.
    #[default]
    Automatic,
    /// Every worksheet, in workbook order, from `A1` to the last cell of its
    /// used range: one line per row and a tab between cells, empty cells
    /// written as nothing. The used ranges of all worksheets together are
    /// charged against [`TextOutputOptions::max_cells`] before a worksheet
    /// is written; a workbook past it fails with
    /// [`TextOutputLimitKind::Cells`].
    Dense,
    /// Every worksheet, in workbook order, writes one line for each cell
    /// whose text is not empty, in row-major order, and nothing for empty
    /// cells, empty rows or a worksheet without text. A line is the cell's
    /// sheet-qualified `A1` reference, a tab, and the cell's text as the
    /// dense layout writes it, escaped: the reference is the worksheet name
    /// in single quotes, with each quote of the name doubled, then `!`, the
    /// column letters and the one-based row number, as
    /// [`push_sparse_cell_reference`] writes it; [`push_sparse_cell_text`]
    /// writes the text. `Sheet1` cell `C7` holding `42` is the line
    /// `'Sheet1'!C7<TAB>42`.
    ///
    /// In the sheet name and the cell text a backslash is written `\\`, a
    /// tab `\t`, a line feed `\n` and a carriage return `\r`; every other
    /// character is written as itself. A line therefore holds exactly one
    /// tab, after the reference, and every record is exactly one line, so
    /// the position of every cell's text is unambiguous. The dense layout
    /// escapes nothing. The stored cells of all worksheets together, empty
    /// or not, are charged against [`TextOutputOptions::max_cells`], one by
    /// one as they are read.
    Sparse,
}

impl SheetTextLayout {
    /// Whether a workbook whose dense layout takes `dense_cells` cells is
    /// written sparse under a cell budget of `budget`.
    #[must_use]
    pub const fn is_sparse(self, dense_cells: u64, budget: u64) -> bool {
        match self {
            Self::Dense => false,
            Self::Sparse => true,
            Self::Automatic => dense_cells > budget,
        }
    }
}

/// Append the sparse-layout prefix of a cell: its sheet-qualified `A1`
/// reference and a tab, for the one-based `row` and `column` of worksheet
/// `sheet`, with the name escaped as [`SheetTextLayout::Sparse`] defines.
pub fn push_sparse_cell_reference(out: &mut String, sheet: &str, row: u32, column: u32) {
    out.push('\'');
    for character in sheet.chars() {
        if character == '\'' {
            out.push('\'');
        }
        push_sparse_escaped(out, character);
    }
    out.push_str("'!");
    out.push_str(a1_bytes(row, column.max(1), false, false, &mut [0; 19]));
    out.push('\t');
}

/// Render a one-based spreadsheet coordinate with optional dollar signs.
/// Callers are responsible for checking their format's grid limits.
///
/// This is shared by the binary and XML writers.
#[doc(hidden)]
#[must_use]
pub fn format_cell_reference(
    row: u32,
    column: u32,
    row_absolute: bool,
    column_absolute: bool,
) -> String {
    a1_bytes(row, column, row_absolute, column_absolute, &mut [0; 19]).to_owned()
}

// A u32 takes at most seven bijective base-26 letters or ten decimal
// digits. Write backwards so there is no column reversal or temporary
// allocation for either coordinate.
#[inline]
fn a1_bytes(
    mut row: u32,
    mut column: u32,
    row_absolute: bool,
    column_absolute: bool,
    bytes: &mut [u8; 19],
) -> &str {
    let mut start = bytes.len();
    loop {
        start -= 1;
        bytes[start] = b'0' + (row % 10) as u8;
        row /= 10;
        if row == 0 {
            break;
        }
    }
    if row_absolute {
        start -= 1;
        bytes[start] = b'$';
    }
    while column != 0 {
        column -= 1;
        start -= 1;
        bytes[start] = b'A' + (column % 26) as u8;
        column /= 26;
    }
    if column_absolute {
        start -= 1;
        bytes[start] = b'$';
    }
    std::str::from_utf8(&bytes[start..])
        .expect("cell label consists only of ASCII letters, digits and dollar signs")
}

/// Append a cell's text in the sparse layout: a backslash, tab, line feed
/// or carriage return escaped as `\\`, `\t`, `\n` or `\r`, every other
/// character as itself. See [`SheetTextLayout::Sparse`].
///
/// ```
/// let mut line = String::new();
/// litchi_core::text_output::push_sparse_cell_text(&mut line, "a\tb\nc\\d");
/// assert_eq!(line, "a\\tb\\nc\\\\d");
/// ```
pub fn push_sparse_cell_text(out: &mut String, text: &str) {
    for character in text.chars() {
        push_sparse_escaped(out, character);
    }
}

fn push_sparse_escaped(out: &mut String, character: char) {
    match character {
        '\\' => out.push_str("\\\\"),
        '\t' => out.push_str("\\t"),
        '\n' => out.push_str("\\n"),
        '\r' => out.push_str("\\r"),
        other => out.push(other),
    }
}

/// Separator used before each object after the first emitted object.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
#[non_exhaustive]
pub enum TextObjectKind {
    /// A Word-processing paragraph or equivalent text block.
    Paragraph,
    /// A presentation slide.
    Slide,
}

/// Explicit policy for bounded semantic plain-text conversion.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub struct TextOutputOptions<'a> {
    paragraph_separator: &'a str,
    slide_separator: &'a str,
    max_output_bytes: u64,
    max_objects: u64,
    max_cells: u64,
    include_empty_objects: bool,
    sheet_layout: SheetTextLayout,
}

impl<'a> TextOutputOptions<'a> {
    /// Construct a policy with caller-selected separators and resource ceilings.
    #[must_use]
    pub const fn new(
        paragraph_separator: &'a str,
        slide_separator: &'a str,
        max_output_bytes: u64,
        max_objects: u64,
    ) -> Self {
        Self {
            paragraph_separator,
            slide_separator,
            max_output_bytes,
            max_objects,
            max_cells: DEFAULT_MAX_TEXT_OUTPUT_CELLS,
            include_empty_objects: true,
            sheet_layout: SheetTextLayout::Automatic,
        }
    }

    /// Include or omit empty semantic objects.
    #[must_use]
    pub const fn with_empty_objects(mut self, include: bool) -> Self {
        self.include_empty_objects = include;
        self
    }

    /// Separator between emitted paragraphs.
    #[must_use]
    pub const fn paragraph_separator(self) -> &'a str {
        self.paragraph_separator
    }

    /// Return a policy with a different paragraph separator.
    #[must_use]
    pub const fn with_paragraph_separator(mut self, separator: &'a str) -> Self {
        self.paragraph_separator = separator;
        self
    }

    /// Separator between emitted slides.
    #[must_use]
    pub const fn slide_separator(self) -> &'a str {
        self.slide_separator
    }

    /// Return a policy with a different slide separator.
    #[must_use]
    pub const fn with_slide_separator(mut self, separator: &'a str) -> Self {
        self.slide_separator = separator;
        self
    }

    /// Maximum number of bytes that may be written.
    #[must_use]
    pub const fn max_output_bytes(self) -> u64 {
        self.max_output_bytes
    }

    /// Maximum number of semantic objects that may be completed.
    #[must_use]
    pub const fn max_objects(self) -> u64 {
        self.max_objects
    }

    /// Return a policy with a different worksheet layout.
    #[must_use]
    pub const fn with_sheet_layout(mut self, layout: SheetTextLayout) -> Self {
        self.sheet_layout = layout;
        self
    }

    /// How worksheet cells are laid out; [`SheetTextLayout::Automatic`] by
    /// default.
    #[must_use]
    pub const fn sheet_layout(self) -> SheetTextLayout {
        self.sheet_layout
    }

    /// Set the maximum number of worksheet cells a dense text projection may visit.
    #[must_use]
    pub const fn with_max_cells(mut self, max_cells: u64) -> Self {
        self.max_cells = max_cells;
        self
    }

    /// Maximum number of worksheet cells a dense text projection may visit.
    #[must_use]
    pub const fn max_cells(self) -> u64 {
        self.max_cells
    }

    /// Whether empty semantic objects are emitted and counted.
    #[must_use]
    pub const fn include_empty_objects(self) -> bool {
        self.include_empty_objects
    }

    fn separator(self, kind: TextObjectKind) -> &'a str {
        match kind {
            TextObjectKind::Paragraph => self.paragraph_separator,
            TextObjectKind::Slide => self.slide_separator,
        }
    }
}

impl Default for TextOutputOptions<'static> {
    fn default() -> Self {
        Self::new(
            "\n",
            "\n\n",
            DEFAULT_MAX_TEXT_OUTPUT_BYTES,
            DEFAULT_MAX_TEXT_OUTPUT_OBJECTS,
        )
    }
}

/// Exact progress made in a caller-owned sequential sink.
#[derive(Clone, Copy, Debug, Default, PartialEq, Eq)]
pub struct TextOutputReport {
    bytes_written: u64,
    objects_written: u64,
}

impl TextOutputReport {
    /// Number of bytes accepted by the sink.
    #[must_use]
    pub const fn bytes_written(self) -> u64 {
        self.bytes_written
    }

    /// Number of complete semantic objects written.
    #[must_use]
    pub const fn objects_written(self) -> u64 {
        self.objects_written
    }
}

/// Resource whose caller-selected conversion ceiling was exceeded.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
#[non_exhaustive]
pub enum TextOutputLimitKind {
    /// UTF-8 output bytes, including separators.
    OutputBytes,
    /// Complete semantic objects.
    Objects,
    /// Worksheet cells visited while projecting a dense rectangular range.
    Cells,
}

/// One rejected output-resource observation.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub struct TextOutputLimit {
    kind: TextOutputLimitKind,
    observed: u64,
    limit: u64,
}

impl TextOutputLimit {
    /// Construct a typed text-output limit observation.
    #[must_use]
    pub const fn new(kind: TextOutputLimitKind, observed: u64, limit: u64) -> Self {
        Self {
            kind,
            observed,
            limit,
        }
    }

    /// Resource that exceeded its ceiling.
    #[must_use]
    pub const fn kind(self) -> TextOutputLimitKind {
        self.kind
    }

    /// Value required by the rejected operation.
    #[must_use]
    pub const fn observed(self) -> u64 {
        self.observed
    }

    /// Caller-selected ceiling.
    #[must_use]
    pub const fn limit(self) -> u64 {
        self.limit
    }
}

/// Failure from semantic conversion, retaining truthful partial-output progress.
#[derive(Debug)]
#[non_exhaustive]
pub enum TextOutputError<E> {
    /// The format owner rejected or could not decode semantic content.
    Document {
        /// Format-specific source error.
        source: E,
        /// Progress before the source error was observed.
        progress: TextOutputReport,
    },
    /// A caller-selected resource ceiling was exceeded.
    Limit {
        /// Rejected resource observation.
        limit: TextOutputLimit,
        /// Progress before the limit was observed.
        progress: TextOutputReport,
    },
    /// The caller-owned sink failed after accepting the reported bytes.
    Sink {
        /// Sink error.
        source: io::Error,
        /// Exact progress before the failed write.
        progress: TextOutputReport,
    },
    /// A public replay factory returned a different fragment extent during
    /// emission than during preflight.
    ///
    /// This diagnostic is available only when emission begins. A conversion
    /// refused by an empty-object or resource-limit preflight never requests a
    /// second iterator and therefore cannot compare replays.
    NonDeterministicFragments {
        /// Number of fragments observed during preflight.
        preflight_fragments: u64,
        /// Number of fragments observed during emission.
        emitted_fragments: u64,
        /// Joined payload bytes observed during preflight.
        preflight_bytes: u64,
        /// Joined payload bytes observed during emission.
        emitted_bytes: u64,
        /// Exact output accepted before the mismatch was detected.
        progress: TextOutputReport,
    },
}

impl<E> TextOutputError<E> {
    /// Progress completed before the failure.
    #[must_use]
    pub const fn progress(&self) -> TextOutputReport {
        match self {
            Self::Document { progress, .. }
            | Self::Limit { progress, .. }
            | Self::Sink { progress, .. }
            | Self::NonDeterministicFragments { progress, .. } => *progress,
        }
    }

    /// Rejected resource observation, when this is a limit error.
    #[must_use]
    pub const fn limit(&self) -> Option<TextOutputLimit> {
        match self {
            Self::Limit { limit, .. } => Some(*limit),
            Self::Document { .. } | Self::Sink { .. } | Self::NonDeterministicFragments { .. } => {
                None
            },
        }
    }
}

impl<E: fmt::Display> fmt::Display for TextOutputError<E> {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        match self {
            Self::Document { source, progress } => write!(
                formatter,
                "semantic text conversion failed after {} bytes and {} objects: {source}",
                progress.bytes_written, progress.objects_written
            ),
            Self::Limit { limit, progress } => write!(
                formatter,
                "semantic text {:?} limit exceeded (observed {}, limit {}) after {} bytes and {} objects",
                limit.kind,
                limit.observed,
                limit.limit,
                progress.bytes_written,
                progress.objects_written
            ),
            Self::Sink { source, progress } => write!(
                formatter,
                "semantic text sink failed after {} bytes and {} objects: {source}",
                progress.bytes_written, progress.objects_written
            ),
            Self::NonDeterministicFragments {
                preflight_fragments,
                emitted_fragments,
                preflight_bytes,
                emitted_bytes,
                progress,
            } => write!(
                formatter,
                "semantic text fragment replay changed from {preflight_fragments} fragments/{preflight_bytes} bytes to {emitted_fragments} fragments/{emitted_bytes} bytes after {} bytes and {} objects",
                progress.bytes_written, progress.objects_written
            ),
        }
    }
}

impl<E: StdError + 'static> StdError for TextOutputError<E> {
    fn source(&self) -> Option<&(dyn StdError + 'static)> {
        match self {
            Self::Document { source, .. } => Some(source),
            Self::Sink { source, .. } => Some(source),
            Self::Limit { .. } | Self::NonDeterministicFragments { .. } => None,
        }
    }
}

/// Shared bounded writer used by format-owned semantic traversals.
///
/// This is public so concrete format crates can share one limit and partial-
/// output contract. Ordinary callers normally use a format's `write_text_to`
/// method instead.
pub struct SequentialTextWriter<'a, 'output, W: Write + ?Sized> {
    output: &'output mut W,
    options: TextOutputOptions<'a>,
    progress: TextOutputReport,
}

impl<'a, 'output, W: Write + ?Sized> SequentialTextWriter<'a, 'output, W> {
    /// Start writing to a caller-owned sequential sink.
    #[must_use]
    pub const fn new(output: &'output mut W, options: TextOutputOptions<'a>) -> Self {
        Self {
            output,
            options,
            progress: TextOutputReport {
                bytes_written: 0,
                objects_written: 0,
            },
        }
    }

    /// Current exact progress.
    #[must_use]
    pub const fn progress(&self) -> TextOutputReport {
        self.progress
    }

    fn start_object<E>(&mut self, kind: TextObjectKind) -> Result<(), TextOutputError<E>> {
        let observed = self
            .progress
            .objects_written
            .checked_add(1)
            .ok_or_else(|| {
                self.limit_error(
                    TextOutputLimitKind::Objects,
                    u64::MAX,
                    self.options.max_objects,
                )
            })?;
        if observed > self.options.max_objects {
            return Err(self.limit_error(
                TextOutputLimitKind::Objects,
                observed,
                self.options.max_objects,
            ));
        }
        if self.progress.objects_written != 0 {
            self.write_bytes(self.options.separator(kind).as_bytes())?;
        }
        Ok(())
    }

    /// Write one already-borrowed object without an intermediate allocation.
    ///
    /// Empty objects are skipped when requested by the policy.
    ///
    /// # Errors
    /// Returns a typed limit or exact partial sink failure.
    pub fn write_object<E>(
        &mut self,
        kind: TextObjectKind,
        value: &str,
    ) -> Result<(), TextOutputError<E>> {
        if value.is_empty() && !self.options.include_empty_objects {
            return Ok(());
        }
        let separator_bytes = if self.progress.objects_written == 0 {
            0
        } else {
            self.options.separator(kind).len()
        };
        let required = separator_bytes
            .checked_add(value.len())
            .and_then(|value| u64::try_from(value).ok())
            .and_then(|value| self.progress.bytes_written.checked_add(value))
            .unwrap_or(u64::MAX);
        if required > self.options.max_output_bytes {
            return Err(self.limit_error(
                TextOutputLimitKind::OutputBytes,
                required,
                self.options.max_output_bytes,
            ));
        }
        self.start_object(kind)?;
        self.write_bytes(value.as_bytes())?;
        self.progress.objects_written = self.progress.objects_written.saturating_add(1);
        Ok(())
    }

    /// Write one object from replayable borrowed fragments without flattening it.
    ///
    /// `fragments` is called once for resource preflight and a second time only
    /// if emission begins. Every call must construct a fresh iterator over the
    /// same immutable fragment sequence. Deterministic replay is a caller
    /// precondition: the factory must not inspect or mutate advancing external
    /// state. When emission occurs, fragment count and joined byte extent are
    /// compared afterward; that parity check detects extent divergence but is
    /// not a substitute for the deterministic-replay precondition.
    /// `fragment_separator` is written between fragments and contributes to both
    /// emptiness and byte limits. Therefore `[]` and `[""]` are empty, while
    /// `["", ""]` joined by `"-"` emits `"-"` and is not empty.
    ///
    /// # Errors
    /// Returns a typed resource-limit or exact partial sink failure. If
    /// emission occurs and the two iterator extents differ, returns
    /// [`TextOutputError::NonDeterministicFragments`] with exact partial-output
    /// progress.
    pub fn write_joined_object<'fragment, E, I, F>(
        &mut self,
        kind: TextObjectKind,
        mut fragments: F,
        fragment_separator: &str,
    ) -> Result<(), TextOutputError<E>>
    where
        I: Iterator<Item = &'fragment str>,
        F: FnMut() -> I,
    {
        let mut fragment_count = 0usize;
        let mut value_bytes = 0usize;
        for fragment in fragments() {
            if fragment_count != 0 {
                value_bytes = value_bytes
                    .checked_add(fragment_separator.len())
                    .unwrap_or(usize::MAX);
            }
            value_bytes = value_bytes
                .checked_add(fragment.len())
                .unwrap_or(usize::MAX);
            fragment_count = fragment_count.saturating_add(1);
        }
        if value_bytes == 0 && !self.options.include_empty_objects {
            return Ok(());
        }

        let object_separator_bytes = if self.progress.objects_written == 0 {
            0
        } else {
            self.options.separator(kind).len()
        };
        let required = object_separator_bytes
            .checked_add(value_bytes)
            .and_then(|value| u64::try_from(value).ok())
            .and_then(|value| self.progress.bytes_written.checked_add(value))
            .unwrap_or(u64::MAX);
        if required > self.options.max_output_bytes {
            return Err(self.limit_error(
                TextOutputLimitKind::OutputBytes,
                required,
                self.options.max_output_bytes,
            ));
        }

        self.start_object(kind)?;
        let mut emitted_fragments = 0usize;
        let mut emitted_bytes = 0usize;
        for fragment in fragments() {
            if emitted_fragments != 0 {
                emitted_bytes = emitted_bytes
                    .checked_add(fragment_separator.len())
                    .unwrap_or(usize::MAX);
                self.write_bytes(fragment_separator.as_bytes())?;
            }
            emitted_bytes = emitted_bytes
                .checked_add(fragment.len())
                .unwrap_or(usize::MAX);
            emitted_fragments = emitted_fragments.saturating_add(1);
            self.write_bytes(fragment.as_bytes())?;
        }
        if emitted_fragments != fragment_count || emitted_bytes != value_bytes {
            return Err(TextOutputError::NonDeterministicFragments {
                preflight_fragments: u64::try_from(fragment_count).unwrap_or(u64::MAX),
                emitted_fragments: u64::try_from(emitted_fragments).unwrap_or(u64::MAX),
                preflight_bytes: u64::try_from(value_bytes).unwrap_or(u64::MAX),
                emitted_bytes: u64::try_from(emitted_bytes).unwrap_or(u64::MAX),
                progress: self.progress,
            });
        }
        self.progress.objects_written = self.progress.objects_written.saturating_add(1);
        Ok(())
    }

    /// Wrap a format-specific semantic failure with current output progress.
    pub fn document_error<E>(&self, source: E) -> TextOutputError<E> {
        TextOutputError::Document {
            source,
            progress: self.progress,
        }
    }

    /// Check a caller-owned worksheet-cell work counter before traversing
    /// another cell. Format adapters use this to keep a workbook-wide budget
    /// when their native row iterators do not expose the XLS-specific sink.
    pub fn check_cells<E>(&self, observed: u64, limit: u64) -> Result<(), TextOutputError<E>> {
        if observed > limit {
            return Err(self.limit_error(TextOutputLimitKind::Cells, observed, limit));
        }
        Ok(())
    }

    /// Finish the stream with the legacy terminal newline when an object was
    /// emitted. The newline participates in the byte limit and sink progress.
    pub fn write_terminal_newline<E>(&mut self) -> Result<(), TextOutputError<E>> {
        if self.progress.objects_written == 0 {
            return Ok(());
        }
        let required = self
            .progress
            .bytes_written
            .checked_add(1)
            .unwrap_or(u64::MAX);
        if required > self.options.max_output_bytes {
            return Err(self.limit_error(
                TextOutputLimitKind::OutputBytes,
                required,
                self.options.max_output_bytes,
            ));
        }
        self.write_bytes(b"\n")
    }

    /// Finish the conversion and return exact progress.
    #[must_use]
    pub const fn finish(self) -> TextOutputReport {
        self.progress
    }

    fn limit_error<E>(
        &self,
        kind: TextOutputLimitKind,
        observed: u64,
        limit: u64,
    ) -> TextOutputError<E> {
        TextOutputError::Limit {
            limit: TextOutputLimit {
                kind,
                observed,
                limit,
            },
            progress: self.progress,
        }
    }

    fn write_bytes<E>(&mut self, mut bytes: &[u8]) -> Result<(), TextOutputError<E>> {
        let fragment_bytes = u64::try_from(bytes.len()).unwrap_or(u64::MAX);
        let observed = self
            .progress
            .bytes_written
            .checked_add(fragment_bytes)
            .unwrap_or(u64::MAX);
        if observed > self.options.max_output_bytes {
            return Err(self.limit_error(
                TextOutputLimitKind::OutputBytes,
                observed,
                self.options.max_output_bytes,
            ));
        }

        while !bytes.is_empty() {
            match self.output.write(bytes) {
                Ok(0) => {
                    return Err(TextOutputError::Sink {
                        source: io::Error::new(
                            io::ErrorKind::WriteZero,
                            "failed to write semantic text fragment",
                        ),
                        progress: self.progress,
                    });
                },
                Ok(written) if written <= bytes.len() => {
                    self.progress.bytes_written =
                        self.progress.bytes_written.saturating_add(written as u64);
                    bytes = &bytes[written..];
                },
                Ok(_) => {
                    return Err(TextOutputError::Sink {
                        source: io::Error::new(
                            io::ErrorKind::InvalidData,
                            "sink reported writing beyond the supplied semantic text fragment",
                        ),
                        progress: self.progress,
                    });
                },
                Err(error) if error.kind() == io::ErrorKind::Interrupted => {},
                Err(source) => {
                    return Err(TextOutputError::Sink {
                        source,
                        progress: self.progress,
                    });
                },
            }
        }
        Ok(())
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn sparse_references_quote_the_sheet_and_name_the_column() {
        let reference = |sheet: &str, row: u32, column: u32| {
            let mut out = String::new();
            push_sparse_cell_reference(&mut out, sheet, row, column);
            out
        };
        assert_eq!(reference("Sheet1", 1, 1), "'Sheet1'!A1\t");
        assert_eq!(reference("a'b", 65_536, 26), "'a''b'!Z65536\t");
        assert_eq!(reference("", 2, 27), "''!AA2\t");
        assert_eq!(reference("S", 3, 256), "'S'!IV3\t");
        assert_eq!(reference("S", 1_048_576, 16_384), "'S'!XFD1048576\t");
        assert_eq!(reference("a\tb\nc\\", 1, 1), "'a\\tb\\nc\\\\'!A1\t");
    }

    #[test]
    fn sparse_text_escapes_the_line_structure() {
        let mut out = String::new();
        push_sparse_cell_text(&mut out, "x\r\ny\tz\\");
        assert_eq!(out, "x\\r\\ny\\tz\\\\");
        let mut plain = String::new();
        push_sparse_cell_text(&mut plain, "plain 'text'");
        assert_eq!(plain, "plain 'text'");
    }

    #[test]
    fn automatic_layout_is_dense_within_the_budget() {
        assert_eq!(
            TextOutputOptions::default().sheet_layout(),
            SheetTextLayout::Automatic
        );
        assert!(!SheetTextLayout::Automatic.is_sparse(4, 4));
        assert!(SheetTextLayout::Automatic.is_sparse(5, 4));
        assert!(!SheetTextLayout::Dense.is_sparse(5, 4));
        assert!(SheetTextLayout::Sparse.is_sparse(0, 4));
    }

    #[derive(Default)]
    struct FailAfter {
        accepted: Vec<u8>,
        limit: usize,
    }

    #[derive(Default)]
    struct InterruptedOnce {
        output: Vec<u8>,
        interrupted: bool,
    }

    impl Write for InterruptedOnce {
        fn write(&mut self, bytes: &[u8]) -> io::Result<usize> {
            if !self.interrupted {
                self.interrupted = true;
                return Err(io::Error::new(io::ErrorKind::Interrupted, "retry"));
            }
            self.output.extend_from_slice(bytes);
            Ok(bytes.len())
        }

        fn flush(&mut self) -> io::Result<()> {
            Ok(())
        }
    }

    struct WriteZero;

    impl Write for WriteZero {
        fn write(&mut self, _bytes: &[u8]) -> io::Result<usize> {
            Ok(0)
        }

        fn flush(&mut self) -> io::Result<()> {
            Ok(())
        }
    }

    impl Write for FailAfter {
        fn write(&mut self, bytes: &[u8]) -> io::Result<usize> {
            if self.accepted.len() == self.limit {
                return Err(io::Error::other("injected failure"));
            }
            let remaining = self.limit.saturating_sub(self.accepted.len());
            let accepted = remaining.min(bytes.len());
            self.accepted.extend_from_slice(&bytes[..accepted]);
            Ok(accepted)
        }

        fn flush(&mut self) -> io::Result<()> {
            Ok(())
        }
    }

    #[test]
    fn writes_deterministic_separators_and_counts_complete_objects() {
        let options = TextOutputOptions::new("|", "::", 64, 4);
        let mut output = Vec::new();
        let mut writer = SequentialTextWriter::new(&mut output, options);
        writer
            .write_object::<io::Error>(TextObjectKind::Paragraph, "alpha")
            .unwrap();
        writer
            .write_object::<io::Error>(TextObjectKind::Paragraph, "β")
            .unwrap();
        let report = writer.finish();
        assert_eq!(output, "alpha|β".as_bytes());
        assert_eq!(report.bytes_written(), 8);
        assert_eq!(report.objects_written(), 2);
    }

    #[test]
    fn limits_refuse_the_next_complete_object_before_output() {
        let options = TextOutputOptions::new("|", "::", 64, 1);
        let mut output = Vec::new();
        let mut writer = SequentialTextWriter::new(&mut output, options);
        writer
            .write_object::<io::Error>(TextObjectKind::Paragraph, "first")
            .unwrap();
        let error = writer
            .write_object::<io::Error>(TextObjectKind::Paragraph, "second")
            .unwrap_err();
        assert_eq!(output, b"first");
        assert_eq!(error.progress().bytes_written(), 5);
        assert_eq!(error.progress().objects_written(), 1);
        assert_eq!(error.limit().unwrap().kind(), TextOutputLimitKind::Objects);
    }

    #[test]
    fn reports_exact_multibyte_partial_sink_progress() {
        let options = TextOutputOptions::new("|", "::", 64, 4);
        let mut output = FailAfter {
            accepted: Vec::new(),
            limit: 4,
        };
        let mut writer = SequentialTextWriter::new(&mut output, options);
        let error = writer
            .write_object::<io::Error>(TextObjectKind::Paragraph, "é文")
            .unwrap_err();
        assert_eq!(output.accepted, "é文".as_bytes()[..4]);
        assert_eq!(error.progress().bytes_written(), 4);
        assert_eq!(error.progress().objects_written(), 0);
        assert!(matches!(error, TextOutputError::Sink { .. }));
    }

    #[test]
    fn joined_objects_preflight_multibyte_output_and_empty_policy() {
        let options = TextOutputOptions::new("|", "::", 64, 4).with_empty_objects(false);
        let mut output = Vec::new();
        let mut writer = SequentialTextWriter::new(&mut output, options);
        writer
            .write_joined_object::<io::Error, _, _>(
                TextObjectKind::Slide,
                || ["é", "文"].into_iter(),
                "-",
            )
            .unwrap();
        writer
            .write_joined_object::<io::Error, _, _>(TextObjectKind::Slide, std::iter::empty, "-")
            .unwrap();
        writer
            .write_joined_object::<io::Error, _, _>(TextObjectKind::Slide, || [""].into_iter(), "-")
            .unwrap();
        writer
            .write_joined_object::<io::Error, _, _>(
                TextObjectKind::Slide,
                || ["", ""].into_iter(),
                "-",
            )
            .unwrap();
        let report = writer.finish();
        assert_eq!(output, "é-文::-".as_bytes());
        assert_eq!(report.bytes_written(), 9);
        assert_eq!(report.objects_written(), 2);
    }

    #[test]
    fn joined_byte_limit_refuses_before_any_output() {
        let options = TextOutputOptions::new("|", "::", 5, 4);
        let mut output = Vec::new();
        let mut writer = SequentialTextWriter::new(&mut output, options);
        let error = writer
            .write_joined_object::<io::Error, _, _>(
                TextObjectKind::Paragraph,
                || ["é", "文"].into_iter(),
                "-",
            )
            .unwrap_err();
        assert!(output.is_empty());
        assert_eq!(error.progress(), TextOutputReport::default());
        let limit = error.limit().unwrap();
        assert_eq!(limit.kind(), TextOutputLimitKind::OutputBytes);
        assert_eq!(limit.observed(), 6);
    }

    #[test]
    fn interrupted_writes_retry_and_write_zero_is_truthful() {
        let options = TextOutputOptions::new("|", "::", 64, 4);
        let mut interrupted = InterruptedOnce::default();
        let mut writer = SequentialTextWriter::new(&mut interrupted, options);
        let report = writer
            .write_object::<io::Error>(TextObjectKind::Paragraph, "retry")
            .map(|()| writer.finish())
            .unwrap();
        assert_eq!(interrupted.output, b"retry");
        assert_eq!(report.bytes_written(), 5);

        let mut zero = WriteZero;
        let mut writer = SequentialTextWriter::new(&mut zero, options);
        let error = writer
            .write_object::<io::Error>(TextObjectKind::Paragraph, "zero")
            .unwrap_err();
        assert_eq!(error.progress(), TextOutputReport::default());
        assert!(matches!(
            error,
            TextOutputError::Sink { source, .. }
                if source.kind() == io::ErrorKind::WriteZero
        ));
    }

    #[test]
    fn detects_a_nondeterministic_replay_factory() {
        let options = TextOutputOptions::new("|", "::", 64, 4);
        let first = ["a"];
        let second = ["b", "c"];
        let mut calls = 0usize;
        let mut output = Vec::new();
        let mut writer = SequentialTextWriter::new(&mut output, options);
        let error = writer
            .write_joined_object::<io::Error, _, _>(
                TextObjectKind::Paragraph,
                || {
                    calls += 1;
                    if calls == 1 {
                        first.as_slice().iter().copied()
                    } else {
                        second.as_slice().iter().copied()
                    }
                },
                "-",
            )
            .unwrap_err();
        assert_eq!(output, b"b-c");
        assert_eq!(error.progress().bytes_written(), 3);
        assert_eq!(error.progress().objects_written(), 0);
        assert!(matches!(
            error,
            TextOutputError::NonDeterministicFragments {
                preflight_fragments: 1,
                emitted_fragments: 2,
                preflight_bytes: 1,
                emitted_bytes: 3,
                ..
            }
        ));
    }
}

#[cfg(test)]
mod reference_tests {
    use super::*;

    #[test]
    fn decimal_rows_and_bijective_columns_match_formatted_labels() {
        let mut sample = 0x9ad3_1f75_u32;
        for column in [
            0,
            1,
            25,
            26,
            27,
            52,
            702,
            703,
            16_384,
            12_356_630,
            321_272_407,
            u32::MAX,
        ]
        .into_iter()
        .chain((0..4096).map(|_| {
            sample = sample.wrapping_mul(1664525).wrapping_add(1013904223);
            sample
        })) {
            let mut col = column;
            let mut label = String::new();
            while col > 0 {
                col -= 1;
                label.insert(0, char::from(b'A' + (col % 26) as u8));
                col /= 26;
            }
            for (row, row_abs, col_abs) in [
                (1, false, false),
                (10, true, false),
                (column.rotate_left(13), false, true),
                (u32::MAX, true, true),
            ] {
                let expected = format!(
                    "{}{}{}{}",
                    if col_abs { "$" } else { "" },
                    label,
                    if row_abs { "$" } else { "" },
                    row
                );
                assert_eq!(
                    format_cell_reference(row, column, row_abs, col_abs),
                    expected
                );
            }
        }
        let mut text = String::from("before");
        push_sparse_cell_reference(&mut text, "a'b", 0, 0);
        assert_eq!(text, "before'a''b'!A0\t");
    }
}
