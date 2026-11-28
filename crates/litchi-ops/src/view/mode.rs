//! View modes and their options.
//!
//! File rendering methods take a [`Mode`] and, through their `_with`
//! forms, bounded [`Options`].

use std::borrow::Cow;

use litchi_core::selector::{CellRange, column_number};

use crate::error::{Code, Error, Result};

/// A view mode, named as OfficeCLI names it (`CommandBuilder.View.cs`).
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
#[non_exhaustive]
pub enum Mode {
    /// The document's text (`text`, `t`).
    Text,
    /// Text with per-element annotations (`annotated`, `a`).
    Annotated,
    /// The structure (`outline`, `o`).
    Outline,
    /// Counts (`stats`, `s`).
    Stats,
    /// Validation findings (`issues`, `i`): the report of
    /// [`File::validate`](crate::File::validate), for every format with a
    /// structural validator; refused with `unsupported_capability` for
    /// iWork.
    Issues,
    /// Form fields (`forms`, `f`): refused with `unsupported_capability`;
    /// no adapter projects form fields into a view.
    Forms,
    /// HTML (`html`, `h`): `unsupported_capability`.
    Html,
    /// SVG (`svg`, `g`): `unsupported_capability`.
    Svg,
    /// A screenshot (`screenshot`, `p`): `unsupported_capability`.
    Screenshot,
    /// PDF (`pdf`): `unsupported_capability`.
    Pdf,
}

impl Mode {
    /// Every rendering mode, including modes with an explicit capability gap.
    pub const ALL: &'static [Self] = &[
        Self::Text,
        Self::Annotated,
        Self::Outline,
        Self::Stats,
        Self::Issues,
        Self::Forms,
        Self::Html,
        Self::Svg,
        Self::Screenshot,
        Self::Pdf,
    ];

    /// The mode named `text`, by OfficeCLI's name or one-letter alias,
    /// ASCII case-insensitively.
    pub fn parse(text: &str) -> Option<Self> {
        const NAMES: [(&str, &str, Mode); 10] = [
            ("text", "t", Mode::Text),
            ("annotated", "a", Mode::Annotated),
            ("outline", "o", Mode::Outline),
            ("stats", "s", Mode::Stats),
            ("issues", "i", Mode::Issues),
            ("forms", "f", Mode::Forms),
            ("html", "h", Mode::Html),
            ("svg", "g", Mode::Svg),
            ("screenshot", "p", Mode::Screenshot),
            ("pdf", "pdf", Mode::Pdf),
        ];
        NAMES
            .iter()
            .find(|(name, alias, _)| {
                text.eq_ignore_ascii_case(name) || text.eq_ignore_ascii_case(alias)
            })
            .map(|(_, _, mode)| *mode)
    }

    /// OfficeCLI's name of the mode.
    pub const fn name(self) -> &'static str {
        match self {
            Self::Text => "text",
            Self::Annotated => "annotated",
            Self::Outline => "outline",
            Self::Stats => "stats",
            Self::Issues => "issues",
            Self::Forms => "forms",
            Self::Html => "html",
            Self::Svg => "svg",
            Self::Screenshot => "screenshot",
            Self::Pdf => "pdf",
        }
    }

    /// The `unsupported_capability` error of a mode the format does not
    /// render.
    #[cfg(any(
        feature = "docx",
        feature = "xlsx",
        feature = "xlsb",
        feature = "xls",
        feature = "pptx",
        feature = "ppt",
        feature = "ods",
        feature = "odp",
        iwork_adapter,
        test
    ))]
    pub(crate) fn unsupported(self) -> Error {
        let reason = match self {
            Self::Issues => "needs a structural validator this format does not have",
            Self::Forms => "needs a form-field projection no adapter provides",
            Self::Html | Self::Svg | Self::Screenshot | Self::Pdf => {
                "rendering is outside the unified layer"
            },
            _ => "is not supported for this format",
        };
        Error::new(
            Code::UnsupportedCapability,
            format!("the `{}` view {reason}", self.name()),
        )
        .with_suggestion("use the text, annotated, outline or stats view")
    }
}

/// The bounds of a rendered view: which lines it shows, how many, and for
/// a workbook which columns or which rectangle of one sheet (OfficeCLI's
/// `--start`, `--end`, `--max-lines`, `--cols` and `--range`).
///
/// [`Options::default`] shows everything. Build bounded options with
/// [`Options::builder`], which validates them; [`File::view_with`],
/// [`File::view_json_with`] and [`File::view_to_with`] take them.
///
/// The text and annotated views take them. Lines count as each format's
/// view counts them: paragraphs and blocks for documents, slides for
/// presentations, and row records per sheet for workbooks, in the text and
/// the annotated view alike (`max_lines` counts the rows shown). The text
/// `issues` view pages its findings with `start`, `end` and `max_lines`.
///
/// Options are refused rather than ignored:
///
/// - the outline and stats views summarize the whole file and refuse any
///   bounds with [`Code::InvalidArgument`], as does the JSON `issues` view,
///   which carries the whole validation report;
/// - columns and ranges select worksheet cells, so a document or
///   presentation view refuses them with [`Code::InvalidArgument`];
/// - a range naming a sheet the workbook lacks is [`Code::NotFound`];
/// - a format whose text and annotated renderers take no options (DOC,
///   RTF, the ODT family, the ODF object formats and iWork) refuses bounded
///   options there with [`Code::UnsupportedCapability`].
///
/// ```
/// use litchi_ops::view::{Column, Options, SheetRange};
///
/// # fn main() -> litchi_ops::Result<()> {
/// let page = Options::builder().start(11).end(20).build()?;
/// assert_eq!((page.start(), page.end()), (Some(11), Some(20)));
///
/// let cells = Options::builder()
///     .columns([Column::from_letters("A")?, Column::from_letters("C")?])
///     .range(SheetRange::parse("Sheet1!A1:C10")?)
///     .max_lines(5)
///     .build()?;
/// assert_eq!(cells.columns().map(<[Column]>::len), Some(2));
///
/// // An empty page is refused.
/// assert!(Options::builder().start(5).end(4).build().is_err());
/// # Ok(())
/// # }
/// ```
///
/// [`File::view_with`]: crate::File::view_with
/// [`File::view_json_with`]: crate::File::view_json_with
/// [`File::view_to_with`]: crate::File::view_to_with
#[derive(Debug, Clone, Default, PartialEq, Eq)]
pub struct Options {
    /// The first line (1-based) a text or annotated view shows; for a
    /// workbook, counted in row records per sheet.
    pub(crate) start: Option<u32>,
    /// The last line (1-based, inclusive).
    pub(crate) end: Option<u32>,
    /// The most lines (workbook rows) the view shows in all.
    pub(crate) max_lines: Option<u32>,
    /// Workbooks: only these columns, ascending.
    pub(crate) columns: Option<Vec<Column>>,
    /// Workbooks: only this rectangle of one sheet (text view).
    pub(crate) range: Option<SheetRange>,
}

impl Options {
    /// A builder of bounded options.
    pub fn builder() -> OptionsBuilder {
        OptionsBuilder::default()
    }

    /// The first line shown (1-based), if bounded.
    #[must_use]
    pub const fn start(&self) -> Option<u32> {
        self.start
    }

    /// The last line shown (1-based, inclusive), if bounded.
    #[must_use]
    pub const fn end(&self) -> Option<u32> {
        self.end
    }

    /// The most lines shown in all, if bounded.
    #[must_use]
    pub const fn max_lines(&self) -> Option<u32> {
        self.max_lines
    }

    /// The worksheet columns shown, ascending, if selected.
    #[must_use]
    pub fn columns(&self) -> Option<&[Column]> {
        self.columns.as_deref()
    }

    /// The worksheet rectangle shown, if selected.
    #[must_use]
    pub const fn range(&self) -> Option<&SheetRange> {
        self.range.as_ref()
    }

    /// Whether the options bound nothing.
    #[must_use]
    pub fn is_unbounded(&self) -> bool {
        *self == Self::default()
    }

    /// Whether a workbook view shows the zero-based `column`.
    #[cfg(any(
        feature = "xlsx",
        feature = "xlsb",
        feature = "xls",
        feature = "ods",
        test
    ))]
    pub(crate) fn shows_column(&self, column: u32) -> bool {
        self.columns
            .as_ref()
            .is_none_or(|columns| columns.binary_search(&Column(column)).is_ok())
    }

    /// Refuse bounded options for a renderer that takes none.
    pub(crate) fn require_unbounded(&self, format: litchi_core::FileFormat) -> Result<()> {
        if self.is_unbounded() {
            return Ok(());
        }
        Err(Error::new(
            Code::UnsupportedCapability,
            "this format's views do not take view options",
        )
        .with_format(format)
        .with_suggestion("render the view with `Options::default()`"))
    }

    /// Workbooks: the columns of OfficeCLI's `--cols A,C`, as letters.
    ///
    /// # Errors
    ///
    /// `invalid_argument` for anything but column letters.
    #[cfg(test)]
    pub(crate) fn with_columns(self, letters: &str) -> Result<Self> {
        let mut columns = Vec::new();
        for token in letters
            .split(',')
            .map(str::trim)
            .filter(|token| !token.is_empty())
        {
            columns.push(Column::from_letters(token)?);
        }
        let mut builder = OptionsBuilder::default().columns(columns);
        builder.start = self.start;
        builder.end = self.end;
        builder.max_lines = self.max_lines;
        builder.range = self.range;
        builder.build()
    }
}

/// The builder [`Options::builder`] returns; [`Self::build`] validates the
/// bounds together.
#[derive(Debug, Clone, Default)]
#[must_use]
pub struct OptionsBuilder {
    start: Option<u32>,
    end: Option<u32>,
    max_lines: Option<u32>,
    columns: Option<Vec<Column>>,
    range: Option<SheetRange>,
}

impl OptionsBuilder {
    /// Show lines from `start` on (1-based).
    pub const fn start(mut self, start: u32) -> Self {
        self.start = Some(start);
        self
    }

    /// Show lines through `end` (1-based, inclusive).
    pub const fn end(mut self, end: u32) -> Self {
        self.end = Some(end);
        self
    }

    /// Show at most `max_lines` lines in all.
    pub const fn max_lines(mut self, max_lines: u32) -> Self {
        self.max_lines = Some(max_lines);
        self
    }

    /// Workbooks: show only these columns.
    pub fn columns(mut self, columns: impl IntoIterator<Item = Column>) -> Self {
        self.columns = Some(columns.into_iter().collect());
        self
    }

    /// Workbooks: show only this rectangle of one sheet.
    pub fn range(mut self, range: SheetRange) -> Self {
        self.range = Some(range);
        self
    }

    /// The validated options.
    ///
    /// # Errors
    ///
    /// [`Code::InvalidArgument`] when `start`, `end` or `max_lines` is zero,
    /// when `end` comes before `start`, or when the column selection is
    /// empty.
    pub fn build(self) -> Result<Options> {
        let invalid = |message: &'static str| Err(Error::new(Code::InvalidArgument, message));
        if self.start == Some(0) || self.end == Some(0) {
            return invalid("view lines are counted from 1");
        }
        if self.max_lines == Some(0) {
            return invalid("a view must show at least one line");
        }
        if let (Some(start), Some(end)) = (self.start, self.end)
            && end < start
        {
            return invalid("the last view line comes before the first");
        }
        let columns = match self.columns {
            Some(mut columns) => {
                if columns.is_empty() {
                    return invalid("a column selection must name at least one column");
                }
                columns.sort_unstable();
                columns.dedup();
                Some(columns)
            },
            None => None,
        };
        Ok(Options {
            start: self.start,
            end: self.end,
            max_lines: self.max_lines,
            columns,
            range: self.range,
        })
    }
}

/// One worksheet column, zero-based (`A` is index 0), within the largest
/// grid the supported formats address (`XFD`, index 16383).
#[derive(Debug, Clone, Copy, PartialEq, Eq, PartialOrd, Ord, Hash)]
pub struct Column(u32);

impl Column {
    /// The last column index of the grid (`XFD`).
    pub const MAX_INDEX: u32 = 16_383;

    /// The column at zero-based `index`.
    ///
    /// # Errors
    ///
    /// [`Code::OutOfRange`] past [`Self::MAX_INDEX`].
    pub fn from_index(index: u32) -> Result<Self> {
        if index > Self::MAX_INDEX {
            return Err(Error::new(
                Code::OutOfRange,
                "the worksheet column is past the last column, XFD",
            ));
        }
        Ok(Self(index))
    }

    /// The column named by `letters` (`A`, `ab`), ASCII case-insensitively.
    ///
    /// # Errors
    ///
    /// [`Code::InvalidArgument`] for anything but column letters within
    /// `XFD`.
    pub fn from_letters(letters: &str) -> Result<Self> {
        column_number(letters.trim())
            .map(|number| Self(number - 1))
            .ok_or_else(|| {
                Error::new(Code::InvalidArgument, "invalid worksheet column")
                    .with_suggestion("name a column with letters, e.g. A, C or AB")
            })
    }

    /// The zero-based index.
    #[must_use]
    pub const fn index(self) -> u32 {
        self.0
    }
}

/// A rectangle of one sheet (`Sheet1!A1:C10`, `/Sheet1/A1:C10`,
/// `Sheet1!B5`), with zero-based inclusive corners in normal order.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct SheetRange {
    /// The sheet, matched without regard to case.
    pub(crate) sheet: String,
    /// The first `(column, row)`.
    pub(crate) first: (u32, u32),
    /// The last `(column, row)`.
    pub(crate) last: (u32, u32),
}

impl SheetRange {
    /// The rectangle `cells` of the sheet named `sheet`, its corners put
    /// in normal order.
    ///
    /// # Errors
    ///
    /// [`Code::InvalidArgument`] for an empty sheet name.
    pub fn new(sheet: impl Into<String>, cells: CellRange) -> Result<Self> {
        let sheet = sheet.into();
        if sheet.is_empty() {
            return Err(Error::new(
                Code::InvalidArgument,
                "a worksheet range names its sheet",
            ));
        }
        let (start, end) = (cells.start(), cells.end());
        Ok(Self {
            sheet,
            first: (start.column().min(end.column()), start.row().min(end.row())),
            last: (start.column().max(end.column()), start.row().max(end.row())),
        })
    }

    /// Parses OfficeCLI's `--range` forms: `Sheet1!A1:C10`, `Sheet1!B5` and
    /// `/Sheet1/A1:C10`.
    ///
    /// A sheet name holding spaces, `!` or other punctuation is quoted as
    /// spreadsheets quote it, `'My Data'!A1` or `'a!b'!A1`, with a quote
    /// inside the name doubled (`'Bob''s'!A1`). An unquoted name cannot
    /// hold `!` or `'`.
    ///
    /// ```
    /// use litchi_ops::view::SheetRange;
    ///
    /// assert_eq!(SheetRange::parse("'Bob''s data'!C3:A1")?.sheet(), "Bob's data");
    /// assert_eq!(SheetRange::parse("'a!b'!B2")?.first(), (1, 1));
    /// assert!(SheetRange::parse("'Sheet1!A1").is_err());
    /// # Ok::<(), litchi_ops::Error>(())
    /// ```
    ///
    /// # Errors
    ///
    /// [`Code::InvalidArgument`] for any other text.
    pub fn parse(text: &str) -> Result<Self> {
        let text = text.trim();
        let parts = match text.strip_prefix('/') {
            Some(rest) => rest
                .rsplit_once('/')
                .map(|(sheet, cells)| (Cow::Borrowed(sheet), cells)),
            None => split_sheet(text),
        };
        let parsed = parts.and_then(|(sheet, cells)| {
            Self::new(sheet.into_owned(), CellRange::parse(cells)?).ok()
        });
        parsed.ok_or_else(|| {
            Error::new(Code::InvalidArgument, "invalid worksheet range").with_suggestion(
                "write Sheet1!A1:C10, 'My Data'!B5 or /Sheet1/A1:C10; double a quote inside a quoted name",
            )
        })
    }

    /// The sheet the rectangle belongs to.
    #[must_use]
    pub fn sheet(&self) -> &str {
        &self.sheet
    }

    /// The top-left corner, zero-based `(column, row)`.
    #[must_use]
    pub const fn first(&self) -> (u32, u32) {
        self.first
    }

    /// The bottom-right corner, zero-based `(column, row)`, inclusive.
    #[must_use]
    pub const fn last(&self) -> (u32, u32) {
        self.last
    }
}

/// Split `Sheet!cells`, or a quoted name with doubled inner quotes followed
/// by `!cells`, into the unquoted sheet name and the cells; `None` for an
/// unbalanced quote or a stray `!` or `'`.
fn split_sheet(text: &str) -> Option<(Cow<'_, str>, &str)> {
    let Some(quoted) = text.strip_prefix('\'') else {
        let (sheet, cells) = text.split_once('!')?;
        return (!sheet.contains('\'')).then_some((Cow::Borrowed(sheet), cells));
    };
    let mut name = String::new();
    let mut characters = quoted.char_indices();
    while let Some((offset, character)) = characters.next() {
        if character != '\'' {
            name.push(character);
            continue;
        }
        let rest = &quoted[offset + 1..];
        if rest.starts_with('\'') {
            name.push('\'');
            characters.next();
            continue;
        }
        return rest
            .strip_prefix('!')
            .map(|cells| (Cow::Owned(name), cells));
    }
    None
}

#[cfg(test)]
mod tests {
    use super::{Mode, Options, SheetRange};
    use crate::Code;

    #[test]
    fn modes_parse_by_name_and_alias() {
        assert_eq!(Mode::parse("TEXT"), Some(Mode::Text));
        assert_eq!(Mode::parse("a"), Some(Mode::Annotated));
        assert_eq!(Mode::parse("p"), Some(Mode::Screenshot));
        assert_eq!(Mode::parse("tree"), None);
        assert_eq!(Mode::Html.unsupported().code(), Code::UnsupportedCapability);
    }

    #[test]
    fn ranges_and_columns_parse() {
        let range = SheetRange::parse("'My Data'!C10:A1").expect("a range");
        assert_eq!(
            (range.sheet.as_str(), range.first, range.last),
            ("My Data", (0, 0), (2, 9))
        );
        assert_eq!(
            SheetRange::parse("/Sheet1/B5").expect("a cell").first,
            (1, 4)
        );
        assert_eq!(
            SheetRange::parse("Sheet1").unwrap_err().code(),
            Code::InvalidArgument
        );
        for refused in ["'Sheet1!A1", "Sheet'1!A1", "'a'b'!A1", "''!A1", "a!b!A1"] {
            assert!(SheetRange::parse(refused).is_err(), "{refused}");
        }
        assert_eq!(SheetRange::parse("'a!b'!A1").unwrap().sheet(), "a!b");
        assert_eq!(SheetRange::parse("'it''s'!A1").unwrap().sheet(), "it's");
        let debug = format!("{:?}", SheetRange::parse("Data!B2").unwrap());
        assert!(
            debug.contains("Data") && debug.contains("(1, 1)"),
            "{debug}"
        );
        let options = Options::default().with_columns("c, A,C").expect("letters");
        assert_eq!(
            options
                .columns()
                .map(|columns| columns.iter().map(|c| c.index()).collect()),
            Some(vec![0, 2])
        );
        assert!(options.shows_column(2) && !options.shows_column(1));
        assert!(Options::default().with_columns("A,1").is_err());
    }

    #[test]
    fn the_builder_validates_its_bounds() {
        let invalid = |builder: super::OptionsBuilder| builder.build().unwrap_err().code();
        assert_eq!(invalid(Options::builder().start(0)), Code::InvalidArgument);
        assert_eq!(invalid(Options::builder().end(0)), Code::InvalidArgument);
        assert_eq!(
            invalid(Options::builder().max_lines(0)),
            Code::InvalidArgument
        );
        assert_eq!(
            invalid(Options::builder().start(3).end(2)),
            Code::InvalidArgument
        );
        assert_eq!(
            invalid(Options::builder().columns(Vec::new())),
            Code::InvalidArgument
        );
        let single = Options::builder().start(2).end(2).build().unwrap();
        assert_eq!((single.start(), single.end()), (Some(2), Some(2)));
        assert!(!single.is_unbounded());
        assert!(Options::builder().build().unwrap().is_unbounded());
        assert_eq!(
            super::Column::from_index(16_384).unwrap_err().code(),
            Code::OutOfRange
        );
        assert_eq!(super::Column::from_letters("ab").unwrap().index(), 27);
        assert_eq!(
            SheetRange::new("", litchi_core::selector::CellRange::parse("A1").unwrap())
                .unwrap_err()
                .code(),
            Code::InvalidArgument
        );
    }
}
