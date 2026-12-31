"""Type stub of ``litchi_py._native``, the Rust extension module.

Import from ``litchi_py``, which re-exports everything public here; this
module is an implementation detail. ``tests/test_stub_sync.py`` runs
``mypy.stubtest`` against the built extension, so this stub and the runtime
cannot drift apart. The ``add`` overloads between the GENERATED markers are
written by ``scripts/generate_vocabulary.py``.
"""

import builtins as _builtins
import datetime
from types import GenericAlias, TracebackType
from typing import (
    Callable,
    Dict,
    Generic,
    List,
    Literal,
    Mapping,
    Optional,
    Sequence,
    Tuple,
    Type,
    TypeVar,
    Union,
    final,
    overload,
)

from ._enums import (
    BatchMode,
    Category,
    ChartFeature,
    Comparison,
    CsvEncoding,
    ErrorCode,
    FileFormat,
    FormulaStatus,
    ImageKind,
    LocationKind,
    MissingPolicy,
    OnLoss,
    PageNumbers,
    PartType,
    PropertyGroup,
    RawAction,
    RefreshStatus,
    ReasonKind,
    Severity,
    ShapeContainerKind,
    Story,
    TargetLimit,
    ValueOrigin,
    ViewMode,
)
from . import vocabulary as _v
from ._extract import ExtractionReport as _ExtractionReport
from .types import (
    AnnotatedView,
    CellValue,
    StrPath,
    BatchItem,
    Capabilities,
    JsonInput,
    JsonValue,
    Metadata,
    NodeView,
    OutlineView,
    PathArg,
    Props,
    Schema,
    SelectorArg,
    StatsView,
    TargetArg,
    TextView,
    Validation,
    ViewJson,
)
from .vocabulary import ElementKind

_T = TypeVar("_T")

__all__ = [
    "_vocabularies",
    "Path",
    "Selector",
    "ItemResult",
    "ItemWarning",
    "PartInfo",
    "AddedPart",
    "RawSetResult",
    "Evaluated",
    "RecalculatedCell",
    "Recalculation",
    "ImportSummary",
    "MergeSummary",
    "RefreshField",
    "RefreshSummary",
    "RGBColor",
    "Length",
    "detect_file_format",
    "detect_file_format_from_bytes",
    "Document",
    "Paragraph",
    "Run",
    "Table",
    "TableRow",
    "TableCell",
    "Presentation",
    "Slide",
    "Workbook",
    "Worksheet",
    "File",
    "open",
    "open_bytes",
    "create",
    "schema",
    "Commit",
    "Converted",
    "ConversionFinding",
    "ConversionLocation",
    "ConversionReport",
    "ConversionReason",
    "ConversionShapeContainer",
    "Patch",
    "Edit",
    "Exported",
]


def _vocabularies() -> Dict[str, List[str]]:
    """The Rust side of every enumeration, by class name (private: the
    vocabulary sync test compares it with ``litchi_py._enums``)."""
    ...

# Formats and values

@final
class RGBColor:
    """RGB color representation

    Represents a color in RGB format with values from 0-255.
    """

    def __new__(cls, r: int, g: int, b: int) -> RGBColor:
        """Create a new RGB color

        Args:
            r: Red component (0-255)
            g: Green component (0-255)
            b: Blue component (0-255)
        """
        ...

    @property
    def r(self) -> int:
        """Red component (0-255)"""
        ...

    @property
    def g(self) -> int:
        """Green component (0-255)"""
        ...

    @property
    def b(self) -> int:
        """Blue component (0-255)"""
        ...
    def __eq__(self, value: object, /) -> bool: ...
    def __hash__(self) -> int: ...

@final
class Length:
    """Length with units

    Represents a measurement with associated units (EMUs, points, inches, etc.).
    """

    @staticmethod
    def from_emus(emus: int) -> Length:
        """Create a length from EMUs (English Metric Units)

        Args:
            emus: Length in EMUs (914400 EMUs = 1 inch)
        """
        ...

    @staticmethod
    def from_points(points: float) -> Length:
        """Create a length from points

        Args:
            points: Length in points (72 points = 1 inch)
        """
        ...

    @staticmethod
    def from_inches(inches: float) -> Length:
        """Create a length from inches

        Args:
            inches: Length in inches
        """
        ...

    def to_emus(self) -> int:
        """Convert to EMUs"""
        ...

    def to_points(self) -> float:
        """Convert to points"""
        ...

    def to_inches(self) -> float:
        """Convert to inches"""
        ...
    def __eq__(self, value: object, /) -> bool: ...
    def __hash__(self) -> int: ...

def detect_file_format(path: StrPath) -> Optional[FileFormat]:
    """Detect file format from file path

    Detection reads the file's content; the file name is not consulted. The
    GIL is released while the file is read.

    Args:
        path: Path to the file

    Returns:
        The detected FileFormat, or None if format cannot be determined
    """
    ...

def detect_file_format_from_bytes(data: bytes) -> Optional[FileFormat]:
    """Detect file format from bytes

    The GIL is released while the bytes are inspected.

    Args:
        data: File content as bytes

    Returns:
        The detected FileFormat, or None if format cannot be determined
    """
    ...

# Document API

@final
class Run:
    """A run of text with consistent formatting

    Represents a contiguous section of text that shares the same formatting properties.
    """

    def text(self) -> str:
        """Extract text from the run"""
        ...

    def bold(self) -> Optional[bool]:
        """Check if the run is bold

        Returns:
            True if bold, False if not bold, None if unspecified
        """
        ...

    def italic(self) -> Optional[bool]:
        """Check if the run is italic

        Returns:
            True if italic, False if not italic, None if unspecified
        """
        ...

    def underline(self) -> Optional[bool]:
        """Check if the run is underlined

        .docx reports the run's own underline (False for an explicit "none");
        .doc reports True for any underline and None otherwise; .rtf always
        answers True or False. .odt and .pages runs report None.

        Returns:
            True if underlined, False if not underlined, None if unspecified
        """
        ...

@final
class Paragraph:
    """A paragraph in a document

    Represents a single paragraph with text and formatting.
    """

    def text(self) -> str:
        """Extract text from the paragraph"""
        ...

    def runs(self) -> List[Run]:
        """Get all runs in the paragraph

        A run is a contiguous section of text with the same formatting. A
        Pages paragraph is one run without formatting.

        Returns:
            List of Run objects
        """
        ...

@final
class TableCell:
    """A cell in a table

    Represents a single cell containing text and possibly other content.
    """

    def text(self) -> str:
        """Extract text from the cell"""
        ...

@final
class TableRow:
    """A row in a table

    Represents a single row containing cells.
    """

    def cells(self) -> List[TableCell]:
        """Get all cells in the row"""
        ...

@final
class Table:
    """A table in a document

    Represents a table with rows and cells.
    """

    def row_count(self) -> int:
        """Get the number of rows in the table"""
        ...

    def rows(self) -> List[TableRow]:
        """Get all rows in the table"""
        ...

@final
class Document:
    """Unified Word document interface

    Provides a format-agnostic interface for word-processing documents:
    .doc, .docx, .rtf, .odt and .pages. The format is detected from the
    file's content when it is opened.

    A Document is immutable and can be shared between threads. Opening and
    the document-wide reads release the GIL while they run.

    Example:
        >>> from litchi_py import Document
        >>> doc = Document.open("document.docx")
        >>> text = doc.text()
        >>> for para in doc.paragraphs():
        ...     print(para.text())
    """

    @staticmethod
    def open(path: StrPath) -> Document:
        """Open a Word document from a file path

        The format (.doc, .docx, .rtf, .odt or .pages) is detected from the
        file's content, not from its name.

        Args:
            path: Path to the document file

        Returns:
            Document instance

        Raises:
            IoError: (an OSError) If the file cannot be read
            UnsupportedError: (a ValueError) If the file is not a
                word-processing document, is not a recognized format, or
                uses a variant that cannot be read (flat OpenDocument, Word 6)
            CorruptFileError: (a ValueError) If the file is malformed
            ProtectedError: (a ValueError) If the document is encrypted
        """
        ...

    def text(self) -> str:
        """Extract all text from the document

        .docx, .rtf, .odt and .pages separate paragraphs with a line break;
        .doc keeps Word's paragraph marks (carriage returns).

        Returns:
            All text content as a single string

        Raises:
            IoError: (an OSError) If the file changed after it was opened
        """
        ...

    def paragraphs(self) -> List[Paragraph]:
        """Get all paragraphs in the document

        Returns:
            List of Paragraph objects
        """
        ...

    def tables(self) -> List[Table]:
        """Get the readable tables in the document

        Pages tables follow their body anchors and show saved formula results.
        Tables with shared list segments or more than eight segment references are omitted.

        Returns:
            List of Table objects
        """
        ...

# Presentation API

@final
class Slide:
    """A slide in a presentation

    Holds the text extracted from one slide.
    """

    def text(self) -> str:
        """Extract all text from the slide"""
        ...

@final
class Presentation:
    """Unified PowerPoint presentation interface

    Provides a format-agnostic interface for presentations: .ppt, .pptx,
    .odp and .key. The format is detected from the file's content when it is
    opened.

    A Presentation is immutable and can be shared between threads. Opening
    and the presentation-wide reads release the GIL while they run.

    Example:
        >>> from litchi_py import Presentation
        >>> pres = Presentation.open("presentation.pptx")
        >>> print(f"Slides: {pres.slide_count()}")
        >>> for slide in pres.slides():
        ...     print(slide.text())
    """

    @staticmethod
    def open(path: StrPath) -> Presentation:
        """Open a PowerPoint presentation from a file path

        The format (.ppt, .pptx, .odp or .key) is detected from the file's
        content, not from its name.

        Args:
            path: Path to the presentation file

        Returns:
            Presentation instance

        Raises:
            IoError: (an OSError) If the file cannot be read
            UnsupportedError: (a ValueError) If the file is not a
                presentation, is not a recognized format, or uses a variant
                that cannot be read (flat OpenDocument)
            CorruptFileError: (a ValueError) If the file is malformed
            ProtectedError: (a ValueError) If the presentation is encrypted
        """
        ...

    def text(self) -> str:
        """Extract all text from the presentation

        Returns:
            All text content from all slides as a single string

        Raises:
            IoError: (an OSError) If the file changed after it was opened
        """
        ...

    def slide_count(self) -> int:
        """Get the number of slides in the presentation"""
        ...

    def slides(self) -> List[Slide]:
        """Get all slides in presentation order, including empty slides.
        Keynote slides include table cells and speaker notes.

        Returns:
            List of Slide objects
        """
        ...

# Sheet API

@final
class Worksheet:
    """A worksheet in a workbook

    Note: This is a placeholder for future worksheet-level API. No method
    returns one yet; use Workbook.worksheet_names() and Workbook.text() for
    data access.
    """
    pass

@final
class Workbook:
    """Excel workbook interface

    Provides support for workbooks in various formats
    (.xls, .xlsx, .xlsb, .ods, .numbers).
    The format is detected from the file's content when it is opened.

    A Workbook is immutable and can be shared between threads. Opening and
    the reads release the GIL while they run.

    Example:
        >>> from litchi_py import Workbook
        >>> wb = Workbook.open("workbook.xlsx")
        >>> print(f"Worksheets: {wb.worksheet_count()}")
        >>> for name in wb.worksheet_names():
        ...     print(f"Sheet: {name}")
        >>> text = wb.text()
        >>> print(text)
    """

    @staticmethod
    def open(path: StrPath) -> Workbook:
        """Open an Excel workbook from a file path

        The format (.xls, .xlsx, .xlsb, .ods, .numbers) is detected from the
        file's content, not from its name.

        Args:
            path: Path to the workbook file

        Returns:
            Workbook instance

        Raises:
            IoError: (an OSError) If the file cannot be read
            UnsupportedError: (a ValueError) If the file is not a workbook,
                is not a recognized format, or uses a variant that cannot be
                read (flat OpenDocument)
            CorruptFileError: (a ValueError) If the file is malformed
            ProtectedError: (a ValueError) If the workbook is encrypted
        """
        ...

    def worksheet_count(self) -> int:
        """Get the number of worksheets in the workbook"""
        ...

    def worksheet_names(self) -> List[str]:
        """Get all worksheet names

        Returns:
            List of worksheet names
        """
        ...

    def text(self) -> str:
        """Extract all text from all worksheets

        Returns:
            All text content as a single string

        Raises:
            IoError: (an OSError) If the file changed after it was opened
        """
        ...


# Paths and selectors

@final
class Path:
    """An OfficeCLI path: the address of one element (``/body/p[3]``,
    ``/Sheet1/B2``, ``/slide[1]/shape[2]``).

    Build one with ``Path.parse`` or from ``Path.root()`` and
    ``Path.sheet(name)`` with ``child``, ``last``, ``named`` and ``cell``.
    A Path holds its canonical text (``str(path)``): Excel notation is
    rewritten (``Path.parse("Sheet1!B2")`` is ``/Sheet1/B2``). Paths compare
    and hash by that text. Every verb that takes a path takes a Path or path
    text (``PathArg``).
    """

    @staticmethod
    def parse(text: str) -> Path:
        """Parse path text, as every verb parses it.

        Raises:
            PathError: (a LookupError) If the text is not a path
                ("invalid_path")
        """
        ...
    @staticmethod
    def root() -> Path:
        """The document root, ``/``."""
        ...
    @staticmethod
    def sheet(name: str) -> Path:
        """A workbook's worksheet by name: ``/name``."""
        ...
    def child(self, kind: ElementKind, ordinal: Optional[int] = None) -> Path:
        """The child of kind ``kind`` below this path: the ``ordinal``-th one
        (1-based, as the path grammar counts), or the step without an index."""
        ...
    def last(self, kind: ElementKind) -> Path:
        """The last child of kind ``kind`` below this path: ``kind[last()]``."""
        ...
    def named(self, name: str) -> Path:
        """A step by name below this path: a worksheet at a workbook's root, a
        style id under ``/styles``."""
        ...
    def cell(self, reference: str) -> Path:
        """A cell or cell range below this worksheet path (``"B2"``,
        ``"A1:C5"``)."""
        ...
    @property
    def text(self) -> str:
        """The canonical text."""
        ...
    def __eq__(self, value: object, /) -> bool: ...
    def __hash__(self) -> int: ...

@final
class Selector:
    """An OfficeCLI selector: the elements a query matches
    (``paragraph[style=Heading1]``, ``Sheet1!row[Amount>5000]``).

    Build one with ``Selector.parse`` or with ``Selector.of(kind)``,
    ``where`` and ``within``. A Selector holds its canonical text
    (``str(selector)``) and compares and hashes by it. ``File.query`` takes a
    Selector or selector text; the write verbs take a Selector scoped to a
    path (``within``) as their target.
    """

    @staticmethod
    def parse(text: str) -> Selector:
        """Parse selector text, as ``File.query`` parses it.

        Raises:
            PathError: (a LookupError) If the text is not a selector
                ("invalid_selector")
        """
        ...
    @staticmethod
    def of(kind: ElementKind) -> Selector:
        """The selector matching every element of kind ``kind``."""
        ...
    def where(self, key: str, op: Comparison, value: Union[bool, int, float, str]) -> Selector:
        """This selector with one more predicate on its last element:
        ``[key op value]``. Text values are quoted, so any text is matched
        literally. ``key`` is a predicate key: a property name, or a table's
        header name for rows."""
        ...
    def within(self, scope: Path) -> Selector:
        """This selector scoped to the elements below ``scope``: the form a
        write verb's target takes (``/body/paragraph[...]``)."""
        ...
    @property
    def text(self) -> str:
        """The canonical text."""
        ...
    def __eq__(self, value: object, /) -> bool: ...
    def __hash__(self) -> int: ...

# Unified API

def open(
    path: StrPath,
    *,
    xls_max_external_sheets: Optional[int] = None,
    xls_max_cached_cells: Optional[int] = None,
) -> File:
    """Open the file at ``path`` through the unified API.

    The format is detected from the file's content, not from its name, in
    one pass. An encrypted file opens locked (its reads raise
    ProtectedError; ``capabilities()`` says so), and a signed one opens
    readable. An Apple iWork package directory opens as its single-file
    form, and ``save()`` writes it back as a directory. The GIL is released
    while the file is opened.

    ``xls_max_external_sheets`` (default 256, at most 65,535) bounds the
    sheet names one workbook an .xls file links to may declare, and
    ``xls_max_cached_cells`` (default 65,536, at most 16,777,216) the cached
    cell values of the workbooks it links to. Raise them only for trusted
    input.

    Raises:
        IoError: (an OSError) If the file cannot be read
        UnsupportedError: (a ValueError) If the file is not an Office file
        CorruptFileError: (a ValueError) If the file is malformed
        LitchiError: If the file exceeds a limit ("limit_exceeded")
        PropertyError: (a ValueError) If a limit is zero or above its
            maximum
    """
    ...

def open_bytes(
    data: bytes,
    *,
    xls_max_external_sheets: Optional[int] = None,
    xls_max_cached_cells: Optional[int] = None,
) -> File:
    """Open an in-memory file through the unified API: as ``open``, from the
    file's bytes, which are copied once.

    Raises:
        UnsupportedError: (a ValueError) If the bytes are not an Office file
        CorruptFileError: (a ValueError) If the file is malformed
        LitchiError: If the file exceeds a limit ("limit_exceeded")
        PropertyError: (a ValueError) If a limit is zero or above its
            maximum
    """
    ...

def create(format: FileFormat) -> File:
    """Create a new, empty document of ``format``.

    The new File has no path: write it with ``save_as`` or ``to_bytes``.
    ``FileFormat.parse`` turns a name ("docx", ".pptx") into a format.

    Raises:
        UnsupportedError: (a ValueError) If Litchi cannot create the format
    """
    ...

def schema(format: FileFormat) -> Schema:
    """The property registry of ``format``: what ``set``, ``add`` and ``get``
    accept for each element, as data equal to the Rust
    ``litchi_ops::schema`` JSON. A format without a reader in this build has
    no elements and a ``pending`` entry."""
    ...

@final
class ConversionShapeContainer:
    kind: ShapeContainerKind
    index: Optional[int]
    detail: Optional[str]

@final
class ConversionLocation:
    offset: Optional[int]
    record_type: Optional[int]
    count: Optional[int]
    description: Optional[str]
    kind: LocationKind
    story: Optional[Story]
    index: Optional[int]
    sheet: Optional[int]
    table: Optional[int]
    row: Optional[int]
    column: Optional[int]
    first_row: Optional[int]
    first_column: Optional[int]
    last_row: Optional[int]
    last_column: Optional[int]
    container: Optional[ConversionShapeContainer]
    slide: Optional[int]
    detail: Optional[str]

@final
class ConversionReason:
    kind: ReasonKind
    extension: Optional[str]
    chart_feature: Optional[ChartFeature]
    limit: Optional[TargetLimit]
    value: Optional[int]
    maximum: Optional[int]
    cache_index: Optional[int]
    count: Optional[int]
    field: Optional[str]
    stream: Optional[str]
    dropped: Optional[PropertyGroup]
    source_image: Optional[ImageKind]
    target_image: Optional[ImageKind]
    detail: Optional[str]

@final
class ConversionFinding:
    category: Category
    severity: Severity
    location: ConversionLocation
    reason: ConversionReason
    detail: Optional[str]

@final
class ConversionReport:
    lossless: bool
    has_dropped: bool
    omitted_findings: int
    findings: List[ConversionFinding]
    converted: Dict[Category, int]

@final
class Converted:
    output: bytes
    target: FileFormat
    report: ConversionReport

@final
class Exported:
    path: str
    target: FileFormat
    report: ConversionReport

@final
class File:
    """An open document, workbook or presentation: the unified API.

    Returned by ``open``, ``open_bytes`` and ``create``. A File is an
    immutable handle: reads never change it, every write verb returns a new
    File, and it can be shared between threads. Every call releases the GIL
    while Litchi works.

    Reads address the document with paths (``Path`` or path text) and
    selectors (``Selector`` or selector text) and return OfficeCLI's node
    view (``NodeView``). ``capabilities()`` lists what the format answers.
    A File is a context manager: leaving the ``with`` block closes it. After
    ``close()``, every read raises IoError (``file_required``).
    """

    @property
    def format(self) -> Optional[FileFormat]:
        """The detected format, or None for an encrypted OOXML package whose
        format is hidden until it is unlocked. Still available after
        ``close()``."""
        ...
    @property
    def closed(self) -> bool:
        """Whether ``close()`` has been called."""
        ...
    @property
    def signed(self) -> bool:
        """Whether the File is signed: its write verbs refuse until
        ``unsign()``. False after ``close()``."""
        ...
    @property
    def locked(self) -> bool:
        """Whether the File is encrypted and locked: it reads and writes
        nothing. False after ``close()``."""
        ...
    def extract(
        self, target: str, output: StrPath, *, overwrite: bool = False, max_bytes: Optional[int] = None
    ) -> _ExtractionReport:
        """Report saved files, skipped nodes and any error that stopped extraction."""
        ...
    def get(
        self, path: PathArg, depth: int = 1, *, max_nodes: int = 100000, dense: Optional[int] = None
    ) -> NodeView:
        """The node view of the element at ``path``, ``depth`` levels of
        children down (at most 64); ``max_nodes`` bounds the nodes the result
        holds; ``dense`` lists a cell range's empty cells too, up to that many.

        Raises:
            PathError: (a LookupError) If the path is malformed
                ("invalid_path"), nothing is there ("path_not_found"), or the
                format has no such element ("unsupported_path")
            UnsupportedError: (a ValueError) If Litchi cannot read the
                element or the format yet ("unsupported_capability")
            ProtectedError: (a ValueError) If the file is encrypted
            PropertyError: (a ValueError) If an argument is negative
            LitchiError: If the view exceeds max_nodes ("output_too_large")
            IoError: (an OSError) If the file is closed or changed on disk
        """
        ...
    def find(
        self, path: PathArg, depth: int = 1, *, max_nodes: int = 100000, dense: Optional[int] = None
    ) -> Optional[NodeView]:
        """As ``get``, but None when nothing is there."""
        ...
    def query(
        self,
        selector: SelectorArg,
        limit: Optional[int] = None,
        depth: int = 0,
        *,
        max_nodes: int = 100000,
        dense: Optional[int] = None,
    ) -> List[NodeView]:
        """The node views of the elements ``selector`` matches, in document
        order, at most ``limit`` of them. An unknown property key in the
        selector matches nothing and issues a UserWarning that suggests the
        nearest key.

        Raises:
            PathError: (a LookupError) If the selector is malformed
                ("invalid_selector") or its scope path does not resolve
            LitchiError: If more than max_nodes nodes match
                ("output_too_large"); pass a limit
        """
        ...
    @overload
    def view(self, mode: ViewMode, *, json: Literal[False] = False) -> str: ...
    @overload
    def view(self, mode: Literal[ViewMode.Text], *, json: Literal[True]) -> TextView: ...
    @overload
    def view(self, mode: Literal[ViewMode.Annotated], *, json: Literal[True]) -> AnnotatedView: ...
    @overload
    def view(self, mode: Literal[ViewMode.Outline], *, json: Literal[True]) -> OutlineView: ...
    @overload
    def view(self, mode: Literal[ViewMode.Stats], *, json: Literal[True]) -> StatsView: ...
    @overload
    def view(self, mode: Literal[ViewMode.Issues], *, json: Literal[True]) -> Validation: ...
    @overload
    def view(self, mode: ViewMode, *, json: Literal[True]) -> ViewJson: ...
    @overload
    def view(self, mode: ViewMode, *, json: bool = False) -> Union[str, ViewJson]:
        """One of OfficeCLI's semantic views of the whole document: the text,
        or with ``json`` its JSON form. Litchi renders ``ViewMode.Text``,
        ``Annotated``, ``Outline`` and ``Stats``, and ``Issues`` when the
        format has a structural validator.

        Raises:
            UnsupportedError: (a ValueError) If the format or the mode is not
                supported ("unsupported_capability")
            ProtectedError: (a ValueError) If the file is encrypted
            IoError: (an OSError) If the file is closed or changed on disk
        """
        ...
    def capabilities(self) -> Capabilities:
        """What this file can do through the unified API: OfficeCLI's help
        schema, with the file's state.

        Raises:
            IoError: (an OSError) If the file is closed
        """
        ...
    def text(self) -> str:
        """All text of the document, in reading order."""
        ...
    def to_markdown(self, *, hard_breaks: bool = False) -> str:
        """Export the file as Markdown with optional CommonMark hard breaks."""
        ...
    def metadata(self) -> Optional[Metadata]:
        """The document properties that are set, or None when the format
        reports none."""
        ...
    def replace(
        self, target: TargetArg, find: str, replacement: str, *,
        match_case: bool = True, whole_word: bool = False,
    ) -> File:
        """Replace literal text in a target and return the changed File."""
        ...
    def set(self, target: TargetArg, props: Props) -> File:
        """Set properties on the element(s) ``target`` names; return the
        changed File. PPT chart changes warn when the preview needs refreshing.

        Raises:
            PathError: (a LookupError) If the target is malformed or resolves
                to nothing
            PropertyError: (a ValueError) If a property is unknown (with a
                did-you-mean suggestion) or a value is invalid
            UnsupportedError: (a ValueError) If the format cannot set this
                property or element yet ("unsupported_capability")
            ProtectedError: (a ValueError) If the file is encrypted or signed
                (call ``unsign()`` first)
            IoError: (an OSError) If the file is closed or changed on disk
        """
        ...
    # BEGIN GENERATED File.add
    @overload
    def add(
        self,
        parent: PathArg,
        type: None = None,
        props: Optional[Props] = None,
        *,
        from_: PathArg,
        index: Optional[int] = None,
        after: Optional[PathArg] = None,
        before: Optional[PathArg] = None,
    ) -> Tuple[File, Path]: ...
    @overload
    def add(
        self,
        parent: PathArg,
        type: Literal[ElementKind.AbstractNum],
        props: Optional[_v.AbstractNumProps] = None,
        *,
        from_: None = None,
        index: Optional[int] = None,
        after: Optional[PathArg] = None,
        before: Optional[PathArg] = None,
    ) -> Tuple[File, Path]: ...
    @overload
    def add(
        self,
        parent: PathArg,
        type: Literal[ElementKind.Animation],
        props: Optional[_v.AnimationProps] = None,
        *,
        from_: None = None,
        index: Optional[int] = None,
        after: Optional[PathArg] = None,
        before: Optional[PathArg] = None,
    ) -> Tuple[File, Path]: ...
    @overload
    def add(
        self,
        parent: PathArg,
        type: Literal[ElementKind.Audio],
        props: Optional[_v.AudioProps] = None,
        *,
        from_: None = None,
        index: Optional[int] = None,
        after: Optional[PathArg] = None,
        before: Optional[PathArg] = None,
    ) -> Tuple[File, Path]: ...
    @overload
    def add(
        self,
        parent: PathArg,
        type: Literal[ElementKind.Autofilter],
        props: Optional[_v.AutofilterProps] = None,
        *,
        from_: None = None,
        index: Optional[int] = None,
        after: Optional[PathArg] = None,
        before: Optional[PathArg] = None,
    ) -> Tuple[File, Path]: ...
    @overload
    def add(
        self,
        parent: PathArg,
        type: Literal[ElementKind.Axis],
        props: Optional[_v.AxisProps] = None,
        *,
        from_: None = None,
        index: Optional[int] = None,
        after: Optional[PathArg] = None,
        before: Optional[PathArg] = None,
    ) -> Tuple[File, Path]: ...
    @overload
    def add(
        self,
        parent: PathArg,
        type: Literal[ElementKind.Bookmark],
        props: Optional[_v.BookmarkProps] = None,
        *,
        from_: None = None,
        index: Optional[int] = None,
        after: Optional[PathArg] = None,
        before: Optional[PathArg] = None,
    ) -> Tuple[File, Path]: ...
    @overload
    def add(
        self,
        parent: PathArg,
        type: Literal[ElementKind.BookmarkEnd],
        props: Optional[_v.BookmarkEndProps] = None,
        *,
        from_: None = None,
        index: Optional[int] = None,
        after: Optional[PathArg] = None,
        before: Optional[PathArg] = None,
    ) -> Tuple[File, Path]: ...
    @overload
    def add(
        self,
        parent: PathArg,
        type: Literal[ElementKind.Break],
        props: Optional[_v.BreakProps] = None,
        *,
        from_: None = None,
        index: Optional[int] = None,
        after: Optional[PathArg] = None,
        before: Optional[PathArg] = None,
    ) -> Tuple[File, Path]: ...
    @overload
    def add(
        self,
        parent: PathArg,
        type: Literal[ElementKind.Cell],
        props: Optional[Union[_v.CellProps, _v.DocxCellProps, _v.OdfCellProps]] = None,
        *,
        from_: None = None,
        index: Optional[int] = None,
        after: Optional[PathArg] = None,
        before: Optional[PathArg] = None,
    ) -> Tuple[File, Path]: ...
    @overload
    def add(
        self,
        parent: PathArg,
        type: Literal[ElementKind.Chart],
        props: Optional[_v.ChartProps] = None,
        *,
        from_: None = None,
        index: Optional[int] = None,
        after: Optional[PathArg] = None,
        before: Optional[PathArg] = None,
    ) -> Tuple[File, Path]: ...
    @overload
    def add(
        self,
        parent: PathArg,
        type: Literal[ElementKind.Col],
        props: Optional[_v.ColProps] = None,
        *,
        from_: None = None,
        index: Optional[int] = None,
        after: Optional[PathArg] = None,
        before: Optional[PathArg] = None,
    ) -> Tuple[File, Path]: ...
    @overload
    def add(
        self,
        parent: PathArg,
        type: Literal[ElementKind.Colbreak],
        props: Optional[_v.ColbreakProps] = None,
        *,
        from_: None = None,
        index: Optional[int] = None,
        after: Optional[PathArg] = None,
        before: Optional[PathArg] = None,
    ) -> Tuple[File, Path]: ...
    @overload
    def add(
        self,
        parent: PathArg,
        type: Literal[ElementKind.Column],
        props: Optional[_v.ColumnProps] = None,
        *,
        from_: None = None,
        index: Optional[int] = None,
        after: Optional[PathArg] = None,
        before: Optional[PathArg] = None,
    ) -> Tuple[File, Path]: ...
    @overload
    def add(
        self,
        parent: PathArg,
        type: Literal[ElementKind.Comment],
        props: Optional[_v.CommentProps] = None,
        *,
        from_: None = None,
        index: Optional[int] = None,
        after: Optional[PathArg] = None,
        before: Optional[PathArg] = None,
    ) -> Tuple[File, Path]: ...
    @overload
    def add(
        self,
        parent: PathArg,
        type: Literal[ElementKind.ConditionalFormatting],
        props: Optional[_v.ConditionalFormattingProps] = None,
        *,
        from_: None = None,
        index: Optional[int] = None,
        after: Optional[PathArg] = None,
        before: Optional[PathArg] = None,
    ) -> Tuple[File, Path]: ...
    @overload
    def add(
        self,
        parent: PathArg,
        type: Literal[ElementKind.Connector],
        props: Optional[_v.ConnectorProps] = None,
        *,
        from_: None = None,
        index: Optional[int] = None,
        after: Optional[PathArg] = None,
        before: Optional[PathArg] = None,
    ) -> Tuple[File, Path]: ...
    @overload
    def add(
        self,
        parent: PathArg,
        type: Literal[ElementKind.DataValidation],
        props: Optional[_v.DataValidationProps] = None,
        *,
        from_: None = None,
        index: Optional[int] = None,
        after: Optional[PathArg] = None,
        before: Optional[PathArg] = None,
    ) -> Tuple[File, Path]: ...
    @overload
    def add(
        self,
        parent: PathArg,
        type: Literal[ElementKind.Element],
        props: Optional[_v.ElementProps] = None,
        *,
        from_: None = None,
        index: Optional[int] = None,
        after: Optional[PathArg] = None,
        before: Optional[PathArg] = None,
    ) -> Tuple[File, Path]: ...
    @overload
    def add(
        self,
        parent: PathArg,
        type: Literal[ElementKind.Endnote],
        props: Optional[_v.EndnoteProps] = None,
        *,
        from_: None = None,
        index: Optional[int] = None,
        after: Optional[PathArg] = None,
        before: Optional[PathArg] = None,
    ) -> Tuple[File, Path]: ...
    @overload
    def add(
        self,
        parent: PathArg,
        type: Literal[ElementKind.Equation],
        props: Optional[_v.EquationProps] = None,
        *,
        from_: None = None,
        index: Optional[int] = None,
        after: Optional[PathArg] = None,
        before: Optional[PathArg] = None,
    ) -> Tuple[File, Path]: ...
    @overload
    def add(
        self,
        parent: PathArg,
        type: Literal[ElementKind.Field],
        props: Optional[_v.FieldProps] = None,
        *,
        from_: None = None,
        index: Optional[int] = None,
        after: Optional[PathArg] = None,
        before: Optional[PathArg] = None,
    ) -> Tuple[File, Path]: ...
    @overload
    def add(
        self,
        parent: PathArg,
        type: Literal[ElementKind.Footer],
        props: Optional[_v.FooterProps] = None,
        *,
        from_: None = None,
        index: Optional[int] = None,
        after: Optional[PathArg] = None,
        before: Optional[PathArg] = None,
    ) -> Tuple[File, Path]: ...
    @overload
    def add(
        self,
        parent: PathArg,
        type: Literal[ElementKind.Footnote],
        props: Optional[_v.FootnoteProps] = None,
        *,
        from_: None = None,
        index: Optional[int] = None,
        after: Optional[PathArg] = None,
        before: Optional[PathArg] = None,
    ) -> Tuple[File, Path]: ...
    @overload
    def add(
        self,
        parent: PathArg,
        type: Literal[ElementKind.Formfield],
        props: Optional[_v.FormfieldProps] = None,
        *,
        from_: None = None,
        index: Optional[int] = None,
        after: Optional[PathArg] = None,
        before: Optional[PathArg] = None,
    ) -> Tuple[File, Path]: ...
    @overload
    def add(
        self,
        parent: PathArg,
        type: Literal[ElementKind.Group],
        props: Optional[_v.GroupProps] = None,
        *,
        from_: None = None,
        index: Optional[int] = None,
        after: Optional[PathArg] = None,
        before: Optional[PathArg] = None,
    ) -> Tuple[File, Path]: ...
    @overload
    def add(
        self,
        parent: PathArg,
        type: Literal[ElementKind.Header],
        props: Optional[_v.HeaderProps] = None,
        *,
        from_: None = None,
        index: Optional[int] = None,
        after: Optional[PathArg] = None,
        before: Optional[PathArg] = None,
    ) -> Tuple[File, Path]: ...
    @overload
    def add(
        self,
        parent: PathArg,
        type: Literal[ElementKind.Heading],
        props: Optional[_v.HeadingProps] = None,
        *,
        from_: None = None,
        index: Optional[int] = None,
        after: Optional[PathArg] = None,
        before: Optional[PathArg] = None,
    ) -> Tuple[File, Path]: ...
    @overload
    def add(
        self,
        parent: PathArg,
        type: Literal[ElementKind.Hyperlink],
        props: Optional[_v.HyperlinkProps] = None,
        *,
        from_: None = None,
        index: Optional[int] = None,
        after: Optional[PathArg] = None,
        before: Optional[PathArg] = None,
    ) -> Tuple[File, Path]: ...
    @overload
    def add(
        self,
        parent: PathArg,
        type: Literal[ElementKind.Legend],
        props: Optional[_v.LegendProps] = None,
        *,
        from_: None = None,
        index: Optional[int] = None,
        after: Optional[PathArg] = None,
        before: Optional[PathArg] = None,
    ) -> Tuple[File, Path]: ...
    @overload
    def add(
        self,
        parent: PathArg,
        type: Literal[ElementKind.Level],
        props: Optional[_v.LevelProps] = None,
        *,
        from_: None = None,
        index: Optional[int] = None,
        after: Optional[PathArg] = None,
        before: Optional[PathArg] = None,
    ) -> Tuple[File, Path]: ...
    @overload
    def add(
        self,
        parent: PathArg,
        type: Literal[ElementKind.Linebreak],
        props: Optional[_v.LinebreakProps] = None,
        *,
        from_: None = None,
        index: Optional[int] = None,
        after: Optional[PathArg] = None,
        before: Optional[PathArg] = None,
    ) -> Tuple[File, Path]: ...
    @overload
    def add(
        self,
        parent: PathArg,
        type: Literal[ElementKind.List],
        props: Optional[_v.ListProps] = None,
        *,
        from_: None = None,
        index: Optional[int] = None,
        after: Optional[PathArg] = None,
        before: Optional[PathArg] = None,
    ) -> Tuple[File, Path]: ...
    @overload
    def add(
        self,
        parent: PathArg,
        type: Literal[ElementKind.ListItem],
        props: Optional[_v.ListItemProps] = None,
        *,
        from_: None = None,
        index: Optional[int] = None,
        after: Optional[PathArg] = None,
        before: Optional[PathArg] = None,
    ) -> Tuple[File, Path]: ...
    @overload
    def add(
        self,
        parent: PathArg,
        type: Literal[ElementKind.Media],
        props: Optional[_v.MediaProps] = None,
        *,
        from_: None = None,
        index: Optional[int] = None,
        after: Optional[PathArg] = None,
        before: Optional[PathArg] = None,
    ) -> Tuple[File, Path]: ...
    @overload
    def add(
        self,
        parent: PathArg,
        type: Literal[ElementKind.MergeCell],
        props: Optional[_v.MergeCellProps] = None,
        *,
        from_: None = None,
        index: Optional[int] = None,
        after: Optional[PathArg] = None,
        before: Optional[PathArg] = None,
    ) -> Tuple[File, Path]: ...
    @overload
    def add(
        self,
        parent: PathArg,
        type: Literal[ElementKind.Model3d],
        props: Optional[_v.Model3dProps] = None,
        *,
        from_: None = None,
        index: Optional[int] = None,
        after: Optional[PathArg] = None,
        before: Optional[PathArg] = None,
    ) -> Tuple[File, Path]: ...
    @overload
    def add(
        self,
        parent: PathArg,
        type: Literal[ElementKind.ModernComment],
        props: Optional[_v.ModernCommentProps] = None,
        *,
        from_: None = None,
        index: Optional[int] = None,
        after: Optional[PathArg] = None,
        before: Optional[PathArg] = None,
    ) -> Tuple[File, Path]: ...
    @overload
    def add(
        self,
        parent: PathArg,
        type: Literal[ElementKind.Namedrange],
        props: Optional[_v.NamedrangeProps] = None,
        *,
        from_: None = None,
        index: Optional[int] = None,
        after: Optional[PathArg] = None,
        before: Optional[PathArg] = None,
    ) -> Tuple[File, Path]: ...
    @overload
    def add(
        self,
        parent: PathArg,
        type: Literal[ElementKind.Node],
        props: Optional[_v.NodeProps] = None,
        *,
        from_: None = None,
        index: Optional[int] = None,
        after: Optional[PathArg] = None,
        before: Optional[PathArg] = None,
    ) -> Tuple[File, Path]: ...
    @overload
    def add(
        self,
        parent: PathArg,
        type: Literal[ElementKind.Notes],
        props: Optional[_v.NotesProps] = None,
        *,
        from_: None = None,
        index: Optional[int] = None,
        after: Optional[PathArg] = None,
        before: Optional[PathArg] = None,
    ) -> Tuple[File, Path]: ...
    @overload
    def add(
        self,
        parent: PathArg,
        type: Literal[ElementKind.Num],
        props: Optional[_v.NumProps] = None,
        *,
        from_: None = None,
        index: Optional[int] = None,
        after: Optional[PathArg] = None,
        before: Optional[PathArg] = None,
    ) -> Tuple[File, Path]: ...
    @overload
    def add(
        self,
        parent: PathArg,
        type: Literal[ElementKind.Ole],
        props: Optional[_v.OleProps] = None,
        *,
        from_: None = None,
        index: Optional[int] = None,
        after: Optional[PathArg] = None,
        before: Optional[PathArg] = None,
    ) -> Tuple[File, Path]: ...
    @overload
    def add(
        self,
        parent: PathArg,
        type: Literal[ElementKind.Page],
        props: Optional[_v.PageProps] = None,
        *,
        from_: None = None,
        index: Optional[int] = None,
        after: Optional[PathArg] = None,
        before: Optional[PathArg] = None,
    ) -> Tuple[File, Path]: ...
    @overload
    def add(
        self,
        parent: PathArg,
        type: Literal[ElementKind.Paragraph],
        props: Optional[Union[_v.ParagraphProps, _v.RtfParagraphProps, _v.OdfParagraphProps]] = None,
        *,
        from_: None = None,
        index: Optional[int] = None,
        after: Optional[PathArg] = None,
        before: Optional[PathArg] = None,
    ) -> Tuple[File, Path]: ...
    @overload
    def add(
        self,
        parent: PathArg,
        type: Literal[ElementKind.PermEnd],
        props: Optional[_v.PermEndProps] = None,
        *,
        from_: None = None,
        index: Optional[int] = None,
        after: Optional[PathArg] = None,
        before: Optional[PathArg] = None,
    ) -> Tuple[File, Path]: ...
    @overload
    def add(
        self,
        parent: PathArg,
        type: Literal[ElementKind.PermStart],
        props: Optional[_v.PermStartProps] = None,
        *,
        from_: None = None,
        index: Optional[int] = None,
        after: Optional[PathArg] = None,
        before: Optional[PathArg] = None,
    ) -> Tuple[File, Path]: ...
    @overload
    def add(
        self,
        parent: PathArg,
        type: Literal[ElementKind.Picture],
        props: Optional[_v.PictureProps] = None,
        *,
        from_: None = None,
        index: Optional[int] = None,
        after: Optional[PathArg] = None,
        before: Optional[PathArg] = None,
    ) -> Tuple[File, Path]: ...
    @overload
    def add(
        self,
        parent: PathArg,
        type: Literal[ElementKind.Pivottable],
        props: Optional[_v.PivottableProps] = None,
        *,
        from_: None = None,
        index: Optional[int] = None,
        after: Optional[PathArg] = None,
        before: Optional[PathArg] = None,
    ) -> Tuple[File, Path]: ...
    @overload
    def add(
        self,
        parent: PathArg,
        type: Literal[ElementKind.Placeholder],
        props: Optional[_v.PlaceholderProps] = None,
        *,
        from_: None = None,
        index: Optional[int] = None,
        after: Optional[PathArg] = None,
        before: Optional[PathArg] = None,
    ) -> Tuple[File, Path]: ...
    @overload
    def add(
        self,
        parent: PathArg,
        type: Literal[ElementKind.Ptab],
        props: Optional[_v.PtabProps] = None,
        *,
        from_: None = None,
        index: Optional[int] = None,
        after: Optional[PathArg] = None,
        before: Optional[PathArg] = None,
    ) -> Tuple[File, Path]: ...
    @overload
    def add(
        self,
        parent: PathArg,
        type: Literal[ElementKind.Query],
        props: Optional[_v.QueryProps] = None,
        *,
        from_: None = None,
        index: Optional[int] = None,
        after: Optional[PathArg] = None,
        before: Optional[PathArg] = None,
    ) -> Tuple[File, Path]: ...
    @overload
    def add(
        self,
        parent: PathArg,
        type: Literal[ElementKind.Row],
        props: Optional[_v.RowProps] = None,
        *,
        from_: None = None,
        index: Optional[int] = None,
        after: Optional[PathArg] = None,
        before: Optional[PathArg] = None,
    ) -> Tuple[File, Path]: ...
    @overload
    def add(
        self,
        parent: PathArg,
        type: Literal[ElementKind.Rowbreak],
        props: Optional[_v.RowbreakProps] = None,
        *,
        from_: None = None,
        index: Optional[int] = None,
        after: Optional[PathArg] = None,
        before: Optional[PathArg] = None,
    ) -> Tuple[File, Path]: ...
    @overload
    def add(
        self,
        parent: PathArg,
        type: Literal[ElementKind.Run],
        props: Optional[Union[_v.RunProps, _v.PptxRunProps, _v.RtfRunProps, _v.OdfRunProps]] = None,
        *,
        from_: None = None,
        index: Optional[int] = None,
        after: Optional[PathArg] = None,
        before: Optional[PathArg] = None,
    ) -> Tuple[File, Path]: ...
    @overload
    def add(
        self,
        parent: PathArg,
        type: Literal[ElementKind.Sdt],
        props: Optional[_v.SdtProps] = None,
        *,
        from_: None = None,
        index: Optional[int] = None,
        after: Optional[PathArg] = None,
        before: Optional[PathArg] = None,
    ) -> Tuple[File, Path]: ...
    @overload
    def add(
        self,
        parent: PathArg,
        type: Literal[ElementKind.Section],
        props: Optional[_v.SectionProps] = None,
        *,
        from_: None = None,
        index: Optional[int] = None,
        after: Optional[PathArg] = None,
        before: Optional[PathArg] = None,
    ) -> Tuple[File, Path]: ...
    @overload
    def add(
        self,
        parent: PathArg,
        type: Literal[ElementKind.Series],
        props: Optional[_v.SeriesProps] = None,
        *,
        from_: None = None,
        index: Optional[int] = None,
        after: Optional[PathArg] = None,
        before: Optional[PathArg] = None,
    ) -> Tuple[File, Path]: ...
    @overload
    def add(
        self,
        parent: PathArg,
        type: Literal[ElementKind.Shape],
        props: Optional[_v.ShapeProps] = None,
        *,
        from_: None = None,
        index: Optional[int] = None,
        after: Optional[PathArg] = None,
        before: Optional[PathArg] = None,
    ) -> Tuple[File, Path]: ...
    @overload
    def add(
        self,
        parent: PathArg,
        type: Literal[ElementKind.Sheet],
        props: Optional[_v.SheetProps] = None,
        *,
        from_: None = None,
        index: Optional[int] = None,
        after: Optional[PathArg] = None,
        before: Optional[PathArg] = None,
    ) -> Tuple[File, Path]: ...
    @overload
    def add(
        self,
        parent: PathArg,
        type: Literal[ElementKind.Slicer],
        props: Optional[_v.SlicerProps] = None,
        *,
        from_: None = None,
        index: Optional[int] = None,
        after: Optional[PathArg] = None,
        before: Optional[PathArg] = None,
    ) -> Tuple[File, Path]: ...
    @overload
    def add(
        self,
        parent: PathArg,
        type: Literal[ElementKind.Slide],
        props: Optional[_v.SlideProps] = None,
        *,
        from_: None = None,
        index: Optional[int] = None,
        after: Optional[PathArg] = None,
        before: Optional[PathArg] = None,
    ) -> Tuple[File, Path]: ...
    @overload
    def add(
        self,
        parent: PathArg,
        type: Literal[ElementKind.Smartart],
        props: Optional[_v.SmartartProps] = None,
        *,
        from_: None = None,
        index: Optional[int] = None,
        after: Optional[PathArg] = None,
        before: Optional[PathArg] = None,
    ) -> Tuple[File, Path]: ...
    @overload
    def add(
        self,
        parent: PathArg,
        type: Literal[ElementKind.Sparkline],
        props: Optional[_v.SparklineProps] = None,
        *,
        from_: None = None,
        index: Optional[int] = None,
        after: Optional[PathArg] = None,
        before: Optional[PathArg] = None,
    ) -> Tuple[File, Path]: ...
    @overload
    def add(
        self,
        parent: PathArg,
        type: Literal[ElementKind.Style],
        props: Optional[Union[_v.StyleProps, _v.OdfStyleProps]] = None,
        *,
        from_: None = None,
        index: Optional[int] = None,
        after: Optional[PathArg] = None,
        before: Optional[PathArg] = None,
    ) -> Tuple[File, Path]: ...
    @overload
    def add(
        self,
        parent: PathArg,
        type: Literal[ElementKind.Tab],
        props: Optional[_v.TabProps] = None,
        *,
        from_: None = None,
        index: Optional[int] = None,
        after: Optional[PathArg] = None,
        before: Optional[PathArg] = None,
    ) -> Tuple[File, Path]: ...
    @overload
    def add(
        self,
        parent: PathArg,
        type: Literal[ElementKind.Table],
        props: Optional[_v.TableProps] = None,
        *,
        from_: None = None,
        index: Optional[int] = None,
        after: Optional[PathArg] = None,
        before: Optional[PathArg] = None,
    ) -> Tuple[File, Path]: ...
    @overload
    def add(
        self,
        parent: PathArg,
        type: Literal[ElementKind.Tc],
        props: Optional[_v.TcProps] = None,
        *,
        from_: None = None,
        index: Optional[int] = None,
        after: Optional[PathArg] = None,
        before: Optional[PathArg] = None,
    ) -> Tuple[File, Path]: ...
    @overload
    def add(
        self,
        parent: PathArg,
        type: Literal[ElementKind.Textbox],
        props: Optional[_v.TextboxProps] = None,
        *,
        from_: None = None,
        index: Optional[int] = None,
        after: Optional[PathArg] = None,
        before: Optional[PathArg] = None,
    ) -> Tuple[File, Path]: ...
    @overload
    def add(
        self,
        parent: PathArg,
        type: Literal[ElementKind.Toc],
        props: Optional[_v.TocProps] = None,
        *,
        from_: None = None,
        index: Optional[int] = None,
        after: Optional[PathArg] = None,
        before: Optional[PathArg] = None,
    ) -> Tuple[File, Path]: ...
    @overload
    def add(
        self,
        parent: PathArg,
        type: Literal[ElementKind.Tr],
        props: Optional[_v.TrProps] = None,
        *,
        from_: None = None,
        index: Optional[int] = None,
        after: Optional[PathArg] = None,
        before: Optional[PathArg] = None,
    ) -> Tuple[File, Path]: ...
    @overload
    def add(
        self,
        parent: PathArg,
        type: Literal[ElementKind.Video],
        props: Optional[_v.VideoProps] = None,
        *,
        from_: None = None,
        index: Optional[int] = None,
        after: Optional[PathArg] = None,
        before: Optional[PathArg] = None,
    ) -> Tuple[File, Path]: ...
    @overload
    def add(
        self,
        parent: PathArg,
        type: Literal[ElementKind.Watermark],
        props: Optional[_v.WatermarkProps] = None,
        *,
        from_: None = None,
        index: Optional[int] = None,
        after: Optional[PathArg] = None,
        before: Optional[PathArg] = None,
    ) -> Tuple[File, Path]: ...
    @overload
    def add(
        self,
        parent: PathArg,
        type: Literal[ElementKind.Zoom],
        props: Optional[_v.ZoomProps] = None,
        *,
        from_: None = None,
        index: Optional[int] = None,
        after: Optional[PathArg] = None,
        before: Optional[PathArg] = None,
    ) -> Tuple[File, Path]:
        """Add an element of kind ``type`` under ``parent``; return the new
        File and the new element's canonical path.

        ``props`` is the kind's own ``TypedDict`` from
        ``litchi_py.vocabulary``. Without ``index``, ``after`` or ``before``
        (at most one), the element is added after the parent's last child.

        Raises:
            As ``set``
        """
        ...
    # END GENERATED File.add
    def add_dynamic(
        self,
        parent: PathArg,
        type: ElementKind,
        props: Optional[Props] = None,
        *,
        index: Optional[int] = None,
        after: Optional[PathArg] = None,
        before: Optional[PathArg] = None,
    ) -> Tuple[File, Path]:
        """``add`` for a kind known only at run time: the same verb, with
        ``props`` typed as any element's properties (``Props``) instead of the
        kind's own ``TypedDict``. Prefer ``add`` with a literal kind, which
        the type checkers verify per kind."""
        ...
    def remove(self, target: TargetArg) -> File:
        """Remove the element(s) ``target`` names; return the new File."""
        ...
    def move(
        self,
        path: PathArg,
        to: Optional[PathArg] = None,
        *,
        index: Optional[int] = None,
        after: Optional[PathArg] = None,
        before: Optional[PathArg] = None,
    ) -> File:
        """Move the element at ``path``; return the new File.

        Without ``to``, the element stays under its parent and ``index``,
        ``after`` or ``before`` (at most one) says where it goes; without any
        of them it goes last. With ``to``, it moves under that parent, last
        or at ``index``. Positions count after the element is taken out.
        """
        ...
    def swap(self, path: PathArg, path2: PathArg) -> File:
        """Swap the elements at ``path`` and ``path2``; return the new File."""
        ...
    @overload
    def edit(self, fn: None = None) -> Edit: ...
    @overload
    def edit(self, fn: Callable[[Edit], _T]) -> Commit[_T]:
        """Start a transaction, or run ``fn`` in one. Changes to PPT chart
        content emit a UserWarning at commit.

        Without ``fn``, return an Edit: use it as a context manager (it
        commits when the block ends normally) or call its ``commit()``.
        With ``fn``, call ``fn(edit)`` and commit: the operations apply
        together or not at all, and the Commit's ``value`` is what ``fn``
        returned. If ``fn`` raises, nothing is committed and the exception
        propagates.
        """
        ...
    def batch(
        self, items: Union[Sequence[BatchItem], str, bytes], *, mode: BatchMode = ...
    ) -> Commit[None]:
        """Run OfficeCLI batch items (``BatchItem`` dicts, or JSON text holding
        the array); return the Commit, with one ``ItemResult`` per item.

        ``mode`` is ``BatchMode.Atomic`` by default: the first failure
        raises, with the item's index as ``item``, and nothing changes. With
        ``BatchMode.BestEffort`` a failed item is skipped and reported.

        Raises:
            PropertyError: (a ValueError) If an item is malformed
                ("corrupt_batch")
            LitchiError: The first failed item's error in atomic mode, and in
                either mode a protection, I/O or resource-limit failure
        """
        ...
    def apply(self, item: BatchItem) -> Commit[None]:
        """Run one item atomically and emit its warnings as UserWarning."""
        ...
    def import_csv(
        self,
        target: PathArg,
        data: Union[bytes, str],
        *,
        delimiter: Optional[str] = None,
        quote: Optional[str] = ...,
        header: bool = False,
        encoding: CsvEncoding = ...,
        infer: bool = True,
        formulas: bool = False,
        max_cells: Optional[int] = None,
        max_bytes: Optional[int] = None,
    ) -> Commit[ImportSummary]:
        """Import CSV or TSV text into a worksheet ("/Sheet1", origin A1, or
        an origin cell "/Sheet1/B2"); return the Commit.

        ``delimiter`` is one ASCII character ("\\t" or "tab" for a tab; by
        default the data's "sep=" line, else ","); ``quote`` is the quote
        character (default '"'), or None to read fields verbatim;
        ``encoding`` defaults to ``CsvEncoding.Auto``. Numbers, ISO dates and
        TRUE/FALSE are inferred unless ``infer`` is False; fields starting
        with "=" become formulas only with ``formulas``.

        Raises:
            PathError: (a LookupError) If the target does not resolve
            PropertyError: (a ValueError) If the text is malformed, an option
                is invalid or a field is too long
            UnsupportedError: (a ValueError) If the format has no worksheets
            LitchiError: If a limit is exceeded ("limit_exceeded")
        """
        ...
    def merge(
        self,
        data: Union[Mapping[str, JsonInput], str, bytes],
        *,
        missing: MissingPolicy = ...,
        fields: bool = True,
        max_replacements: Optional[int] = None,
        max_bytes: Optional[int] = None,
    ) -> Commit[MergeSummary]:
        """Fill this template's ``{{key}}`` placeholders (and, for DOCX, its
        Word ``MERGEFIELD`` fields) from one record: a mapping of JSON values
        (nested members are also reachable as "a.b" and "a[0]" keys) or a
        JSON object as str or bytes. ``missing`` defaults to
        ``MissingPolicy.Keep``.

        Raises:
            PropertyError: (a ValueError) If the data is not one JSON object,
                an option is invalid, or a value holds a character the
                document cannot store
            UnsupportedError: (a ValueError) If the format has no merge
                adapter
            LitchiError: If a limit is exceeded ("limit_exceeded")
        """
        ...
    def refresh(
        self,
        *,
        clock: Union[None, str, datetime.date] = None,
        write_cache: bool = False,
        page_numbers: PageNumbers = ...,
        mark_dirty: bool = True,
        max_changes: Optional[int] = None,
        max_bytes: Optional[int] = None,
    ) -> Commit[RefreshSummary]:
        """Recompute the document's derived field results; return the Commit.

        ``clock`` is "YYYY-MM-DD[THH:MM[:SS]]", a ``datetime.datetime`` (its
        wall time) or a ``datetime.date``; without it date fields keep their
        cached result (the system clock is never read). ``page_numbers``
        defaults to ``PageNumbers.Keep``.

        Raises:
            PropertyError: (a ValueError) If the clock or an option is invalid
            UnsupportedError: (a ValueError) If the format has no refresh
            LitchiError: If page numbers are required but unknown
                ("refresh_failed") or a limit is exceeded ("limit_exceeded")
        """
        ...
    def evaluate(self, path: PathArg, *, recalculate: bool = False) -> Evaluated:
        """Evaluate one workbook cell: a value cell's value, a formula's
        cached result, or (without a cache, or with ``recalculate``) its
        computed result. The file is unchanged."""
        ...
    def recalculate(self) -> Recalculation:
        """Recalculate every formula and compare each result with its cached
        value. The file is unchanged."""
        ...
    def save(
        self,
        path: Optional[StrPath] = None,
        *,
        overwrite: bool = True,
        xlsx_xml_attribute_limit: Optional[int] = None,
        new_password: Optional[str] = None,
        remove_password: bool = False,
    ) -> int:
        """Save the File atomically, in its own format, to the path it was
        opened from or to ``path``; return the bytes written.

        Raises:
            IoError: (an OSError) If the File has no path ("file_required"),
                the destination exists and overwrite is False
                ("file_exists"), the source changed, or writing fails
            ProtectedError: (a ValueError) If the File is encrypted and
                locked, or saving would remove its encryption
            UnsupportedError: (a ValueError) If the format cannot be saved
            PropertyError: (a ValueError) If path names another format's
                extension
        """
        ...
    def save_as(
        self,
        path: StrPath,
        *,
        overwrite: bool = True,
        xlsx_xml_attribute_limit: Optional[int] = None,
        new_password: Optional[str] = None,
        remove_password: bool = False,
    ) -> int:
        """Save the File atomically to ``path``; the File keeps the path it
        was opened from."""
        ...
    def to_bytes(self) -> bytes:
        """The File's bytes, in its own format."""
        ...
    @overload
    def convert_to(
        self,
        target: FileFormat,
        *,
        on_loss: OnLoss = OnLoss.Degrade,
        verify_output: bool = True,
        max_input_bytes: Optional[int] = None,
        max_output_bytes: Optional[int] = None,
        max_findings: Optional[int] = None,
        max_xml_attributes: Optional[int] = None,
        upgrade_biff8: bool = False,
    ) -> Converted:
        ...
    @overload
    def convert_to(
        self,
        target: str,
        *,
        on_loss: OnLoss = OnLoss.Degrade,
        verify_output: bool = True,
        max_input_bytes: Optional[int] = None,
        max_output_bytes: Optional[int] = None,
        max_findings: Optional[int] = None,
        max_xml_attributes: Optional[int] = None,
        upgrade_biff8: bool = False,
    ) -> Converted:
        """Convert to a format member, name or extension with a typed fidelity report."""
        ...
    def export(
        self,
        path: StrPath,
        *,
        on_loss: OnLoss = OnLoss.Degrade,
        verify_output: bool = True,
        max_input_bytes: Optional[int] = None,
        max_output_bytes: Optional[int] = None,
        max_findings: Optional[int] = None,
        max_xml_attributes: Optional[int] = None,
        upgrade_biff8: bool = False,
    ) -> Exported:
        """Convert and atomically publish this snapshot by destination extension."""
        ...
    def dump(self, *, strict: bool = False) -> List[BatchItem]:
        """The document as an OfficeCLI v2 batch that ``batch`` replays onto
        ``create(format)`` to rebuild it. The leading ``meta`` item declares
        ``dumpVersion`` 2 and can include ``docFonts`` for binary Word fonts.
        Content the write verbs cannot rebuild is skipped, or with
        ``strict`` raises UnsupportedError
        ("unsupported_element")."""
        ...
    def parts(self) -> List[PartInfo]:
        """The package parts in name order.

        Raises:
            UnsupportedError: (a ValueError) If the format has no package parts
        """
        ...
    def raw(self, part: str) -> bytes:
        """One package part's bytes, as the File would publish them; ``part``
        is a part name ("/word/document.xml") or alias ("/document",
        "/styles", "/slide[1]", "/Sheet1", "/content").

        Raises:
            PathError: (a LookupError) If there is no such part
        """
        ...
    @overload
    def add_part(
        self,
        parent: PathArg,
        type: PartType,
        *,
        content_type: None = None,
        relationship: None = None,
        data: None = None,
        name: Optional[str] = None,
    ) -> Commit[AddedPart]: ...
    @overload
    def add_part(
        self,
        parent: PathArg,
        type: None = None,
        *,
        content_type: str,
        relationship: str,
        data: bytes,
        name: str,
    ) -> Commit[AddedPart]:
        """Add a package part with a relationship from ``parent`` ("/" relates
        it from the package): an empty part of ``type``, or a custom part
        with its ``content_type``, ``relationship`` type, ``data`` and
        ``name``. The Commit has no patch.

        Raises:
            PathError: (a LookupError) If the parent does not resolve
            PropertyError: (a ValueError) If an argument is missing
            UnsupportedError: (a ValueError) Outside DOCX, XLSX, PPTX and XLSB
            ProtectedError: (a ValueError) If the File is signed or encrypted
        """
        ...
    def raw_set(
        self, part: str, xpath: str, action: RawAction, xml: Optional[str] = None
    ) -> Commit[RawSetResult]:
        """Edit one part's XML at every element ``xpath`` matches
        (``RawAction.SetAttr`` takes "name=value" as ``xml``). The Commit has
        no patch.

        Raises:
            PathError: (a LookupError) If the part does not resolve, the
                XPath is malformed ("invalid_xpath") or matches nothing
                ("zero_matches")
            PropertyError: (a ValueError) If the fragment is invalid
        """
        ...
    def validate(self) -> Validation:
        """Check the package structure, read-only."""
        ...
    def unlock(self, password: str) -> File:
        """Return an unlocked File. OOXML edits and saves retain the password."""
        ...
    def unsign(self) -> File:
        """A File that may edit this signed document: its first write removes
        the signature. A File that is not signed is returned as it is."""
        ...
    def close(self) -> None:
        """Close the file. Reads raise IoError ("file_required") afterwards;
        closing again does nothing."""
        ...
    def __enter__(self) -> File: ...
    def __exit__(
        self,
        exc_type: Optional[Type[BaseException]],
        exc_value: Optional[BaseException],
        traceback: Optional[TracebackType],
    ) -> None: ...

@final
class Commit(Generic[_T]):
    """The result of a write verb that commits: the new File and what the
    change did. ``value`` is the verb's own result, typed by ``T``: what
    ``edit``'s callable returned, the summary of ``import_csv``, ``merge``
    and ``refresh``, the ``AddedPart`` or ``RawSetResult`` of the raw verbs,
    and None for ``batch``, ``apply`` and ``Edit.commit``."""

    def __class_getitem__(cls, key: object) -> GenericAlias: ...
    @property
    def file(self) -> File:
        """The new File; the File the change started from is unchanged."""
        ...
    @property
    def changed(self) -> bool:
        """Whether the document changed."""
        ...
    @property
    def operations(self) -> int:
        """How many operations succeeded."""
        ...
    @property
    def results(self) -> Optional[List[ItemResult]]:
        """One ``ItemResult`` per batch item, in input order; None for the
        other verbs."""
        ...
    @property
    def value(self) -> _T:
        """The verb's own result."""
        ...
    @property
    def patch(self) -> Optional[Patch]:
        """The change's reversible Patch; None for ``add_part`` and
        ``raw_set``, which are not transaction steps."""
        ...

@final
class Patch:
    """The reversible record of one change: ``Commit.patch``. ``apply(file)``
    replays it; ``inverse()`` is the Patch that undoes it. A Patch lives only
    in this process."""

    def is_noop(self) -> bool:
        """Whether the change kept the document as it was."""
        ...
    def inverse(self) -> Patch:
        """The Patch that undoes this one."""
        ...
    def apply(self, file: File) -> File:
        """Replay the change on ``file`` and return the changed File.

        Raises:
            LitchiError: A typed patch-conflict, protection or source failure
        """
        ...

@final
class Edit:
    """A transaction: operations that apply together or not at all.

    ``File.edit()`` returns one; use it as a context manager or call
    ``commit()``. ``set``, ``remove``, ``move`` and ``swap`` are staged;
    ``add`` and the reads first run what is staged. An error of a staged
    operation is raised by the call that runs it, with the operation's
    zero-based index as ``item``; the first failure ends the transaction.
    """

    def set(self, target: TargetArg, props: Props) -> None:
        """Stage setting ``props`` on the element(s) ``target`` names."""
        ...
    # BEGIN GENERATED Edit.add
    @overload
    def add(
        self,
        parent: PathArg,
        type: None = None,
        props: Optional[Props] = None,
        *,
        from_: PathArg,
        index: Optional[int] = None,
        after: Optional[PathArg] = None,
        before: Optional[PathArg] = None,
    ) -> Path: ...
    @overload
    def add(
        self,
        parent: PathArg,
        type: Literal[ElementKind.AbstractNum],
        props: Optional[_v.AbstractNumProps] = None,
        *,
        from_: None = None,
        index: Optional[int] = None,
        after: Optional[PathArg] = None,
        before: Optional[PathArg] = None,
    ) -> Path: ...
    @overload
    def add(
        self,
        parent: PathArg,
        type: Literal[ElementKind.Animation],
        props: Optional[_v.AnimationProps] = None,
        *,
        from_: None = None,
        index: Optional[int] = None,
        after: Optional[PathArg] = None,
        before: Optional[PathArg] = None,
    ) -> Path: ...
    @overload
    def add(
        self,
        parent: PathArg,
        type: Literal[ElementKind.Audio],
        props: Optional[_v.AudioProps] = None,
        *,
        from_: None = None,
        index: Optional[int] = None,
        after: Optional[PathArg] = None,
        before: Optional[PathArg] = None,
    ) -> Path: ...
    @overload
    def add(
        self,
        parent: PathArg,
        type: Literal[ElementKind.Autofilter],
        props: Optional[_v.AutofilterProps] = None,
        *,
        from_: None = None,
        index: Optional[int] = None,
        after: Optional[PathArg] = None,
        before: Optional[PathArg] = None,
    ) -> Path: ...
    @overload
    def add(
        self,
        parent: PathArg,
        type: Literal[ElementKind.Axis],
        props: Optional[_v.AxisProps] = None,
        *,
        from_: None = None,
        index: Optional[int] = None,
        after: Optional[PathArg] = None,
        before: Optional[PathArg] = None,
    ) -> Path: ...
    @overload
    def add(
        self,
        parent: PathArg,
        type: Literal[ElementKind.Bookmark],
        props: Optional[_v.BookmarkProps] = None,
        *,
        from_: None = None,
        index: Optional[int] = None,
        after: Optional[PathArg] = None,
        before: Optional[PathArg] = None,
    ) -> Path: ...
    @overload
    def add(
        self,
        parent: PathArg,
        type: Literal[ElementKind.BookmarkEnd],
        props: Optional[_v.BookmarkEndProps] = None,
        *,
        from_: None = None,
        index: Optional[int] = None,
        after: Optional[PathArg] = None,
        before: Optional[PathArg] = None,
    ) -> Path: ...
    @overload
    def add(
        self,
        parent: PathArg,
        type: Literal[ElementKind.Break],
        props: Optional[_v.BreakProps] = None,
        *,
        from_: None = None,
        index: Optional[int] = None,
        after: Optional[PathArg] = None,
        before: Optional[PathArg] = None,
    ) -> Path: ...
    @overload
    def add(
        self,
        parent: PathArg,
        type: Literal[ElementKind.Cell],
        props: Optional[Union[_v.CellProps, _v.DocxCellProps, _v.OdfCellProps]] = None,
        *,
        from_: None = None,
        index: Optional[int] = None,
        after: Optional[PathArg] = None,
        before: Optional[PathArg] = None,
    ) -> Path: ...
    @overload
    def add(
        self,
        parent: PathArg,
        type: Literal[ElementKind.Chart],
        props: Optional[_v.ChartProps] = None,
        *,
        from_: None = None,
        index: Optional[int] = None,
        after: Optional[PathArg] = None,
        before: Optional[PathArg] = None,
    ) -> Path: ...
    @overload
    def add(
        self,
        parent: PathArg,
        type: Literal[ElementKind.Col],
        props: Optional[_v.ColProps] = None,
        *,
        from_: None = None,
        index: Optional[int] = None,
        after: Optional[PathArg] = None,
        before: Optional[PathArg] = None,
    ) -> Path: ...
    @overload
    def add(
        self,
        parent: PathArg,
        type: Literal[ElementKind.Colbreak],
        props: Optional[_v.ColbreakProps] = None,
        *,
        from_: None = None,
        index: Optional[int] = None,
        after: Optional[PathArg] = None,
        before: Optional[PathArg] = None,
    ) -> Path: ...
    @overload
    def add(
        self,
        parent: PathArg,
        type: Literal[ElementKind.Column],
        props: Optional[_v.ColumnProps] = None,
        *,
        from_: None = None,
        index: Optional[int] = None,
        after: Optional[PathArg] = None,
        before: Optional[PathArg] = None,
    ) -> Path: ...
    @overload
    def add(
        self,
        parent: PathArg,
        type: Literal[ElementKind.Comment],
        props: Optional[_v.CommentProps] = None,
        *,
        from_: None = None,
        index: Optional[int] = None,
        after: Optional[PathArg] = None,
        before: Optional[PathArg] = None,
    ) -> Path: ...
    @overload
    def add(
        self,
        parent: PathArg,
        type: Literal[ElementKind.ConditionalFormatting],
        props: Optional[_v.ConditionalFormattingProps] = None,
        *,
        from_: None = None,
        index: Optional[int] = None,
        after: Optional[PathArg] = None,
        before: Optional[PathArg] = None,
    ) -> Path: ...
    @overload
    def add(
        self,
        parent: PathArg,
        type: Literal[ElementKind.Connector],
        props: Optional[_v.ConnectorProps] = None,
        *,
        from_: None = None,
        index: Optional[int] = None,
        after: Optional[PathArg] = None,
        before: Optional[PathArg] = None,
    ) -> Path: ...
    @overload
    def add(
        self,
        parent: PathArg,
        type: Literal[ElementKind.DataValidation],
        props: Optional[_v.DataValidationProps] = None,
        *,
        from_: None = None,
        index: Optional[int] = None,
        after: Optional[PathArg] = None,
        before: Optional[PathArg] = None,
    ) -> Path: ...
    @overload
    def add(
        self,
        parent: PathArg,
        type: Literal[ElementKind.Element],
        props: Optional[_v.ElementProps] = None,
        *,
        from_: None = None,
        index: Optional[int] = None,
        after: Optional[PathArg] = None,
        before: Optional[PathArg] = None,
    ) -> Path: ...
    @overload
    def add(
        self,
        parent: PathArg,
        type: Literal[ElementKind.Endnote],
        props: Optional[_v.EndnoteProps] = None,
        *,
        from_: None = None,
        index: Optional[int] = None,
        after: Optional[PathArg] = None,
        before: Optional[PathArg] = None,
    ) -> Path: ...
    @overload
    def add(
        self,
        parent: PathArg,
        type: Literal[ElementKind.Equation],
        props: Optional[_v.EquationProps] = None,
        *,
        from_: None = None,
        index: Optional[int] = None,
        after: Optional[PathArg] = None,
        before: Optional[PathArg] = None,
    ) -> Path: ...
    @overload
    def add(
        self,
        parent: PathArg,
        type: Literal[ElementKind.Field],
        props: Optional[_v.FieldProps] = None,
        *,
        from_: None = None,
        index: Optional[int] = None,
        after: Optional[PathArg] = None,
        before: Optional[PathArg] = None,
    ) -> Path: ...
    @overload
    def add(
        self,
        parent: PathArg,
        type: Literal[ElementKind.Footer],
        props: Optional[_v.FooterProps] = None,
        *,
        from_: None = None,
        index: Optional[int] = None,
        after: Optional[PathArg] = None,
        before: Optional[PathArg] = None,
    ) -> Path: ...
    @overload
    def add(
        self,
        parent: PathArg,
        type: Literal[ElementKind.Footnote],
        props: Optional[_v.FootnoteProps] = None,
        *,
        from_: None = None,
        index: Optional[int] = None,
        after: Optional[PathArg] = None,
        before: Optional[PathArg] = None,
    ) -> Path: ...
    @overload
    def add(
        self,
        parent: PathArg,
        type: Literal[ElementKind.Formfield],
        props: Optional[_v.FormfieldProps] = None,
        *,
        from_: None = None,
        index: Optional[int] = None,
        after: Optional[PathArg] = None,
        before: Optional[PathArg] = None,
    ) -> Path: ...
    @overload
    def add(
        self,
        parent: PathArg,
        type: Literal[ElementKind.Group],
        props: Optional[_v.GroupProps] = None,
        *,
        from_: None = None,
        index: Optional[int] = None,
        after: Optional[PathArg] = None,
        before: Optional[PathArg] = None,
    ) -> Path: ...
    @overload
    def add(
        self,
        parent: PathArg,
        type: Literal[ElementKind.Header],
        props: Optional[_v.HeaderProps] = None,
        *,
        from_: None = None,
        index: Optional[int] = None,
        after: Optional[PathArg] = None,
        before: Optional[PathArg] = None,
    ) -> Path: ...
    @overload
    def add(
        self,
        parent: PathArg,
        type: Literal[ElementKind.Heading],
        props: Optional[_v.HeadingProps] = None,
        *,
        from_: None = None,
        index: Optional[int] = None,
        after: Optional[PathArg] = None,
        before: Optional[PathArg] = None,
    ) -> Path: ...
    @overload
    def add(
        self,
        parent: PathArg,
        type: Literal[ElementKind.Hyperlink],
        props: Optional[_v.HyperlinkProps] = None,
        *,
        from_: None = None,
        index: Optional[int] = None,
        after: Optional[PathArg] = None,
        before: Optional[PathArg] = None,
    ) -> Path: ...
    @overload
    def add(
        self,
        parent: PathArg,
        type: Literal[ElementKind.Legend],
        props: Optional[_v.LegendProps] = None,
        *,
        from_: None = None,
        index: Optional[int] = None,
        after: Optional[PathArg] = None,
        before: Optional[PathArg] = None,
    ) -> Path: ...
    @overload
    def add(
        self,
        parent: PathArg,
        type: Literal[ElementKind.Level],
        props: Optional[_v.LevelProps] = None,
        *,
        from_: None = None,
        index: Optional[int] = None,
        after: Optional[PathArg] = None,
        before: Optional[PathArg] = None,
    ) -> Path: ...
    @overload
    def add(
        self,
        parent: PathArg,
        type: Literal[ElementKind.Linebreak],
        props: Optional[_v.LinebreakProps] = None,
        *,
        from_: None = None,
        index: Optional[int] = None,
        after: Optional[PathArg] = None,
        before: Optional[PathArg] = None,
    ) -> Path: ...
    @overload
    def add(
        self,
        parent: PathArg,
        type: Literal[ElementKind.List],
        props: Optional[_v.ListProps] = None,
        *,
        from_: None = None,
        index: Optional[int] = None,
        after: Optional[PathArg] = None,
        before: Optional[PathArg] = None,
    ) -> Path: ...
    @overload
    def add(
        self,
        parent: PathArg,
        type: Literal[ElementKind.ListItem],
        props: Optional[_v.ListItemProps] = None,
        *,
        from_: None = None,
        index: Optional[int] = None,
        after: Optional[PathArg] = None,
        before: Optional[PathArg] = None,
    ) -> Path: ...
    @overload
    def add(
        self,
        parent: PathArg,
        type: Literal[ElementKind.Media],
        props: Optional[_v.MediaProps] = None,
        *,
        from_: None = None,
        index: Optional[int] = None,
        after: Optional[PathArg] = None,
        before: Optional[PathArg] = None,
    ) -> Path: ...
    @overload
    def add(
        self,
        parent: PathArg,
        type: Literal[ElementKind.MergeCell],
        props: Optional[_v.MergeCellProps] = None,
        *,
        from_: None = None,
        index: Optional[int] = None,
        after: Optional[PathArg] = None,
        before: Optional[PathArg] = None,
    ) -> Path: ...
    @overload
    def add(
        self,
        parent: PathArg,
        type: Literal[ElementKind.Model3d],
        props: Optional[_v.Model3dProps] = None,
        *,
        from_: None = None,
        index: Optional[int] = None,
        after: Optional[PathArg] = None,
        before: Optional[PathArg] = None,
    ) -> Path: ...
    @overload
    def add(
        self,
        parent: PathArg,
        type: Literal[ElementKind.ModernComment],
        props: Optional[_v.ModernCommentProps] = None,
        *,
        from_: None = None,
        index: Optional[int] = None,
        after: Optional[PathArg] = None,
        before: Optional[PathArg] = None,
    ) -> Path: ...
    @overload
    def add(
        self,
        parent: PathArg,
        type: Literal[ElementKind.Namedrange],
        props: Optional[_v.NamedrangeProps] = None,
        *,
        from_: None = None,
        index: Optional[int] = None,
        after: Optional[PathArg] = None,
        before: Optional[PathArg] = None,
    ) -> Path: ...
    @overload
    def add(
        self,
        parent: PathArg,
        type: Literal[ElementKind.Node],
        props: Optional[_v.NodeProps] = None,
        *,
        from_: None = None,
        index: Optional[int] = None,
        after: Optional[PathArg] = None,
        before: Optional[PathArg] = None,
    ) -> Path: ...
    @overload
    def add(
        self,
        parent: PathArg,
        type: Literal[ElementKind.Notes],
        props: Optional[_v.NotesProps] = None,
        *,
        from_: None = None,
        index: Optional[int] = None,
        after: Optional[PathArg] = None,
        before: Optional[PathArg] = None,
    ) -> Path: ...
    @overload
    def add(
        self,
        parent: PathArg,
        type: Literal[ElementKind.Num],
        props: Optional[_v.NumProps] = None,
        *,
        from_: None = None,
        index: Optional[int] = None,
        after: Optional[PathArg] = None,
        before: Optional[PathArg] = None,
    ) -> Path: ...
    @overload
    def add(
        self,
        parent: PathArg,
        type: Literal[ElementKind.Ole],
        props: Optional[_v.OleProps] = None,
        *,
        from_: None = None,
        index: Optional[int] = None,
        after: Optional[PathArg] = None,
        before: Optional[PathArg] = None,
    ) -> Path: ...
    @overload
    def add(
        self,
        parent: PathArg,
        type: Literal[ElementKind.Page],
        props: Optional[_v.PageProps] = None,
        *,
        from_: None = None,
        index: Optional[int] = None,
        after: Optional[PathArg] = None,
        before: Optional[PathArg] = None,
    ) -> Path: ...
    @overload
    def add(
        self,
        parent: PathArg,
        type: Literal[ElementKind.Paragraph],
        props: Optional[Union[_v.ParagraphProps, _v.RtfParagraphProps, _v.OdfParagraphProps]] = None,
        *,
        from_: None = None,
        index: Optional[int] = None,
        after: Optional[PathArg] = None,
        before: Optional[PathArg] = None,
    ) -> Path: ...
    @overload
    def add(
        self,
        parent: PathArg,
        type: Literal[ElementKind.PermEnd],
        props: Optional[_v.PermEndProps] = None,
        *,
        from_: None = None,
        index: Optional[int] = None,
        after: Optional[PathArg] = None,
        before: Optional[PathArg] = None,
    ) -> Path: ...
    @overload
    def add(
        self,
        parent: PathArg,
        type: Literal[ElementKind.PermStart],
        props: Optional[_v.PermStartProps] = None,
        *,
        from_: None = None,
        index: Optional[int] = None,
        after: Optional[PathArg] = None,
        before: Optional[PathArg] = None,
    ) -> Path: ...
    @overload
    def add(
        self,
        parent: PathArg,
        type: Literal[ElementKind.Picture],
        props: Optional[_v.PictureProps] = None,
        *,
        from_: None = None,
        index: Optional[int] = None,
        after: Optional[PathArg] = None,
        before: Optional[PathArg] = None,
    ) -> Path: ...
    @overload
    def add(
        self,
        parent: PathArg,
        type: Literal[ElementKind.Pivottable],
        props: Optional[_v.PivottableProps] = None,
        *,
        from_: None = None,
        index: Optional[int] = None,
        after: Optional[PathArg] = None,
        before: Optional[PathArg] = None,
    ) -> Path: ...
    @overload
    def add(
        self,
        parent: PathArg,
        type: Literal[ElementKind.Placeholder],
        props: Optional[_v.PlaceholderProps] = None,
        *,
        from_: None = None,
        index: Optional[int] = None,
        after: Optional[PathArg] = None,
        before: Optional[PathArg] = None,
    ) -> Path: ...
    @overload
    def add(
        self,
        parent: PathArg,
        type: Literal[ElementKind.Ptab],
        props: Optional[_v.PtabProps] = None,
        *,
        from_: None = None,
        index: Optional[int] = None,
        after: Optional[PathArg] = None,
        before: Optional[PathArg] = None,
    ) -> Path: ...
    @overload
    def add(
        self,
        parent: PathArg,
        type: Literal[ElementKind.Query],
        props: Optional[_v.QueryProps] = None,
        *,
        from_: None = None,
        index: Optional[int] = None,
        after: Optional[PathArg] = None,
        before: Optional[PathArg] = None,
    ) -> Path: ...
    @overload
    def add(
        self,
        parent: PathArg,
        type: Literal[ElementKind.Row],
        props: Optional[_v.RowProps] = None,
        *,
        from_: None = None,
        index: Optional[int] = None,
        after: Optional[PathArg] = None,
        before: Optional[PathArg] = None,
    ) -> Path: ...
    @overload
    def add(
        self,
        parent: PathArg,
        type: Literal[ElementKind.Rowbreak],
        props: Optional[_v.RowbreakProps] = None,
        *,
        from_: None = None,
        index: Optional[int] = None,
        after: Optional[PathArg] = None,
        before: Optional[PathArg] = None,
    ) -> Path: ...
    @overload
    def add(
        self,
        parent: PathArg,
        type: Literal[ElementKind.Run],
        props: Optional[Union[_v.RunProps, _v.PptxRunProps, _v.RtfRunProps, _v.OdfRunProps]] = None,
        *,
        from_: None = None,
        index: Optional[int] = None,
        after: Optional[PathArg] = None,
        before: Optional[PathArg] = None,
    ) -> Path: ...
    @overload
    def add(
        self,
        parent: PathArg,
        type: Literal[ElementKind.Sdt],
        props: Optional[_v.SdtProps] = None,
        *,
        from_: None = None,
        index: Optional[int] = None,
        after: Optional[PathArg] = None,
        before: Optional[PathArg] = None,
    ) -> Path: ...
    @overload
    def add(
        self,
        parent: PathArg,
        type: Literal[ElementKind.Section],
        props: Optional[_v.SectionProps] = None,
        *,
        from_: None = None,
        index: Optional[int] = None,
        after: Optional[PathArg] = None,
        before: Optional[PathArg] = None,
    ) -> Path: ...
    @overload
    def add(
        self,
        parent: PathArg,
        type: Literal[ElementKind.Series],
        props: Optional[_v.SeriesProps] = None,
        *,
        from_: None = None,
        index: Optional[int] = None,
        after: Optional[PathArg] = None,
        before: Optional[PathArg] = None,
    ) -> Path: ...
    @overload
    def add(
        self,
        parent: PathArg,
        type: Literal[ElementKind.Shape],
        props: Optional[_v.ShapeProps] = None,
        *,
        from_: None = None,
        index: Optional[int] = None,
        after: Optional[PathArg] = None,
        before: Optional[PathArg] = None,
    ) -> Path: ...
    @overload
    def add(
        self,
        parent: PathArg,
        type: Literal[ElementKind.Sheet],
        props: Optional[_v.SheetProps] = None,
        *,
        from_: None = None,
        index: Optional[int] = None,
        after: Optional[PathArg] = None,
        before: Optional[PathArg] = None,
    ) -> Path: ...
    @overload
    def add(
        self,
        parent: PathArg,
        type: Literal[ElementKind.Slicer],
        props: Optional[_v.SlicerProps] = None,
        *,
        from_: None = None,
        index: Optional[int] = None,
        after: Optional[PathArg] = None,
        before: Optional[PathArg] = None,
    ) -> Path: ...
    @overload
    def add(
        self,
        parent: PathArg,
        type: Literal[ElementKind.Slide],
        props: Optional[_v.SlideProps] = None,
        *,
        from_: None = None,
        index: Optional[int] = None,
        after: Optional[PathArg] = None,
        before: Optional[PathArg] = None,
    ) -> Path: ...
    @overload
    def add(
        self,
        parent: PathArg,
        type: Literal[ElementKind.Smartart],
        props: Optional[_v.SmartartProps] = None,
        *,
        from_: None = None,
        index: Optional[int] = None,
        after: Optional[PathArg] = None,
        before: Optional[PathArg] = None,
    ) -> Path: ...
    @overload
    def add(
        self,
        parent: PathArg,
        type: Literal[ElementKind.Sparkline],
        props: Optional[_v.SparklineProps] = None,
        *,
        from_: None = None,
        index: Optional[int] = None,
        after: Optional[PathArg] = None,
        before: Optional[PathArg] = None,
    ) -> Path: ...
    @overload
    def add(
        self,
        parent: PathArg,
        type: Literal[ElementKind.Style],
        props: Optional[Union[_v.StyleProps, _v.OdfStyleProps]] = None,
        *,
        from_: None = None,
        index: Optional[int] = None,
        after: Optional[PathArg] = None,
        before: Optional[PathArg] = None,
    ) -> Path: ...
    @overload
    def add(
        self,
        parent: PathArg,
        type: Literal[ElementKind.Tab],
        props: Optional[_v.TabProps] = None,
        *,
        from_: None = None,
        index: Optional[int] = None,
        after: Optional[PathArg] = None,
        before: Optional[PathArg] = None,
    ) -> Path: ...
    @overload
    def add(
        self,
        parent: PathArg,
        type: Literal[ElementKind.Table],
        props: Optional[_v.TableProps] = None,
        *,
        from_: None = None,
        index: Optional[int] = None,
        after: Optional[PathArg] = None,
        before: Optional[PathArg] = None,
    ) -> Path: ...
    @overload
    def add(
        self,
        parent: PathArg,
        type: Literal[ElementKind.Tc],
        props: Optional[_v.TcProps] = None,
        *,
        from_: None = None,
        index: Optional[int] = None,
        after: Optional[PathArg] = None,
        before: Optional[PathArg] = None,
    ) -> Path: ...
    @overload
    def add(
        self,
        parent: PathArg,
        type: Literal[ElementKind.Textbox],
        props: Optional[_v.TextboxProps] = None,
        *,
        from_: None = None,
        index: Optional[int] = None,
        after: Optional[PathArg] = None,
        before: Optional[PathArg] = None,
    ) -> Path: ...
    @overload
    def add(
        self,
        parent: PathArg,
        type: Literal[ElementKind.Toc],
        props: Optional[_v.TocProps] = None,
        *,
        from_: None = None,
        index: Optional[int] = None,
        after: Optional[PathArg] = None,
        before: Optional[PathArg] = None,
    ) -> Path: ...
    @overload
    def add(
        self,
        parent: PathArg,
        type: Literal[ElementKind.Tr],
        props: Optional[_v.TrProps] = None,
        *,
        from_: None = None,
        index: Optional[int] = None,
        after: Optional[PathArg] = None,
        before: Optional[PathArg] = None,
    ) -> Path: ...
    @overload
    def add(
        self,
        parent: PathArg,
        type: Literal[ElementKind.Video],
        props: Optional[_v.VideoProps] = None,
        *,
        from_: None = None,
        index: Optional[int] = None,
        after: Optional[PathArg] = None,
        before: Optional[PathArg] = None,
    ) -> Path: ...
    @overload
    def add(
        self,
        parent: PathArg,
        type: Literal[ElementKind.Watermark],
        props: Optional[_v.WatermarkProps] = None,
        *,
        from_: None = None,
        index: Optional[int] = None,
        after: Optional[PathArg] = None,
        before: Optional[PathArg] = None,
    ) -> Path: ...
    @overload
    def add(
        self,
        parent: PathArg,
        type: Literal[ElementKind.Zoom],
        props: Optional[_v.ZoomProps] = None,
        *,
        from_: None = None,
        index: Optional[int] = None,
        after: Optional[PathArg] = None,
        before: Optional[PathArg] = None,
    ) -> Path:
        """Run what is staged, then add an element; return its path."""
        ...
    # END GENERATED Edit.add
    def add_dynamic(
        self,
        parent: PathArg,
        type: ElementKind,
        props: Optional[Props] = None,
        *,
        index: Optional[int] = None,
        after: Optional[PathArg] = None,
        before: Optional[PathArg] = None,
    ) -> Path:
        """``add`` for a kind known only at run time, as ``File.add_dynamic``."""
        ...
    def remove(self, target: TargetArg) -> None:
        """Stage removing the element(s) ``target`` names."""
        ...
    def move(
        self,
        path: PathArg,
        to: Optional[PathArg] = None,
        *,
        index: Optional[int] = None,
        after: Optional[PathArg] = None,
        before: Optional[PathArg] = None,
    ) -> None:
        """Stage moving the element at ``path``."""
        ...
    def swap(self, path: PathArg, path2: PathArg) -> None:
        """Stage swapping the elements at ``path`` and ``path2``."""
        ...
    def get(
        self, path: PathArg, depth: int = 1, *, max_nodes: int = 100000, dense: Optional[int] = None
    ) -> NodeView:
        """The node view at ``path`` in the transaction's current state."""
        ...
    def find(
        self, path: PathArg, depth: int = 1, *, max_nodes: int = 100000, dense: Optional[int] = None
    ) -> Optional[NodeView]:
        """As ``get``, or None when nothing is there."""
        ...
    def query(
        self,
        selector: SelectorArg,
        limit: Optional[int] = None,
        depth: int = 0,
        *,
        max_nodes: int = 100000,
        dense: Optional[int] = None,
    ) -> List[NodeView]:
        """The node views ``selector`` matches in the current state."""
        ...
    def commit(self) -> Commit[None]:
        """Run what is staged and finish the transaction; calling it again
        returns the same Commit."""
        ...
    def __enter__(self) -> Edit: ...
    def __exit__(
        self,
        exc_type: Optional[Type[BaseException]],
        exc_value: Optional[BaseException],
        traceback: Optional[TracebackType],
    ) -> None: ...

# Result records

@final
class ItemWarning:
    """A command warning, including a skipped property or stale preview."""

    @_builtins.property
    def code(self) -> ErrorCode: ...
    @_builtins.property
    def message(self) -> str: ...
    @_builtins.property
    def suggestion(self) -> Optional[str]: ...
    @_builtins.property
    def item(self) -> Optional[int]: ...
    @_builtins.property
    def property(self) -> Optional[str]: ...
    def __str__(self) -> str: ...
    def __eq__(self, value: object, /) -> bool: ...

@final
class ItemResult:
    """One batch item's result: OfficeCLI's ``BatchResult``. A successful
    item has ``changed`` (and ``path`` for an add, ``matched`` for a set
    with ``find``); a failed one (best-effort mode) ``code``, ``error`` and
    ``suggestion``."""

    @property
    def index(self) -> int: ...
    @property
    def success(self) -> bool: ...
    @property
    def changed(self) -> Optional[bool]: ...
    @property
    def path(self) -> Optional[Path]: ...
    @property
    def matched(self) -> Optional[int]: ...
    @property
    def output(self) -> JsonValue: ...
    @property
    def warnings(self) -> List[ItemWarning]: ...
    @property
    def code(self) -> Optional[ErrorCode]: ...
    @property
    def error(self) -> Optional[str]: ...
    @property
    def suggestion(self) -> Optional[str]: ...
    def __eq__(self, value: object, /) -> bool: ...

@final
class PartInfo:
    """One package part of ``File.parts()``."""

    @property
    def name(self) -> str:
        """The part name, for example "/word/document.xml"."""
        ...
    @property
    def content_type(self) -> str:
        """The part's content type; empty when the package declares none."""
        ...
    def __eq__(self, value: object, /) -> bool: ...

@final
class AddedPart:
    """``File.add_part``'s ``Commit.value``."""

    @property
    def part(self) -> str: ...
    @property
    def relationship_id(self) -> str: ...
    def __eq__(self, value: object, /) -> bool: ...

@final
class RawSetResult:
    """``File.raw_set``'s ``Commit.value``."""

    @property
    def matched(self) -> int:
        """How many elements the XPath matched (each was edited)."""
        ...
    def __eq__(self, value: object, /) -> bool: ...

@final
class Evaluated:
    """``File.evaluate``'s result."""

    @property
    def value(self) -> CellValue: ...
    @property
    def origin(self) -> ValueOrigin: ...
    def __eq__(self, value: object, /) -> bool: ...

@final
class RecalculatedCell:
    """One formula of ``Recalculation.cells`` (zero-based coordinates)."""

    @property
    def sheet(self) -> int: ...
    @property
    def row(self) -> int: ...
    @property
    def column(self) -> int: ...
    @property
    def formula(self) -> str:
        """The formula as stored, without "="."""
        ...
    @property
    def cached_value(self) -> CellValue: ...
    @property
    def computed_value(self) -> CellValue:
        """None when the engine cannot evaluate the formula."""
        ...
    @property
    def status(self) -> FormulaStatus: ...
    def __eq__(self, value: object, /) -> bool: ...

@final
class Recalculation:
    """``File.recalculate``'s result: the counts and one record per formula."""

    @property
    def formulas(self) -> int: ...
    @property
    def match(self) -> int: ...
    @property
    def mismatch(self) -> int: ...
    @property
    def uncached(self) -> int: ...
    @property
    def unsupported(self) -> int: ...
    @property
    def volatile(self) -> int: ...
    @property
    def cells(self) -> List[RecalculatedCell]: ...

@final
class ImportSummary:
    """``File.import_csv``'s ``Commit.value``: content-free facts."""

    @property
    def sheet(self) -> int: ...
    @property
    def row(self) -> int: ...
    @property
    def column(self) -> int: ...
    @property
    def rows(self) -> int: ...
    @property
    def columns(self) -> int: ...
    @property
    def cells(self) -> int: ...
    @property
    def texts(self) -> int: ...
    @property
    def numbers(self) -> int: ...
    @property
    def booleans(self) -> int: ...
    @property
    def dates(self) -> int: ...
    @property
    def dates_as_text(self) -> int: ...
    @property
    def formulas(self) -> int: ...
    @property
    def empty(self) -> int: ...
    def __eq__(self, value: object, /) -> bool: ...

@final
class MergeSummary:
    """``File.merge``'s ``Commit.value``."""

    @property
    def replacements(self) -> int: ...
    @property
    def fields(self) -> int: ...
    @property
    def skipped_fields(self) -> int: ...
    @property
    def keys(self) -> List[str]: ...
    @property
    def unresolved(self) -> List[str]: ...
    def __eq__(self, value: object, /) -> bool: ...

@final
class RefreshField:
    """One field of ``RefreshSummary.fields``."""

    @property
    def type(self) -> str:
        """The field type in upper case: "TOC", "SEQ", "PAGE", ..."""
        ...
    @property
    def path(self) -> Optional[str]: ...
    @property
    def status(self) -> RefreshStatus: ...
    @property
    def reason(self) -> Optional[str]: ...
    def __eq__(self, value: object, /) -> bool: ...

@final
class RefreshSummary:
    """``File.refresh``'s ``Commit.value``."""

    @property
    def refreshed(self) -> int: ...
    @property
    def bookmarks(self) -> int: ...
    @property
    def missing_page_numbers(self) -> int: ...
    @property
    def fields(self) -> List[RefreshField]: ...
    def __eq__(self, value: object, /) -> bool: ...
