"""Litchi - High-performance Office file format parser.

``open``, ``open_bytes`` and ``create`` return a ``File``: the unified API,
with OfficeCLI's paths (``Path``), selectors (``Selector``), node views and
semantic views, and its write verbs (``set``, ``add``, ``remove``, ``move``,
``swap``, ``edit``, ``batch``, ``apply``, ``save``). A File is immutable:
every write returns a new File. ``Document``, ``Presentation`` and
``Workbook`` are the per-family read API.

Closed vocabularies are ``enum.Enum`` classes (``FileFormat``,
``ViewMode``, ``ErrorCode``, ``ElementKind``, ...); the element kinds and
property keys of every format are generated from Litchi's registry into
``litchi_py.vocabulary``. The types of JSON results (node views, the
capability report, view JSON, ...) are in ``litchi_py.types``.

Errors are raised as ``LitchiError`` subclasses, which carry the error's
``code`` (an ``ErrorCode``), ``message`` and ``suggestion``. Every family
class also derives from the built-in exception that fits it (``OSError``,
``ValueError`` or ``LookupError``). Handles are immutable and can be used
from any thread; opening and the document-wide reads release the GIL while
they run.
"""

from __future__ import annotations

from ._enums import (
    BatchMode,
    Comparison,
    CsvEncoding,
    ErrorCode,
    FileFormat,
    FormulaStatus,
    MissingPolicy,
    OnLoss,
    PageNumbers,
    PartType,
    RawAction,
    RefreshStatus,
    ValueOrigin,
    ViewMode,
)
from ._errors import (
    CorruptFileError,
    IoError,
    LitchiError,
    PathError,
    PropertyError,
    ProtectedError,
    UnsupportedError,
)
from ._native import (
    AddedPart,
    Commit,
    Converted,
    ConversionFinding,
    ConversionReport,
    Document,
    Edit,
    Evaluated,
    Exported,
    File,
    ImportSummary,
    ItemResult,
    Length,
    MergeSummary,
    Paragraph,
    PartInfo,
    Patch,
    Path,
    Presentation,
    RawSetResult,
    RecalculatedCell,
    Recalculation,
    RefreshField,
    RefreshSummary,
    RGBColor,
    Run,
    Selector,
    Slide,
    Table,
    TableCell,
    TableRow,
    Workbook,
    Worksheet,
    create,
    detect_file_format,
    detect_file_format_from_bytes,
    open,
    open_bytes,
    schema,
)
from .vocabulary import ElementKind

__all__ = [
    "AddedPart",
    "BatchMode",
    "Commit",
    "Converted",
    "ConversionFinding",
    "ConversionReport",
    "Comparison",
    "CorruptFileError",
    "CsvEncoding",
    "Document",
    "Edit",
    "ElementKind",
    "ErrorCode",
    "Evaluated",
    "Exported",
    "File",
    "FileFormat",
    "FormulaStatus",
    "ImportSummary",
    "IoError",
    "ItemResult",
    "Length",
    "LitchiError",
    "MergeSummary",
    "MissingPolicy",
    "OnLoss",
    "PageNumbers",
    "Paragraph",
    "PartInfo",
    "PartType",
    "Patch",
    "Path",
    "PathError",
    "Presentation",
    "PropertyError",
    "ProtectedError",
    "RGBColor",
    "RawAction",
    "RawSetResult",
    "RecalculatedCell",
    "Recalculation",
    "RefreshField",
    "RefreshStatus",
    "RefreshSummary",
    "Run",
    "Selector",
    "Slide",
    "Table",
    "TableCell",
    "TableRow",
    "UnsupportedError",
    "ValueOrigin",
    "ViewMode",
    "Workbook",
    "Worksheet",
    "create",
    "detect_file_format",
    "detect_file_format_from_bytes",
    "open",
    "open_bytes",
    "schema",
]
