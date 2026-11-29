"""The closed vocabularies of the litchi_py API, as ``enum.Enum`` classes.

Every enumeration names a closed set the Rust library defines; each member's
``value`` is the wire spelling Litchi uses (the spelling OfficeCLI's JSON and
the capability report carry). The Rust extension converts members to and from
its own enums, and ``tests/test_vocabulary_sync.py`` fails when a set here and
its Rust counterpart differ.

An argument typed with one of these classes takes a member only: a ``str``
is refused with ``PropertyError`` (``invalid_argument``). Turn text into a
member explicitly with the class's ``parse`` (case-insensitive, with the
aliases Litchi accepts) or by value (``ViewMode("text")``).
"""

from __future__ import annotations

import enum
from typing import Dict, Tuple, Type, TypeVar

__all__ = [
    "BatchMode",
    "Comparison",
    "CsvEncoding",
    "ErrorCode",
    "FileFormat",
    "FormulaStatus",
    "MissingPolicy",
    "OnLoss",
    "PageNumbers",
    "PartType",
    "RawAction",
    "RefreshStatus",
    "ValueOrigin",
    "ViewMode",
]

_E = TypeVar("_E", bound=enum.Enum)


def _parse(cls: Type[_E], text: str, aliases: Dict[str, str]) -> _E:
    """The member of ``cls`` whose value (the values are lower case), name or
    alias is ``text``, ASCII case-insensitively; ``PropertyError``
    (``invalid_argument``) otherwise."""
    key = text.strip().lower()
    key = aliases.get(key, key)
    for name, member in cls.__members__.items():
        if key == name.lower():
            return member
    try:
        return cls(key)
    except ValueError:
        pass
    from ._errors import PropertyError

    raise PropertyError(
        f"unknown {cls.__name__} {text!r}",
        ErrorCode.InvalidArgument,
        f"use a {cls.__name__} member: {', '.join(cls.__members__)}",
    )


class OnLoss(enum.Enum):
    """How conversion fidelity findings are handled by ``File.export``."""

    Degrade = "degrade"
    Fail = "fail"

    @classmethod
    def parse(cls, name: str) -> OnLoss:
        """Parse ``degrade`` or ``fail`` case-insensitively."""
        return _parse(cls, name, {})


class FileFormat(enum.Enum):
    """A file format detection can report.

    The value is the format's short name as the capability report spells it
    (``"docx"``); ``FileFormat.parse`` also takes the member name and a
    leading dot (``"Docx"``, ``".docx"``).
    """

    Doc = "doc"
    """Microsoft Word 97-2003 (.doc)"""
    Docx = "docx"
    """Microsoft Word 2007+ (.docx)"""
    Ppt = "ppt"
    """Microsoft PowerPoint 97-2003 (.ppt)"""
    Pptx = "pptx"
    """Microsoft PowerPoint 2007+ (.pptx)"""
    Xls = "xls"
    """Microsoft Excel 97-2003 (.xls)"""
    Xlsx = "xlsx"
    """Microsoft Excel 2007+ (.xlsx)"""
    Xlsb = "xlsb"
    """Microsoft Excel Binary 2007+ (.xlsb)"""
    Odt = "odt"
    """OpenDocument Text (.odt)"""
    Ods = "ods"
    """OpenDocument Spreadsheet (.ods)"""
    Odp = "odp"
    """OpenDocument Presentation (.odp)"""
    Odg = "odg"
    """OpenDocument Drawing (.odg, .otg)"""
    Odc = "odc"
    """OpenDocument Chart (.odc, .otc)"""
    Odf = "odf"
    """OpenDocument Formula (.odf, .otf)"""
    Odi = "odi"
    """OpenDocument Image (.odi, .oti)"""
    Odm = "odm"
    """OpenDocument Master Document (.odm)"""
    Oth = "oth"
    """OpenDocument Web Document (.oth)"""
    Pages = "pages"
    """Apple Pages (.pages)"""
    Keynote = "keynote"
    """Apple Keynote (.key)"""
    Numbers = "numbers"
    """Apple Numbers (.numbers)"""
    Rtf = "rtf"
    """Rich Text Format (.rtf)"""
    Odb = "odb"
    """OpenDocument Database Front End (.odb)"""

    @classmethod
    def parse(cls, name: str) -> FileFormat:
        """The format ``name`` names: its value, member name or extension
        (``"docx"``, ``"Docx"``, ``".docx"``, ``".key"``), case-insensitively.

        Raises:
            PropertyError: (a ValueError) If ``name`` names no format
                ("invalid_argument")
        """
        return _parse(cls, name.strip().lstrip("."), {"key": "keynote"})


class ViewMode(enum.Enum):
    """One of OfficeCLI's semantic views (``File.view``).

    Litchi renders ``Text``, ``Annotated``, ``Outline`` and ``Stats``. It
    renders ``Issues`` for formats with a structural validator; the other
    modes are refused with ``UnsupportedError`` (``unsupported_capability``),
    as ``File.capabilities()["views"]`` reports.
    """

    Text = "text"
    """The text, one line per element, with its path."""
    Annotated = "annotated"
    """Text with formatting annotations."""
    Outline = "outline"
    """The structure, with counts."""
    Stats = "stats"
    """Counts and distributions."""
    Issues = "issues"
    """Validation findings, when the format has a structural validator."""
    Forms = "forms"
    """Form fields (not rendered)."""
    Html = "html"
    """HTML (not rendered)."""
    Svg = "svg"
    """SVG (not rendered)."""
    Screenshot = "screenshot"
    """A screenshot (not rendered)."""
    Pdf = "pdf"
    """PDF (not rendered)."""

    @classmethod
    def parse(cls, name: str) -> ViewMode:
        """The mode ``name`` names: its OfficeCLI name or one-letter alias
        (``"t"``, ``"a"``, ``"o"``, ``"s"``, ``"i"``, ``"f"``, ``"h"``,
        ``"g"``, ``"p"``), case-insensitively.

        Raises:
            PropertyError: (a ValueError) If ``name`` names no mode
                ("invalid_argument")
        """
        return _parse(cls, name, _VIEW_ALIASES)


_VIEW_ALIASES: Dict[str, str] = {
    "t": "text",
    "a": "annotated",
    "o": "outline",
    "s": "stats",
    "i": "issues",
    "f": "forms",
    "h": "html",
    "g": "svg",
    "p": "screenshot",
}


class BatchMode(enum.Enum):
    """How ``File.batch`` treats a failed item."""

    Atomic = "atomic"
    """The first failure raises and nothing changes."""
    BestEffort = "best_effort"
    """A failed item is skipped and reported in ``Commit.results``."""

    @classmethod
    def parse(cls, name: str) -> BatchMode:
        """The mode ``name`` names (``"atomic"``, ``"best_effort"`` or
        ``"besteffort"``), case-insensitively."""
        return _parse(cls, name, {"besteffort": "best_effort"})


class ErrorCode(enum.Enum):
    """The stable error code of a ``LitchiError``: one member per variant of
    Rust's ``litchi::Code``, in declaration order, with its ``snake_case``
    wire spelling as the value."""

    NotFound = "not_found"
    """A requested element does not exist."""
    PathNotFound = "path_not_found"
    """A path resolved to nothing."""
    ZeroMatches = "zero_matches"
    """A query matched no element where at least one was required."""
    OutOfRange = "out_of_range"
    """An index or position is outside its collection."""
    RangeTargetNotFound = "range_target_not_found"
    """The target of a range operation does not exist."""
    DuplicateName = "duplicate_name"
    """A name is already in use."""
    InvalidValue = "invalid_value"
    """A property value is invalid for its property."""
    InvalidInput = "invalid_input"
    """An input document or payload is invalid."""
    InvalidArgument = "invalid_argument"
    """An argument is invalid."""
    InvalidJson = "invalid_json"
    """A JSON payload is malformed."""
    InvalidXpath = "invalid_xpath"
    """An XPath expression is malformed."""
    InvalidPath = "invalid_path"
    """A path is malformed."""
    InvalidSelector = "invalid_selector"
    """A selector is malformed."""
    UnsupportedProperty = "unsupported_property"
    """The property is not supported on this element."""
    UnsupportedPath = "unsupported_path"
    """The path form is not supported here."""
    UnsupportedElement = "unsupported_element"
    """The element kind is not supported here."""
    UnsupportedType = "unsupported_type"
    """The value or element type is not supported here."""
    UnsupportedFormat = "unsupported_format"
    """The file format is not recognized, not handled, or not compiled in."""
    UnsupportedCommand = "unsupported_command"
    """The command is not supported."""
    MissingProperty = "missing_property"
    """A required property is missing."""
    MissingArgument = "missing_argument"
    """A required argument is missing."""
    FileNotFound = "file_not_found"
    """The file does not exist."""
    FileLocked = "file_locked"
    """The file is locked by another process."""
    FileExists = "file_exists"
    """The destination file already exists."""
    FileRequired = "file_required"
    """The operation requires a file (or the File is closed)."""
    IoError = "io_error"
    """Reading or writing failed, or the source changed underneath."""
    CorruptFile = "corrupt_file"
    """The file is malformed."""
    CorruptBatch = "corrupt_batch"
    """A batch payload is malformed."""
    DocumentProtected = "document_protected"
    """The document is encrypted, signed, or edit-protected."""
    ValidationError = "validation_error"
    """The result failed validation."""
    OutputTooLarge = "output_too_large"
    """The output would exceed its size ceiling."""
    MaxDepthExceeded = "max_depth_exceeded"
    """Nesting exceeded its depth ceiling."""
    MergeNotExact = "merge_not_exact"
    """A merge could not be applied exactly."""
    RefreshFailed = "refresh_failed"
    """A refresh of derived content failed."""
    BareSelectorRejected = "bare_selector_rejected"
    """A bare selector was rejected where a scoped one is required."""
    InternalError = "internal_error"
    """An internal failure, such as a broken invariant."""
    UnsupportedCapability = "unsupported_capability"
    """The format cannot perform the requested operation."""
    LimitExceeded = "limit_exceeded"
    """A finite resource budget was exceeded."""
    Cancelled = "cancelled"
    """The operation was cooperatively cancelled."""


class Comparison(enum.Enum):
    """A selector predicate's comparison (``Selector.where``)."""

    Eq = "="
    Ne = "!="
    Contains = "~="
    Gt = ">"
    Lt = "<"
    Ge = ">="
    Le = "<="


class CsvEncoding(enum.Enum):
    """The text encoding of ``File.import_csv``'s bytes."""

    Auto = "auto"
    """A UTF-8 or UTF-16 byte-order mark, else UTF-8."""
    Utf8 = "utf-8"
    Utf16Le = "utf-16le"
    Utf16Be = "utf-16be"


class MissingPolicy(enum.Enum):
    """What ``File.merge`` does with a placeholder whose key the record lacks."""

    Keep = "keep"
    """Leave the placeholder in place."""
    Empty = "empty"
    """Remove it."""


class PageNumbers(enum.Enum):
    """What ``File.refresh`` does with page numbers it cannot compute."""

    Keep = "keep"
    """Keep the cached page numbers."""
    Require = "require"
    """Refuse (``refresh_failed``) a table of contents whose page numbers are
    unknown."""


class PartType(enum.Enum):
    """An empty package part ``File.add_part`` can add by type."""

    Chart = "chart"
    Header = "header"
    Footer = "footer"


class RawAction(enum.Enum):
    """What ``File.raw_set`` does at each element its XPath matches."""

    Append = "append"
    """Insert the XML as the element's last children."""
    Prepend = "prepend"
    """Insert the XML as the element's first children."""
    InsertBefore = "insertbefore"
    """Insert the XML immediately before the element."""
    InsertAfter = "insertafter"
    """Insert the XML immediately after the element."""
    Replace = "replace"
    """Replace the element with the XML."""
    Remove = "remove"
    """Remove the element."""
    SetAttr = "setattr"
    """Set one attribute: the XML is ``name=value``."""

    @classmethod
    def parse(cls, name: str) -> RawAction:
        """The action ``name`` names, with OfficeCLI's aliases ``before``,
        ``after`` and ``delete``, case-insensitively."""
        return _parse(
            cls, name, {"before": "insertbefore", "after": "insertafter", "delete": "remove"}
        )


class ValueOrigin(enum.Enum):
    """Where ``File.evaluate``'s value came from."""

    Literal = "literal"
    """A value cell's value."""
    Cached = "cached"
    """A formula's cached result."""
    Computed = "computed"
    """A formula's result computed now."""


class FormulaStatus(enum.Enum):
    """How a recalculated formula compares with its cached value."""

    Match = "match"
    Mismatch = "mismatch"
    Uncached = "uncached"
    Unsupported = "unsupported"
    Volatile = "volatile"


class RefreshStatus(enum.Enum):
    """What ``File.refresh`` did with one field."""

    Refreshed = "refreshed"
    Unchanged = "unchanged"
    Stale = "stale"
    NeedsLayout = "needs_layout"
    NeedsClock = "needs_clock"
    Locked = "locked"
    Unresolved = "unresolved"
    Unsupported = "unsupported"


#: Every enumeration the Rust extension converts, by class name; the
#: vocabulary sync test compares each with the Rust table of the same name.
ENUMS: Tuple[Type[enum.Enum], ...] = (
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
