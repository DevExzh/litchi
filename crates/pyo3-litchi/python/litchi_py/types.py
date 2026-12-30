"""Types of the values the litchi_py API takes and returns.

Results that are naturally JSON documents (node views, the capability report,
the property schema, view JSON, validation reports, document properties and
OfficeCLI batch items) are plain ``dict``/``list`` values that equal
``json.loads`` of Litchi's JSON; the ``TypedDict`` classes here describe them
exactly, member by member, and ``tests/test_conformance.py`` walks real
results of every format against them. Small fixed records (``ItemResult``,
``Evaluated``, the commit summaries, ...) are classes of the extension
instead.

Every ``TypedDict`` is ``@final``: its keys are exactly the declared ones, so
a type checker narrows a union of them by key (``"slides" in view``).

Closed vocabularies inside JSON documents are ``Literal`` aliases whose
members are the wire spellings; the matching ``enum.Enum`` classes
(``ErrorCode``, ``ViewMode``, ...) have the same spellings as values.
"""

from __future__ import annotations

import os
from typing import Dict, List, Literal, Mapping, Optional, Sequence, Union, final

from typing_extensions import NotRequired, TypeAlias, TypedDict

from ._batch import DumpItem, GetItem, QueryItem, RawItem, ValidateItem, ViewItem, WordStoriesItem, WordStoriesReplay
from ._native import Length, Path, RGBColor, Selector
from .vocabulary import ElementKindName, NodeKindName, PropertyKey

__all__ = [
    "AnnotatedView",
    "BatchItem",
    "BatchPropValue",
    "BatchProps",
    "CapabilityElement",
    "CapabilityProperty",
    "Capabilities",
    "CheckStatus",
    "ChildElement",
    "ColorContext",
    "CompatibilityImpact",
    "DocumentOutlineView",
    "DocumentStatsView",
    "ElementGap",
    "ElementPaths",
    "ErrorCodeName",
    "EvidenceValue",
    "FileStateName",
    "FormatName",
    "FormatValue",
    "Gap",
    "GapSubject",
    "IssueEvidence",
    "IssueLocation",
    "IssueSeverity",
    "JsonInput",
    "JsonValue",
    "Metadata",
    "OnLossName",
    "NodeView",
    "ObjectOutlineView",
    "ObjectStatsView",
    "Operations",
    "OutlineView",
    "PathArg",
    "PlainOutlineView",
    "PropValue",
    "PropertyTypeName",
    "Props",
    "Repair",
    "Schema",
    "SchemaProperty",
    "SchemaElement",
    "SelectorArg",
    "SetKeyword",
    "SetKeywords",
    "SheetsOutlineView",
    "SheetsStatsView",
    "SheetsTextView",
    "SlidesOutlineView",
    "SlidesStatsView",
    "SlidesTextView",
    "SpecCitation",
    "StatsView",
    "Support",
    "TargetArg",
    "TextOutlineView",
    "TextStatsView",
    "TextView",
    "Unit",
    "Validation",
    "ValidationCheck",
    "ValidationIssue",
    "VerbName",
    "ViewJson",
    "ViewModeName",
    "WordOutlineView",
]

# ---------------------------------------------------------------------------
# JSON values and arguments
# ---------------------------------------------------------------------------

JsonValue: TypeAlias = Union[
    None, bool, int, float, str, List["JsonValue"], Dict[str, "JsonValue"]
]
"""A value ``json.loads`` can return."""

JsonInput: TypeAlias = Union[
    None, bool, int, float, str, Sequence["JsonInput"], Mapping[str, "JsonInput"]
]
"""A value ``json.dumps`` can write: what ``File.merge`` takes as a record."""

StrPath: TypeAlias = Union[str, "os.PathLike[str]"]
"""A filesystem path: text or an ``os.PathLike`` (``pathlib.Path``)."""

CellValue: TypeAlias = Union[None, bool, float, str]
"""A workbook cell's value: None (empty), a bool, a number, or text (an error
value is its spelling, "#DIV/0!")."""

PathArg: TypeAlias = Union[Path, str]
"""A path argument: a ``Path``, or path text, which is parsed exactly as
``Path.parse`` parses it (``"/body/p[3]"``, ``"Sheet1!B2"``)."""

SelectorArg: TypeAlias = Union[Selector, str]
"""A selector argument: a ``Selector``, or selector text, which is parsed
exactly as ``Selector.parse`` parses it (``"paragraph[style=Heading1]"``)."""

TargetArg: TypeAlias = Union[Path, Selector, str]
"""What a write verb targets: one element (a ``Path``), the elements a
selector scoped to a path matches (a ``Selector``), or the text of either."""

PropValue: TypeAlias = Union[None, bool, int, float, str, Length, RGBColor, Sequence[str]]
"""A property value a write verb takes. ``None`` clears the property where it
can be cleared; ``bool``, ``int`` and ``float`` stay typed; ``Length`` and
``RGBColor`` are typed lengths and colours; text is coerced through the key's
value type ("12pt", "#1F4E79", "accent1+lumMod75"); a sequence of ``str`` is a
list value (the metadata ``keywords``). Any other type is refused with
``PropertyError`` (``invalid_value``)."""

Props: TypeAlias = Mapping[PropertyKey, PropValue]
"""The properties of ``File.set`` and ``Edit.set``: property keys (dotted
keys are keys too) to values. ``File.add`` takes the element kind's own
``TypedDict`` from ``litchi_py.vocabulary`` instead."""

FormatValue: TypeAlias = Union[bool, int, float, str, List[str], None]
"""A value of a node view's ``format`` dict: the JSON types the node view
writes. Lengths and colours are text, as OfficeCLI writes them ("2.54cm",
"11pt", "#1F4E79"); a number that is not finite is None; the metadata
``keywords`` are a list of str."""

# ---------------------------------------------------------------------------
# Wire vocabularies
# ---------------------------------------------------------------------------

ErrorCodeName: TypeAlias = Literal[
    "not_found",
    "path_not_found",
    "zero_matches",
    "out_of_range",
    "range_target_not_found",
    "duplicate_name",
    "invalid_value",
    "invalid_input",
    "invalid_argument",
    "invalid_json",
    "invalid_xpath",
    "invalid_path",
    "invalid_selector",
    "unsupported_property",
    "unsupported_path",
    "unsupported_element",
    "unsupported_type",
    "unsupported_format",
    "unsupported_command",
    "missing_property",
    "missing_argument",
    "file_not_found",
    "file_locked",
    "file_exists",
    "file_required",
    "io_error",
    "corrupt_file",
    "corrupt_batch",
    "document_protected",
    "validation_error",
    "output_too_large",
    "max_depth_exceeded",
    "merge_not_exact",
    "refresh_failed",
    "bare_selector_rejected",
    "internal_error",
    "unsupported_capability",
    "limit_exceeded",
    "cancelled",
    "stale_preview",
]
"""The wire spelling of an error code: ``ErrorCode``'s values."""

FormatName: TypeAlias = Literal[
    "doc",
    "docx",
    "ppt",
    "pptx",
    "xls",
    "xlsx",
    "xlsb",
    "odt",
    "ods",
    "odp",
    "odg",
    "odc",
    "odf",
    "odi",
    "odm",
    "oth",
    "pages",
    "keynote",
    "numbers",
    "rtf",
    "odb",
]
"""A format's short name: ``FileFormat``'s values."""

ViewModeName: TypeAlias = Literal[
    "text", "annotated", "outline", "stats", "issues", "forms", "html", "svg", "screenshot", "pdf"
]
"""A view mode's name: ``ViewMode``'s values."""

VerbName: TypeAlias = Literal[
    "get",
    "find",
    "query",
    "view",
    "set",
    "add",
    "remove",
    "move",
    "swap",
    "edit",
    "batch",
    "create",
    "save",
    "dump",
    "raw",
    "raw-set",
    "add-part",
    "validate",
    "import",
    "evaluate",
    "merge",
    "refresh",
    "replace",
    "export",
]
"""A verb the capability report and the gaps name."""

OnLossName: TypeAlias = Literal["degrade", "fail"]
"""The conversion loss policy accepted by ``File.export``."""

FileStateName: TypeAlias = Literal["open", "signed", "locked"]
"""The state of a File: readable and writable, signed (writes refuse until
``unsign()``), or encrypted and locked."""

PropertyTypeName: TypeAlias = Literal[
    "bool", "color", "enum", "font-size", "int", "length", "list", "number", "scalar", "string"
]
"""A property's value type in the registry."""

Unit: TypeAlias = Literal["emu", "pt", "twip"]
"""The unit a bare length number is read in."""

ColorContext: TypeAlias = Literal["drawing", "spreadsheet", "word"]
"""The colour grammar a colour property reads."""

GapSubject: TypeAlias = Literal["element", "operation", "property", "view"]
"""What a gap is about."""

# ---------------------------------------------------------------------------
# Node views
# ---------------------------------------------------------------------------


@final
class NodeView(TypedDict):
    """A node view: OfficeCLI's ``DocumentNode`` shape (``File.get``,
    ``File.find``, ``File.query``).

    The keys come in this order. ``text``, ``preview``, ``style`` and
    ``childCount`` are left out when the node has none, as the JSON form
    leaves them out, so a node view equals ``json.loads`` of its JSON.
    """

    path: str
    """The canonical path; ``File.get(path)`` returns the same node."""
    type: NodeKindName
    """The element kind (``ElementKind(view["type"])`` is its member), or an
    alias kind a reader reports for a special case of one (a slide's title
    shape is a "title")."""
    text: NotRequired[str]
    """The element's text."""
    preview: NotRequired[str]
    """A short label: the first 50 characters of a paragraph, a cell's A1
    reference, a sheet's name."""
    style: NotRequired[str]
    """Word paragraphs: the style id."""
    childCount: NotRequired[int]
    """How many children the node has; left out when counting would read a
    part the call did not need."""
    format: Dict[str, FormatValue]
    """The element's own (not inherited) properties, in OfficeCLI's names.
    Readers report what the document holds, so a key may be one the registry
    does not list."""
    children: List[NodeView]
    """The child views, ``depth`` levels down; empty at depth 0."""


# ---------------------------------------------------------------------------
# Capabilities and schema
# ---------------------------------------------------------------------------


@final
class Support(TypedDict):
    """Whether a verb or view mode is available."""

    supported: bool
    code: NotRequired[ErrorCodeName]
    """The error code a refusal raises, such as "unsupported_capability"."""
    followUp: NotRequired[str]
    """What makes it available: an action, a cargo feature or the capability
    that is missing."""
    reason: NotRequired[str]


@final
class Operations(TypedDict):
    """Which verbs an element answers."""

    add: bool
    get: bool
    query: bool
    remove: bool
    set: bool


@final
class ElementPaths(TypedDict):
    """The path forms that address an element."""

    positional: NotRequired[List[str]]
    stable: NotRequired[List[str]]


@final
class ChildElement(TypedDict):
    """A child element kind and the path segment that reaches it."""

    element: ElementKindName
    pathSegment: NotRequired[str]


@final
class ElementGap(TypedDict):
    """An element, property or keyword Litchi cannot handle yet."""

    code: ErrorCodeName
    followUp: str
    reason: str


@final
class Predicates(TypedDict):
    """The predicate keys a selector may filter an element by."""

    keys: List[str]
    aliases: NotRequired[Dict[str, str]]
    headerColumns: NotRequired[bool]
    """Whether a row also takes its table's header names as keys."""


@final
class CapabilityProperty(TypedDict):
    """One property of ``Capabilities`` elements."""

    type: PropertyTypeName
    writeType: NotRequired[PropertyTypeName]
    add: bool
    get: bool
    set: bool
    clearable: NotRequired[bool]
    values: NotRequired[List[str]]
    """The enumeration values of an ``enum`` property."""


@final
class CapabilityElement(TypedDict):
    """One element kind in ``File.capabilities()``."""

    element: ElementKindName
    format: FormatName
    operations: Operations
    paths: ElementPaths
    properties: Dict[PropertyKey, CapabilityProperty]
    children: NotRequired[List[ChildElement]]
    elementAliases: NotRequired[List[str]]
    note: NotRequired[str]
    parent: NotRequired[Union[ElementKindName, List[ElementKindName]]]
    predicates: NotRequired[Predicates]
    gap: NotRequired[ElementGap]


@final
class Gap(TypedDict):
    """An axis, operation, view, element or property Litchi cannot handle
    yet, with its code and follow-up."""

    code: ErrorCodeName
    followUp: str
    reason: str
    subject: GapSubject
    context: NotRequired[str]
    element: NotRequired[str]
    """The element as the gap names it: an element kind, or a markup name
    Litchi has no element for ("bookmarkEnd", "p")."""
    key: NotRequired[str]
    mode: NotRequired[ViewModeName]
    verb: NotRequired[VerbName]


@final
class Capabilities(TypedDict):
    """``File.capabilities()``: OfficeCLI's help schema for the file's format,
    with the file's state."""

    format: Optional[FormatName]
    """The format; None for an encrypted OOXML package whose format is
    hidden."""
    state: FileStateName
    retainsSource: NotRequired[bool]
    """Whether the handle kept what an editor is built from."""
    batchReplay: NotRequired[WordStoriesReplay]
    verbs: Dict[VerbName, Support]
    views: Dict[ViewModeName, Support]
    elements: List[CapabilityElement]
    gaps: List[Gap]


@final
class Constraint(TypedDict):
    """The bounds a property value must satisfy."""

    min: NotRequired[Union[int, float]]
    max: NotRequired[Union[int, float]]
    minEmu: NotRequired[int]
    maxEmu: NotRequired[int]
    maxChars: NotRequired[int]
    notEmpty: NotRequired[bool]


@final
class SchemaProperty(TypedDict):
    """One property of ``Schema`` elements."""

    type: PropertyTypeName
    writeType: NotRequired[PropertyTypeName]
    add: bool
    get: bool
    set: bool
    aliases: NotRequired[List[str]]
    values: NotRequired[List[str]]
    valueAliases: NotRequired[Dict[str, str]]
    unit: NotRequired[Unit]
    colorContext: NotRequired[ColorContext]
    description: NotRequired[str]
    constraint: NotRequired[Constraint]
    clearable: NotRequired[bool]
    writeGap: NotRequired[ElementGap]


@final
class SchemaElement(TypedDict):
    """One element kind in ``schema(format)``."""

    element: ElementKindName
    format: FormatName
    operations: Operations
    paths: ElementPaths
    properties: Dict[PropertyKey, SchemaProperty]
    children: NotRequired[List[ChildElement]]
    elementAliases: NotRequired[List[str]]
    note: NotRequired[str]
    parent: NotRequired[Union[ElementKindName, List[ElementKindName]]]
    predicates: NotRequired[Predicates]
    propertyGaps: NotRequired[Dict[str, ElementGap]]
    gap: NotRequired[ElementGap]


@final
class KeywordConstraint(TypedDict):
    """The bound of a ``set`` keyword."""

    notEmpty: bool


@final
class SetKeyword(TypedDict):
    """One find/replace keyword of ``set``."""

    type: Literal["bool", "string"]
    set: bool
    default: NotRequired[bool]
    constraint: NotRequired[KeywordConstraint]
    writeGap: NotRequired[ElementGap]


@final
class SetKeywords(TypedDict):
    """The find/replace keywords of ``set`` and the support of ``replace``."""

    verb: Literal["replace"]
    support: Support
    keywords: Dict[Literal["find", "replace", "matchCase", "wholeWord", "regex"], SetKeyword]


@final
class Schema(TypedDict):
    """``schema(format)``: the format's property registry."""

    format: FormatName
    batchReplay: NotRequired[WordStoriesReplay]
    elements: List[SchemaElement]
    gaps: List[Gap]
    pending: NotRequired[Support]
    """Present when this build has no reader for the format: why, and the
    follow-up."""
    setKeywords: NotRequired[SetKeywords]
    """Present when the format has a reader."""


# ---------------------------------------------------------------------------
# Document properties
# ---------------------------------------------------------------------------


@final
class Metadata(TypedDict, total=False):
    """``File.metadata()``: the document properties that are set. Dates are
    ISO 8601 text: with a UTC offset when the file stores an instant,
    without one when it stores a wall-clock time only."""

    title: str
    subject: str
    author: str
    keywords: List[str]
    """One entry per keyword; absent when there are none."""
    description: str
    identifier: str
    language: str
    template: str
    last_modified_by: str
    revision: str
    created: str
    modified: str
    page_count: int
    word_count: int
    character_count: int
    character_count_with_spaces: int
    editing_time_minutes: int
    application: str
    category: str
    company: str
    manager: str
    content_status: str
    content_type: str
    version: str
    last_printed: str
    last_backup: str
    hyperlink_base: str
    security: int
    codepage: int


# ---------------------------------------------------------------------------
# Validation
# ---------------------------------------------------------------------------

IssueSeverity: TypeAlias = Literal["info", "warning", "error", "fatal"]
"""How serious a validation finding is."""

CompatibilityImpact: TypeAlias = Literal[
    "none", "application_specific", "interoperability", "data_loss", "security"
]
"""What a validation finding means for other applications."""


@final
class CompleteStatus(TypedDict):
    """A check that ran to completion, or does not apply."""

    status: Literal["complete", "not_applicable"]


@final
class BlockedStatus(TypedDict):
    """A check that could not start or finish."""

    status: Literal["blocked"]
    reason: str


@final
class StoppedStatus(TypedDict):
    """A check that stopped because another check did not complete."""

    status: Literal["stopped_by"]
    check: str


CheckStatus: TypeAlias = Union[CompleteStatus, BlockedStatus, StoppedStatus]
"""Why a declared check did or did not run to completion."""


@final
class ValidationCheck(TypedDict):
    """One declared check and its outcome."""

    id: str
    status: CheckStatus


@final
class IssueLocation(TypedDict):
    """Where a finding is; never document content. At least one member is
    present."""

    part: NotRequired[str]
    path: NotRequired[str]
    byte_offset: NotRequired[int]
    byte_length: NotRequired[int]
    object_index: NotRequired[int]


@final
class CountEvidence(TypedDict):
    """A count, offset or size observed."""

    kind: Literal["count", "offset", "size"]
    value: int


@final
class BooleanEvidence(TypedDict):
    """A flag observed."""

    kind: Literal["boolean"]
    value: bool


@final
class DigestEvidence(TypedDict):
    """A SHA-256 digest, as lower-case hex."""

    kind: Literal["sha256"]
    value: str


EvidenceValue: TypeAlias = Union[CountEvidence, BooleanEvidence, DigestEvidence]
"""A content-free observation."""


@final
class IssueEvidence(TypedDict):
    """One named observation of a finding."""

    key: str
    value: EvidenceValue


@final
class SpecCitation(TypedDict):
    """The specification clause a finding cites."""

    standard: str
    clause: str


@final
class RepairUnavailable(TypedDict):
    """No repair is known."""

    availability: Literal["unavailable"]


@final
class RepairAvailable(TypedDict):
    """A repair is known."""

    availability: Literal["available"]
    repair_id: str


Repair: TypeAlias = Union[RepairUnavailable, RepairAvailable]
"""Whether a finding can be repaired."""


@final
class ValidationIssue(TypedDict):
    """One finding in ``File.validate()["issues"]``."""

    id: str
    check: str
    code: str
    """A stable finding code, for example "opc.relationship.target_missing"."""
    severity: IssueSeverity
    message: str
    locations: List[IssueLocation]
    evidence: List[IssueEvidence]
    specification: NotRequired[SpecCitation]
    compatibility: CompatibilityImpact
    repair: Repair


@final
class Validation(TypedDict):
    """``File.validate()``'s report."""

    format: FormatName
    valid: bool
    """No finding of error or fatal severity."""
    complete: bool
    """Every check ran to completion."""
    checks: List[ValidationCheck]
    issues: List[ValidationIssue]


# ---------------------------------------------------------------------------
# View JSON
# ---------------------------------------------------------------------------


@final
class TextElement(TypedDict):
    """One element line of a text view."""

    path: str
    type: str
    """The element as the view names it ("paragraph", "table", "equation", ...)."""
    text: NotRequired[str]
    sdt: NotRequired[Union[bool, str]]
    """DOCX: the content control the element is in: its name, or True."""


@final
class DocumentTextView(TypedDict):
    """The text view of a document or an object tree."""

    elements: List[TextElement]
    totalElements: int


@final
class SlideText(TypedDict):
    """One slide of a presentation's text view."""

    index: int
    path: str
    texts: List[str]


@final
class SlidesTextView(TypedDict):
    """The text view of a presentation."""

    slides: List[SlideText]
    totalSlides: int


@final
class RowText(TypedDict):
    """One row of a workbook's text view: cell reference to text."""

    row: int
    cells: Dict[str, str]


@final
class SheetText(TypedDict):
    """One worksheet of a workbook's text view."""

    name: str
    rows: List[RowText]


@final
class SheetsTextView(TypedDict):
    """The text view of a workbook."""

    sheets: List[SheetText]


TextView: TypeAlias = Union[DocumentTextView, SlidesTextView, SheetsTextView]
"""``File.view(ViewMode.Text, json=True)``."""


@final
class AnnotatedView(TypedDict):
    """``File.view(ViewMode.Annotated, json=True)``: the annotated text."""

    view: Literal["annotated"]
    content: str


@final
class OutlineHeading(TypedDict):
    """One heading of a DOCX outline."""

    level: int
    line: int
    style: str
    text: str


@final
class WordOutlineView(TypedDict):
    """The outline of a DOCX document."""

    paragraphs: int
    tables: int
    images: int
    equations: int
    contentControls: NotRequired[int]
    headings: List[OutlineHeading]


@final
class TextOutlineEntry(TypedDict):
    """One heading of an ODF text outline."""

    path: str
    level: int
    text: str


@final
class TextOutlineView(TypedDict):
    """The outline of an ODT, ODM or OTH document."""

    paragraphs: int
    headings: int
    tables: int
    elements: List[TextOutlineEntry]


@final
class PlainOutlineEntry(TypedDict):
    """One numbered paragraph of a DOC or RTF outline."""

    number: int
    text: str


@final
class PlainOutlineView(TypedDict):
    """The outline of a DOC or RTF document."""

    paragraphs: int
    elements: List[PlainOutlineEntry]


@final
class ObjectOutlineEntry(TypedDict):
    """One node of an object-tree outline."""

    path: str
    type: str
    depth: int
    name: NotRequired[str]
    childCount: int


@final
class ObjectOutlineView(TypedDict):
    """The outline of an object tree (ODF drawing, chart, formula, image and
    database formats; Pages, Keynote and Numbers)."""

    elements: List[ObjectOutlineEntry]


@final
class SlideOutline(TypedDict):
    """One slide of a presentation outline."""

    index: int
    title: Optional[str]
    textBoxes: int
    pictures: int
    oleObjects: int


@final
class SlidesOutlineView(TypedDict):
    """The outline of a presentation."""

    totalSlides: int
    slides: List[SlideOutline]


@final
class SheetOutline(TypedDict):
    """One worksheet of a workbook outline."""

    name: str
    rows: int
    cols: int
    errorCells: int
    formulaCells: NotRequired[int]
    formulas: NotRequired[int]
    tables: NotRequired[int]


@final
class SheetsOutlineView(TypedDict):
    """The outline of a workbook."""

    sheets: List[SheetOutline]


DocumentOutlineView: TypeAlias = Union[WordOutlineView, TextOutlineView, PlainOutlineView]
"""The outline of a word-processing document."""

OutlineView: TypeAlias = Union[
    WordOutlineView,
    TextOutlineView,
    PlainOutlineView,
    ObjectOutlineView,
    SlidesOutlineView,
    SheetsOutlineView,
]
"""``File.view(ViewMode.Outline, json=True)``."""


@final
class DocumentStatsView(TypedDict):
    """The stats of a DOCX, DOC or RTF document; the distributions are DOCX
    only."""

    paragraphs: int
    words: int
    totalCharacters: int
    emptyParagraphs: int
    consecutiveSpaces: int
    styleDistribution: NotRequired[Dict[str, int]]
    fontUsage: NotRequired[Dict[str, int]]
    fontSizeUsage: NotRequired[Dict[str, int]]


@final
class TextStatsView(TypedDict):
    """The stats of an ODT, ODM or OTH document."""

    paragraphs: int
    headings: int
    tables: int
    lists: int
    words: int
    totalCharacters: int
    emptyParagraphs: int


@final
class ObjectStatsView(TypedDict):
    """The stats of an object tree."""

    elements: int
    byType: Dict[str, int]
    words: int
    totalCharacters: int


@final
class SlidesStatsView(TypedDict):
    """The stats of a presentation."""

    slides: int
    totalShapes: int
    textBoxes: int
    pictures: int
    oleObjects: int
    words: int
    slidesWithoutTitle: int
    picturesWithoutAlt: int
    charts: NotRequired[int]
    comments: NotRequired[int]
    fontUsage: NotRequired[Dict[str, int]]


@final
class SheetsStatsView(TypedDict):
    """The stats of a workbook."""

    sheets: int
    totalCells: int
    emptyCells: int
    formulaCells: NotRequired[int]
    errorCells: int
    dataTypeDistribution: Dict[str, int]


StatsView: TypeAlias = Union[
    DocumentStatsView, TextStatsView, ObjectStatsView, SlidesStatsView, SheetsStatsView
]
"""``File.view(ViewMode.Stats, json=True)``."""

ViewJson: TypeAlias = Union[Validation, TextView, AnnotatedView, OutlineView, StatsView]
"""Any view's JSON form."""

# ---------------------------------------------------------------------------
# OfficeCLI batch items
# ---------------------------------------------------------------------------

BatchPropValue: TypeAlias = Union[None, bool, int, float, str, List[str]]
"""A property value in a batch item: the JSON types of OfficeCLI's batch."""

BatchProps: TypeAlias = Dict[PropertyKey, BatchPropValue]
"""A batch item's ``props``."""


@final
class MetaItem(TypedDict):
    """Declares the batch's dump version (``dump`` writes it first)."""

    command: Literal["meta"]
    dumpVersion: int
    docFonts: NotRequired[str]


@final
class SetItem(TypedDict):
    """Sets ``props`` on the element(s) ``path`` names."""

    command: Literal["set"]
    path: str
    props: BatchProps


@final
class MetadataSetItem(TypedDict):
    """Document property names include the file's own ``custom.<name>`` keys."""

    command: Literal["set"]
    path: Literal["/metadata"]
    props: Dict[str, BatchPropValue]


@final
class AddItem(TypedDict):
    """Adds an element of ``type`` under ``parent``."""

    command: Literal["add"]
    parent: str
    type: ElementKindName
    props: NotRequired[BatchProps]
    index: NotRequired[int]
    after: NotRequired[str]
    before: NotRequired[str]


CopyItem = TypedDict(
    "CopyItem",
    {
        "command": Literal["add"],
        "parent": str,
        "from": str,
        "props": NotRequired[BatchProps],
        "index": NotRequired[int],
        "after": NotRequired[str],
        "before": NotRequired[str],
    },
)


@final
class RemoveItem(TypedDict):
    """Removes the element(s) ``path`` names."""

    command: Literal["remove"]
    path: str


@final
class MoveItem(TypedDict):
    """Moves the element at ``path``."""

    command: Literal["move"]
    path: str
    to: NotRequired[str]
    index: NotRequired[int]
    after: NotRequired[str]
    before: NotRequired[str]


@final
class SwapItem(TypedDict):
    """Swaps the elements at ``path`` and ``path2``."""

    command: Literal["swap"]
    path: str
    path2: str


@final
class ImportCellsItem(TypedDict):
    """Imports XLSX cell properties grouped by address, such as ``A1.value``."""

    command: Literal["import"]
    path: str
    type: Literal["cells"]
    props: Dict[str, BatchPropValue]


BatchItem: TypeAlias = Union[
    GetItem,
    QueryItem,
    ViewItem,
    RawItem,
    ValidateItem,
    DumpItem,
    MetaItem,
    SetItem,
    MetadataSetItem,
    AddItem,
    CopyItem,
    RemoveItem,
    MoveItem,
    SwapItem,
    WordStoriesItem,
    ImportCellsItem,
]
"""One OfficeCLI batch item. Reads return their result through ``ItemResult.output``.
The keys are the canonical spellings; the extension also reads OfficeCLI's
case-insensitive keys and the ``op`` alias of ``command`` from JSON text."""
