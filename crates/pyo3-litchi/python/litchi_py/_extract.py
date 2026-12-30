"""Results of saving pictures and embedded files."""

from typing import List, Optional, final

from typing_extensions import TypedDict


@final
class SavedFile(TypedDict):
    node: str
    path: str


@final
class ExtractionIssue(TypedDict):
    node: str
    code: str
    reason: str


@final
class ExtractionReport(TypedDict):
    saved: List[SavedFile]
    skipped: List[ExtractionIssue]
    stopped: Optional[ExtractionIssue]
