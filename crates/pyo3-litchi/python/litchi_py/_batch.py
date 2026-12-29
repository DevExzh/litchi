"""Batch read and replay payloads."""

from typing import Dict, Literal, final

from typing_extensions import NotRequired, TypedDict


class WordStoriesReplay(TypedDict):
    """Batch-only command described by DOCX schema and capabilities reports."""

    command: Literal["import"]
    path: Literal["/"]
    type: Literal["wordStories"]


@final
class WordStoriesItem(WordStoriesReplay):
    """Related Word parts and their blocks in a DOCX replay batch."""

    props: Dict[str, str]


@final
class GetItem(TypedDict):
    command: Literal["get"]
    path: NotRequired[str]
    depth: NotRequired[int]


@final
class QueryItem(TypedDict):
    command: Literal["query"]
    selector: str
    depth: NotRequired[int]


@final
class ViewItem(TypedDict):
    command: Literal["view"]
    mode: NotRequired[str]


@final
class RawItem(TypedDict):
    command: Literal["raw"]
    part: NotRequired[str]


@final
class ValidateItem(TypedDict):
    command: Literal["validate"]


@final
class DumpItem(TypedDict):
    command: Literal["dump"]
    path: NotRequired[Literal["/"]]
