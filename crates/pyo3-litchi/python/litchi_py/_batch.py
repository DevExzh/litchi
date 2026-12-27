"""Format-specific batch payloads."""

from typing import Dict, Literal, final

from typing_extensions import TypedDict


class WordStoriesReplay(TypedDict):
    """Batch-only command described by DOCX schema and capabilities reports."""

    command: Literal["import"]
    path: Literal["/"]
    type: Literal["wordStories"]


@final
class WordStoriesItem(WordStoriesReplay):
    """Related Word parts and their blocks in a DOCX replay batch."""

    props: Dict[str, str]
