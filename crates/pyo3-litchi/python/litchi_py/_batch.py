"""Format-specific batch payloads."""

from typing import Dict, Literal, final

from typing_extensions import TypedDict


@final
class WordStoriesItem(TypedDict):
    """Related Word parts and their blocks in a DOCX replay batch."""

    command: Literal["import"]
    path: Literal["/"]
    type: Literal["wordStories"]
    props: Dict[str, str]
