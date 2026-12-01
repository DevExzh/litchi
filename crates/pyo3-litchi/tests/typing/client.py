# pyright: strict
"""A typed client of the installed litchi_py package.

CI copies this file out of the source tree, type-checks it with
``mypy --strict`` and pyright against the INSTALLED wheel, and runs it. It
fails to type-check when the wheel ships without its stubs or ``py.typed``
(the names would be untyped), and ``assert_type`` pins the types the API
promises.
"""

from __future__ import annotations

from typing import List, Optional, Tuple

from typing_extensions import assert_type

import litchi_py
from litchi_py import (
    BatchMode,
    Commit,
    ElementKind,
    ErrorCode,
    File,
    FileFormat,
    ItemResult,
    LitchiError,
    Path,
    Selector,
    ViewMode,
)
from litchi_py.types import Capabilities, NodeView, StatsView, TextView
from litchi_py.vocabulary import ParagraphProps


def build() -> Tuple[File, Path]:
    document = litchi_py.create(FileFormat.Docx)
    props: ParagraphProps = {"text": "Hello", "align": "center"}
    added = document.add(Path.root().child(ElementKind.Body), ElementKind.Paragraph, props)
    assert_type(added, Tuple[File, Path])
    return added


def text_of(data: bytes) -> str:
    # The context managers never suppress an exception (``__exit__``
    # returns None), so a return inside the block ends every path.
    with litchi_py.open_bytes(data) as file:
        return file.text()


def paragraph_added(document: File) -> Commit[None]:
    # Names bound inside the block stay bound after it.
    with document.edit() as edit:
        edit.add("/body", ElementKind.Paragraph, {"text": "Staged"})
    commit = edit.commit()
    return commit


def main() -> None:
    document, path = build()
    assert text_of(document.to_bytes()).startswith("Hello")
    assert_type(paragraph_added(document), Commit[None])
    node = document.get(path, depth=1)
    assert_type(node, NodeView)
    assert node["type"] == "paragraph" and node.get("text") == "Hello"

    matches = document.query(Selector.of(ElementKind.Paragraph), limit=5)
    assert_type(matches, List[NodeView])

    stats = document.view(ViewMode.Stats, json=True)
    assert_type(stats, StatsView)
    text = document.view(ViewMode.Text, json=True)
    assert_type(text, TextView)
    assert_type(document.view(ViewMode.Outline), str)
    assert_type(document.capabilities(), Capabilities)

    commit = document.edit(lambda tx: tx.add("/body", ElementKind.Paragraph, {"text": "World"}))
    assert_type(commit, Commit[Path])
    assert_type(commit.value, Path)

    batch = commit.file.batch(
        [{"command": "set", "path": "/body/p[1]/r[1]", "props": {"bold": True}}],
        mode=BatchMode.BestEffort,
    )
    results = batch.results
    assert_type(results, Optional[List[ItemResult]])
    assert results is not None and results[0].success

    try:
        document.get("/body/p[99]")
    except LitchiError as error:
        assert_type(error.code, ErrorCode)
        assert error.code is ErrorCode.PathNotFound
    print("typed client: ok")


if __name__ == "__main__":
    main()
