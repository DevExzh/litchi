"""Read root imports in Rust source with comments and literals already masked."""

import re
from collections.abc import Iterator


# A use tree ends at its semicolon, even when it contains nested groups.
# Exclude precise capturing bounds such as impl Trait + use<T>.
_USE = re.compile(
    r"(?<![\w#])(?:(?P<visibility>pub\b(?:\s*\([^()]*\))?)\s*)?"
    r"use\b(?!\s*<)(?P<tree>[^;]*);"
)


def _bindings(tree: str) -> Iterator[tuple[tuple[str, ...], str]]:
    """Expand a use tree into (path, local name) pairs, one per leaf."""
    prefixes: list[tuple[str, ...]] = [()]
    for branch, delimiter in re.findall(r"([^,{}]*)([,{}])", tree + ","):
        words = re.findall(r"(?:r#)?\w+|\*", branch)
        alias = None
        if len(words) >= 3 and words[-2] == "as":
            alias = words[-1].removeprefix("r#")
            words = words[:-2]
        path = prefixes[-1] + tuple(word.removeprefix("r#") for word in words)
        if delimiter == "{":
            prefixes.append(path)
        elif words:
            if words == ["self"] and prefixes[-1]:
                path = prefixes[-1]
            yield path, alias or path[-1]
        if delimiter == "}" and len(prefixes) > 1:
            prefixes.pop()


def root_imports(code: str) -> Iterator[tuple[bool, int, tuple[str, ...], str]]:
    """Yield external visibility, declaration line, path and binding for each root import."""
    for match in _USE.finditer(code):
        start = match.start()
        if any(code.count(o, 0, start) != code.count(c, 0, start) for o, c in ("{}", "()", "[]")):
            continue
        line = code.count("\n", 0, start) + 1
        for path, binding in _bindings(match["tree"]):
            yield match["visibility"] == "pub", line, path, binding
