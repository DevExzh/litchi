"""Resolve Rust imports of the package metadata codec for the Numbers names audits."""

import re
from collections.abc import Iterator


_METADATA = ("litchi_iwa_codecs", "package", "metadata")


def _imports(code: str) -> Iterator[tuple[tuple[str, ...], str]]:
    """Yield each qualified path and its local name from masked Rust source."""
    for tree in re.findall(r"(?<![\w#])use\b(?!\s*<)([^;]+;)", code):
        prefixes: list[tuple[str, ...]] = [()]
        for branch, end in re.findall(r"([^,{};]*)([,{};])", tree):
            target, *alias = re.split(r"\s+as\s+", branch.strip(), maxsplit=1)
            parts = tuple(re.findall(r"(?:r#)?(\w+|\*)", target))
            if end == "{":
                prefixes.append(prefixes[-1] + parts)
                continue
            if parts:
                # In a group, `self` imports the prefix itself.
                path = prefixes[-1] if parts == ("self",) else prefixes[-1] + parts
                if path:
                    yield path, alias[0].removeprefix("r#") if alias else path[-1]
            if end == "}" and len(prefixes) > 1:
                prefixes.pop()


def _path_pattern(path: tuple[str, ...]) -> str:
    return r"(?<![\w:#.])" + r"\s*::\s*".join(r"(?:r#)?" + re.escape(part) for part in path)


class MetadataImports:
    """Bindings introduced in one source file, including grouped and renamed imports."""

    def __init__(self, code: str) -> None:
        self.modules: set[tuple[str, ...]] = {_METADATA}
        self.items: dict[str, str] = {}
        for path, name in _imports(code):
            if name == "_":
                continue
            if path == _METADATA:
                self.modules.add((name,))
            elif path[:-1] == _METADATA:
                self.items[name] = path[-1]

    def exposes(self, declaration: str) -> bool:
        """Check a public re-export or a reference in a public signature."""
        if re.match(r"pub\s+use\b", declaration):
            return any(
                path[0] in self.items or any(path[:len(mod)] == mod for mod in self.modules)
                for path, _ in _imports(declaration)
            )
        return any(
            re.search(_path_pattern(module) + r"\s*::", declaration)
            for module in self.modules
        ) or any(
            re.search(_path_pattern((name,)) + r"\b", declaration)
            for name in self.items if name != "*"
        )

    def call_pattern(self, function: str) -> re.Pattern[str]:
        """Match only calls through the codec module or the imported function."""
        paths = {(*module, function) for module in self.modules}
        for name, item in self.items.items():
            if item == function:
                paths.add((name,))
            elif item == "*":
                paths.add((function,))
        alternatives = "|".join(_path_pattern(path) for path in sorted(paths))
        return re.compile(rf"(?:{alternatives})\s*\(")
