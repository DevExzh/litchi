"""A runtime check that a value conforms to a declared type.

The JSON-shaped results of litchi_py (node views, capability reports, view
JSON, ...) are ``dict``/``list`` values described by the ``TypedDict``s of
``litchi_py.types``. ``violations(value, tp)`` walks a real result against
its declared type, recursively, and lists every place it does not conform:
a required key that is missing, a key the type does not declare, a value of
the wrong type, a text outside a ``Literal``. The conformance tests assert
that the list is empty.

Supported: ``None``, ``bool``, ``int``, ``float`` (``int`` is accepted, as
the type checkers accept it), ``str``, ``bytes``, classes (by
``isinstance``), ``Literal``, ``Union``/``Optional``, ``List``/``Sequence``,
``Dict``/``Mapping``, ``Tuple``, ``TypedDict`` (with ``NotRequired`` and
``total=False``), and the recursive aliases and forward references the
types use.

This module is a helper, not a test module: its name does not match the
``test*.py`` discovery pattern.
"""

from __future__ import annotations

import collections.abc
import sys
import types
import typing
from typing import Dict, List, Literal, Mapping, Tuple, Union, cast

import typing_extensions

__all__ = ["violations"]

_NONE = type(None)


def _hints(typed_dict: type) -> Dict[str, object]:
    module = sys.modules[typed_dict.__module__]
    hints: Dict[str, object] = typing.get_type_hints(
        typed_dict, globalns=vars(module), include_extras=True
    )
    return hints


def _is_typed_dict(tp: object) -> bool:
    return isinstance(tp, type) and typing_extensions.is_typeddict(tp)


def _strip_required(tp: object) -> object:
    origin = typing_extensions.get_origin(tp)
    if origin in (typing_extensions.NotRequired, typing_extensions.Required):
        return typing_extensions.get_args(tp)[0]
    return tp


def _resolve(tp: object, module: str) -> object:
    if isinstance(tp, str):
        tp = typing.ForwardRef(tp)
    if isinstance(tp, typing.ForwardRef):
        namespace = vars(sys.modules[module])
        evaluated: object = eval(tp.__forward_arg__, namespace)  # noqa: S307 - type text of our own modules
        return evaluated
    return tp


def violations(value: object, tp: object, where: str = "$", module: str = "litchi_py.types") -> List[str]:
    """Every place ``value`` does not conform to ``tp``; empty when it does."""
    problems: List[str] = []
    _check(value, _resolve(tp, module), where, module, problems)
    return problems


def _check(value: object, tp: object, where: str, module: str, problems: List[str]) -> None:
    tp = _resolve(_strip_required(tp), module)
    origin = typing_extensions.get_origin(tp)
    args: Tuple[object, ...] = typing_extensions.get_args(tp)
    if tp is object:
        return
    if tp is None or tp is _NONE:
        if value is not None:
            problems.append(f"{where}: expected None, got {type(value).__name__}")
        return
    if origin is Literal:
        if not any(type(value) is type(arg) and value == arg for arg in args):
            problems.append(f"{where}: {value!r} is not one of the Literal's {len(args)} values")
        return
    if origin is Union or origin is types.UnionType:
        for arg in args:
            attempt: List[str] = []
            _check(value, arg, where, module, attempt)
            if not attempt:
                return
        problems.append(f"{where}: {value!r:.80} matches no member of {tp}")
        return
    if _is_typed_dict(tp):
        _check_typed_dict(value, cast(type, tp), where, problems)
        return
    if origin in (list, collections.abc.Sequence):
        if not isinstance(value, list):
            problems.append(f"{where}: expected a list, got {type(value).__name__}")
            return
        items = cast(List[object], value)
        for index, item in enumerate(items):
            _check(item, args[0], f"{where}[{index}]", module, problems)
        return
    if origin is tuple:
        if not isinstance(value, tuple):
            problems.append(f"{where}: expected a tuple, got {type(value).__name__}")
            return
        members = cast(Tuple[object, ...], value)
        if len(members) != len(args):
            problems.append(f"{where}: expected {len(args)} members, got {len(members)}")
            return
        for index, (item, arg) in enumerate(zip(members, args)):
            _check(item, arg, f"{where}[{index}]", module, problems)
        return
    if origin in (dict, collections.abc.Mapping):
        if not isinstance(value, dict):
            problems.append(f"{where}: expected a dict, got {type(value).__name__}")
            return
        mapping = cast(Mapping[object, object], value)
        for key, item in mapping.items():
            _check(key, args[0], f"{where}.<key {key!r}>", module, problems)
            _check(item, args[1], f"{where}.{key}", module, problems)
        return
    if tp is float:
        if type(value) not in (int, float):
            problems.append(f"{where}: expected float, got {type(value).__name__}")
        return
    if tp is int:
        if type(value) is not int:
            problems.append(f"{where}: expected int, got {type(value).__name__}")
        return
    if isinstance(tp, type):
        if not isinstance(value, tp):
            problems.append(f"{where}: expected {tp.__name__}, got {type(value).__name__}")
        return
    problems.append(f"{where}: the checker does not support the type {tp!r}")


def _check_typed_dict(value: object, tp: type, where: str, problems: List[str]) -> None:
    if not isinstance(value, dict):
        problems.append(f"{where}: expected a {tp.__name__} dict, got {type(value).__name__}")
        return
    mapping = cast(Dict[str, object], value)
    hints = _hints(tp)
    # ``__required_keys__`` cannot see ``NotRequired`` in postponed
    # annotations; the resolved hints can.
    total = bool(getattr(tp, "__total__", True))
    required = [
        key
        for key, hint in hints.items()
        if typing_extensions.get_origin(hint) is typing_extensions.Required
        or (total and typing_extensions.get_origin(hint) is not typing_extensions.NotRequired)
    ]
    for key in sorted(required):
        if key not in mapping:
            problems.append(f"{where}: {tp.__name__} misses its required key {key!r}")
    for key, item in mapping.items():
        if key not in hints:
            problems.append(f"{where}: {tp.__name__} does not declare the key {key!r}")
            continue
        _check(item, hints[key], f"{where}.{key}", tp.__module__, problems)
