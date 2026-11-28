"""The exceptions litchi_py raises: one ``LitchiError`` base class that carries
the unified error's ``code``, ``message``, ``suggestion`` and ``item``, and one
subclass per error family.

Every family class also derives from the built-in exception Python code
already catches for that kind of failure, so ``except OSError`` and
``except ValueError`` keep working:

==================  ==============  =====================================================
Class               Built-in base   Codes
==================  ==============  =====================================================
LitchiError         Exception       every code no family below claims
PathError           LookupError     not_found, path_not_found, zero_matches,
                                    out_of_range, range_target_not_found, invalid_path,
                                    invalid_selector, invalid_xpath, unsupported_path,
                                    bare_selector_rejected
PropertyError       ValueError      invalid_value, unsupported_property, missing_property,
                                    duplicate_name, invalid_argument, missing_argument,
                                    invalid_json, corrupt_batch
UnsupportedError    ValueError      unsupported_format, unsupported_capability,
                                    unsupported_element, unsupported_type,
                                    unsupported_command
IoError             OSError         file_not_found, file_locked, file_exists,
                                    file_required, io_error
CorruptFileError    ValueError      corrupt_file, invalid_input
ProtectedError      ValueError      document_protected
==================  ==============  =====================================================

The Rust extension picks the class from the code (``error_class``) and raises
it with the code as an ``ErrorCode`` member.
"""

from __future__ import annotations

from typing import ClassVar, Dict, Optional, Tuple, Type

from ._enums import ErrorCode

__all__ = [
    "CorruptFileError",
    "IoError",
    "LitchiError",
    "PathError",
    "PropertyError",
    "ProtectedError",
    "UnsupportedError",
    "error_class",
]


class LitchiError(Exception):
    """Base class of the errors litchi_py raises for a file it cannot open,
    read, edit or save.

    ``str()`` gives the message, followed by the suggestion when there is one.
    Each family subclass also derives from the built-in exception that fits it,
    so ``except OSError`` and ``except ValueError`` keep working.
    """

    default_code: ClassVar[ErrorCode] = ErrorCode.InternalError
    """The code an instance gets when it is created without one."""

    def __init__(
        self,
        message: str,
        code: Optional[ErrorCode] = None,
        suggestion: Optional[str] = None,
        item: Optional[int] = None,
    ) -> None:
        """Create an error; ``code`` defaults to the class's ``default_code``."""
        super().__init__(message)
        self._code: ErrorCode = type(self).default_code if code is None else code
        self._message = message
        self._suggestion = suggestion
        self._item = item

    @property
    def code(self) -> ErrorCode:
        """The stable error code, for example ``ErrorCode.UnsupportedFormat``;
        ``code.value`` is its wire spelling ("unsupported_format")."""
        return self._code

    @property
    def message(self) -> str:
        """The human-readable message."""
        return self._message

    @property
    def suggestion(self) -> Optional[str]:
        """How to recover, or None when there is no known way."""
        return self._suggestion

    @property
    def item(self) -> Optional[int]:
        """The zero-based index of the batch item or edit operation that
        failed, or None when the error is not about one."""
        return self._item

    def __str__(self) -> str:
        if self._suggestion is None:
            return self._message
        return f"{self._message} (suggestion: {self._suggestion})"

    def __reduce__(
        self,
    ) -> Tuple[Type[LitchiError], Tuple[str, ErrorCode, Optional[str], Optional[int]]]:
        return (type(self), (self._message, self._code, self._suggestion, self._item))


class PathError(LitchiError, LookupError):
    """A path or selector is malformed or resolves to nothing (codes such as
    "path_not_found", "invalid_path" and "out_of_range")."""

    default_code: ClassVar[ErrorCode] = ErrorCode.PathNotFound


class PropertyError(LitchiError, ValueError):
    """A property, argument or payload value is invalid, missing or not
    supported (codes such as "invalid_value" and "unsupported_property")."""

    default_code: ClassVar[ErrorCode] = ErrorCode.InvalidValue


class UnsupportedError(LitchiError, ValueError):
    """The input's format, or the requested operation, is not supported (codes
    "unsupported_format", "unsupported_capability", "unsupported_element",
    "unsupported_type" and "unsupported_command")."""

    default_code: ClassVar[ErrorCode] = ErrorCode.UnsupportedCapability


class IoError(LitchiError, OSError):
    """Reading or writing the file failed, or the file changed after it was
    opened (codes "file_not_found", "file_locked", "file_exists",
    "file_required" and "io_error")."""

    default_code: ClassVar[ErrorCode] = ErrorCode.IoError


class CorruptFileError(LitchiError, ValueError):
    """The file is malformed (codes "corrupt_file" and "invalid_input")."""

    default_code: ClassVar[ErrorCode] = ErrorCode.CorruptFile


class ProtectedError(LitchiError, ValueError):
    """The document is encrypted, signed or edit-protected, or a save would
    change its protection (code "document_protected")."""

    default_code: ClassVar[ErrorCode] = ErrorCode.DocumentProtected


_FAMILIES: Dict[ErrorCode, Type[LitchiError]] = {
    **dict.fromkeys(
        (
            ErrorCode.NotFound,
            ErrorCode.PathNotFound,
            ErrorCode.ZeroMatches,
            ErrorCode.OutOfRange,
            ErrorCode.RangeTargetNotFound,
            ErrorCode.InvalidPath,
            ErrorCode.InvalidSelector,
            ErrorCode.InvalidXpath,
            ErrorCode.UnsupportedPath,
            ErrorCode.BareSelectorRejected,
        ),
        PathError,
    ),
    **dict.fromkeys(
        (
            ErrorCode.InvalidValue,
            ErrorCode.UnsupportedProperty,
            ErrorCode.MissingProperty,
            ErrorCode.DuplicateName,
            ErrorCode.InvalidArgument,
            ErrorCode.MissingArgument,
            ErrorCode.InvalidJson,
            ErrorCode.CorruptBatch,
        ),
        PropertyError,
    ),
    **dict.fromkeys(
        (
            ErrorCode.UnsupportedFormat,
            ErrorCode.UnsupportedCapability,
            ErrorCode.UnsupportedElement,
            ErrorCode.UnsupportedType,
            ErrorCode.UnsupportedCommand,
        ),
        UnsupportedError,
    ),
    **dict.fromkeys(
        (
            ErrorCode.FileNotFound,
            ErrorCode.FileLocked,
            ErrorCode.FileExists,
            ErrorCode.FileRequired,
            ErrorCode.IoError,
        ),
        IoError,
    ),
    ErrorCode.CorruptFile: CorruptFileError,
    ErrorCode.InvalidInput: CorruptFileError,
    ErrorCode.DocumentProtected: ProtectedError,
}


def error_class(code: ErrorCode) -> Type[LitchiError]:
    """The exception class Litchi raises for ``code``: its family's class, or
    ``LitchiError`` for the codes no family claims (``limit_exceeded``,
    ``internal_error``, ``output_too_large``, ...)."""
    return _FAMILIES.get(code, LitchiError)
