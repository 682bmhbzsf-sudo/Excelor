"""Gestion des entrées/sorties et formats de fichiers de Mini-Excel."""

from .native_format import (
    NATIVE_EXTENSION,
    NATIVE_FORMAT_VERSION,
    NativeFormatError,
    load_workbook,
    save_workbook,
)

__all__ = [
    "NATIVE_EXTENSION",
    "NATIVE_FORMAT_VERSION",
    "NativeFormatError",
    "load_workbook",
    "save_workbook",
]
