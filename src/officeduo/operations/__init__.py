"""What a document that is open in a program can do: a group of rows for each kind."""

from officeduo.operations.cells import Chart, SpreadsheetOperations
from officeduo.operations.document import DocumentOperations
from officeduo.operations.slides import PresentationOperations
from officeduo.operations.table import (
    HELPER,
    TABLES,
    Opened,
    Operations,
    check,
    document_class,
    register,
    rows,
    tables,
)
from officeduo.operations.text import TextOperations

__all__ = [
    "HELPER",
    "TABLES",
    "Chart",
    "Opened",
    "Operations",
    "check",
    "document_class",
    "register",
    "rows",
    "tables",
]

for _built_in in (
    DocumentOperations,
    TextOperations,
    SpreadsheetOperations,
    PresentationOperations,
):
    register(_built_in)
