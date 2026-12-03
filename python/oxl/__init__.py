"Minimal, preservation-first Excel (.xlsx) library in Rust with thin Python bindings."
# - publish: false

from ._native import DuplicateKeyError, NotFoundError, OxlError, UnsupportedError, __version__
from .build import *
from .views import *

__all__ = [
    "__version__", "Workbook", "Sheet", "Cell", "Range", "Table", "TableRow", "Tables",
    "SheetXml", "PackageView", "compare", "E", "XmlExpr", "e",
    "OxlError", "NotFoundError", "DuplicateKeyError", "UnsupportedError",
]
