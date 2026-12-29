"""ropenpyxl: ultra-fast Excel reading and writing for Python.

ropenpyxl wraps Rust's calamine reader and rust_xlsxwriter writer behind a
Pythonic API that works as a drop-in alternative for common openpyxl and
XlsxWriter workflows.

* Source code: https://github.com/coffeecms/ropenpyxl
* Developed and maintained by MintSource: https://mintsource.dev

Example
-------
>>> import ropenpyxl as rp
>>> wb = rp.Workbook(write_only=True)
>>> ws = wb.add_worksheet("Sales")
>>> ws.append(["Region", "Revenue"])
>>> ws.append(["North", 1250.5])
>>> wb.save("sales.xlsx")  # doctest: +SKIP
>>> wb = rp.load_workbook("sales.xlsx", read_only=True)  # doctest: +SKIP
>>> list(wb["Sales"].iter_rows(values_only=True))  # doctest: +SKIP
[('Region', 'Revenue'), ('North', 1250.5)]
"""

from __future__ import annotations

from . import _core
from .cell import Cell
from .readonly import (
    ReadOnlyCell,
    ReadOnlyWorkbook,
    ReadOnlyWorksheet,
    load_workbook,
)
from .records import (
    copy_workbook,
    iter_excel,
    read_dataframe,
    read_excel,
    read_records,
    write_dataframe,
    write_excel,
    write_records,
)
from .styles import (
    Alignment,
    Border,
    Color,
    Font,
    Format,
    PatternFill,
    Protection,
    Side,
    StyleBundle,
    style_from_spec,
)
from .utils import (
    cell_name,
    column_index_from_string,
    coordinate_from_string,
    coordinate_to_tuple,
    get_column_letter,
    get_column_interval,
    normalize_color,
    parse_range,
    quote_sheetname,
    range_boundaries,
    range_to_string,
    xl_range,
    xl_rows,
)
from .workbook import DocumentProperties, Workbook
from .worksheet import CellRange, Worksheet, WriteOnlyWorksheet

__version__ = _core.__version__
__author__ = "MintSource"
__developer__ = "MintSource"
__license__ = "MIT"
__url__ = "https://github.com/coffeecms/ropenpyxl"
__repository_url__ = "https://github.com/coffeecms/ropenpyxl"
__developer_url__ = "https://mintsource.dev"
__project_urls__ = {
    "Homepage": "https://mintsource.dev/?utm_source=ropenpyxl&utm_medium=python_metadata&utm_campaign=ropenpyxl",
    "Repository": "https://github.com/coffeecms/ropenpyxl",
    "Documentation": "https://github.com/coffeecms/ropenpyxl#readme",
    "Issues": "https://github.com/coffeecms/ropenpyxl/issues",
    "Developer": "https://mintsource.dev/?utm_source=ropenpyxl&utm_medium=python_metadata&utm_campaign=ropenpyxl&utm_content=developer",
}

# A convenient module-level list of implemented Excel limits.
MAX_ROW = 1_048_576
MAX_COLUMN = 16_384

__all__ = [
    "Alignment",
    "Border",
    "Cell",
    "CellRange",
    "Color",
    "DocumentProperties",
    "Font",
    "Format",
    "MAX_COLUMN",
    "MAX_ROW",
    "PatternFill",
    "Protection",
    "ReadOnlyCell",
    "ReadOnlyWorkbook",
    "ReadOnlyWorksheet",
    "Side",
    "StyleBundle",
    "Workbook",
    "Worksheet",
    "WriteOnlyWorksheet",
    "__author__",
    "__developer__",
    "__developer_url__",
    "__license__",
    "__project_urls__",
    "__repository_url__",
    "__url__",
    "__version__",
    "cell_name",
    "column_index_from_string",
    "coordinate_from_string",
    "coordinate_to_tuple",
    "copy_workbook",
    "engine_version",
    "get_column_letter",
    "get_column_interval",
    "iter_excel",
    "load_workbook",
    "normalize_color",
    "parse_range",
    "quote_sheetname",
    "range_boundaries",
    "range_to_string",
    "read_dataframe",
    "read_excel",
    "read_records",
    "style_from_spec",
    "write_dataframe",
    "write_excel",
    "write_records",
    "xl_range",
    "xl_rows",
]

engine_version = _core.engine_version
