"""See exactly what changed between two versions of an Excel file."""

from .compare import Change, compareWorkbooks
from .loader import LoadError, loadWorkbook

# Keep imports from the first release working.
compare_workbooks = compareWorkbooks
load_workbook = loadWorkbook

__all__ = ["Change", "LoadError", "compareWorkbooks", "loadWorkbook", "compare_workbooks", "load_workbook"]
__version__ = "0.2.1"
