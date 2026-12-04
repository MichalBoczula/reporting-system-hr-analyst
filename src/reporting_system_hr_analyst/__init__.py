"""Public HR Analyst package."""

from .analysis import HRAnalysis, analyze
from .workbooks import WorkbookError

__all__ = ["HRAnalysis", "WorkbookError", "analyze"]
