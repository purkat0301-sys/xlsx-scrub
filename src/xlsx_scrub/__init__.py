"""Remove identifying metadata from .xlsx files."""
from .core import Finding, Options, ScrubError, clean, scan

__version__ = "0.1.0"
__all__ = ["Finding", "Options", "ScrubError", "clean", "scan"]
