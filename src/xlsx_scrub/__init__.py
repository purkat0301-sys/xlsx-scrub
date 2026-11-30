"""Remove identifying metadata from .xlsx files."""
from .core import Finding, Options, ScrubError, clean, scan

__version__ = "0.2.0"
__all__ = ["Finding", "Options", "ScrubError", "clean", "scan"]
