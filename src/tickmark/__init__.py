"""tickmark: tie every number in a PowerPoint deck back to its Excel model."""

__version__ = "0.1.0"

from .core import Result, check  # noqa: E402

__all__ = ["check", "Result", "__version__"]
