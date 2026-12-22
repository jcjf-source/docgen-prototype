"""Document generation from Word templates that use Windward-style tags."""
from .datasources import make_source
from .engine import Engine, Result
from .errors import DocgenError, Issue

__version__ = "0.1.0"
__all__ = ["Engine", "Result", "DocgenError", "Issue", "make_source", "__version__"]
