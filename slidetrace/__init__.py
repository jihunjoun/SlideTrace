"""SlideTrace: trace the origin of slides across PPTX files using creation identifiers."""

__version__ = "1.1.1"

from .parser import parse_pptx, PptxFile, Slide, SlideObject  # noqa: F401
from .compare import compare_files, Comparison  # noqa: F401
