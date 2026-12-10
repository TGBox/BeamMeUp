"""Conversion of PowerPoint presentations (.pptx) into LaTeX Beamer projects."""

from src.converter.document import convert
from src.converter.options import ConversionOptions, Mode
from src.converter.report import ConversionResult, ConversionWarning

__all__ = ["ConversionOptions", "ConversionResult", "ConversionWarning", "Mode", "convert"]
