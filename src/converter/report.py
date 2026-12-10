"""Collects warnings about content that could not be converted faithfully."""

from dataclasses import dataclass, field
from pathlib import Path


@dataclass(frozen=True)
class ConversionWarning:
    slide: int | None
    message: str

    def __str__(self) -> str:
        prefix = f"Folie {self.slide}: " if self.slide is not None else ""
        return prefix + self.message


@dataclass
class ConversionResult:
    tex_path: Path
    warnings: list[ConversionWarning] = field(default_factory=list)


class Report:
    """Mutable warning collector passed through the conversion."""

    def __init__(self) -> None:
        self.warnings: list[ConversionWarning] = []
        self.slide: int | None = None

    def warn(self, message: str) -> None:
        warning = ConversionWarning(self.slide, message)
        if warning not in self.warnings:
            self.warnings.append(warning)
