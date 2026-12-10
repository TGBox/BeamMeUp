"""Options that control how a presentation is converted."""

from dataclasses import dataclass
from enum import Enum


class Mode(Enum):
    """Target viewer profile. Decides which PowerPoint features are emulated and how."""

    PRESENTER = "presenter"  # pdfpc: two screens, notes, transitions, videos; no JavaScript
    EFFECTS = "effects"  # Acrobat Reader: JavaScript animations and click triggers
    COMPATIBLE = "compatible"  # any PDF viewer: overlays and links only


@dataclass
class ConversionOptions:
    mode: Mode = Mode.PRESENTER
    include_hidden_slides: bool = False
    beamer_theme: str = "default"
    # True: slide titles become Beamer frame titles (theme decides the look).
    # False: titles stay where they are in PowerPoint (original look).
    use_frame_titles: bool = False
