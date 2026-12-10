"""Small helpers for producing LaTeX source."""

import unicodedata

_SPECIAL = {
    "\\": r"\textbackslash{}",
    "&": r"\&",
    "%": r"\%",
    "$": r"\$",
    "#": r"\#",
    "_": r"\_",
    "{": r"\{",
    "}": r"\}",
    "~": r"\textasciitilde{}",
    "^": r"\textasciicircum{}",
    "€": r"\euro{}",
    "\u000b": r"\newline{}",  # vertical tab = soft line break in PowerPoint
    " ": "~",
}

EMU_PER_CM = 360000


def escape(text: str) -> str:
    """Escape characters that have a special meaning in LaTeX."""
    return "".join(_SPECIAL.get(char, char) for char in text)


def escape_url(url: str) -> str:
    """Escape a URL for use in \\href."""
    return url.replace("\\", "/").replace("%", r"\%").replace("#", r"\#")


def emu_to_cm(value: float, scale: float) -> float:
    return round(value / EMU_PER_CM * scale, 3)


def color_name(rgb: str) -> str:
    """Return an inline xcolor specification for a hex RGB string."""
    return f"[HTML]{{{rgb.upper()}}}"


def define_color(rgb: str) -> tuple[str, str]:
    """Return (\\definecolor command, color name) for use in TikZ options."""
    name = f"bmu{rgb.upper()}"
    return rf"\definecolor{{{name}}}{{HTML}}{{{rgb.upper()}}}", name


# Characters pdflatex (utf8 + T1 + TS1) typesets without extra setup, beyond Latin-1
# and Latin Extended-A.
_NATIVE = set("–—‘’‚“”„†‡•…‰‹›€™")

# Replacements for common symbols that pdflatex does not know (amssymb is loaded by beamer).
_SYMBOLS = {
    "→": r"\ensuremath{\rightarrow}",
    "←": r"\ensuremath{\leftarrow}",
    "↔": r"\ensuremath{\leftrightarrow}",
    "↑": r"\ensuremath{\uparrow}",
    "↓": r"\ensuremath{\downarrow}",
    "⇒": r"\ensuremath{\Rightarrow}",
    "⇐": r"\ensuremath{\Leftarrow}",
    "⇔": r"\ensuremath{\Leftrightarrow}",
    "⇄": r"\ensuremath{\rightleftarrows}",
    "⇆": r"\ensuremath{\leftrightarrows}",
    "➔": r"\ensuremath{\rightarrow}",
    "➜": r"\ensuremath{\rightarrow}",
    "✓": r"\ensuremath{\checkmark}",
    "✔": r"\ensuremath{\checkmark}",
    "✗": r"\ensuremath{\times}",
    "✘": r"\ensuremath{\times}",
    "≤": r"\ensuremath{\leq}",
    "≥": r"\ensuremath{\geq}",
    "≠": r"\ensuremath{\neq}",
    "≈": r"\ensuremath{\approx}",
    "∞": r"\ensuremath{\infty}",
    "−": r"\ensuremath{-}",
    "■": r"\ensuremath{\blacksquare}",
    "▪": r"\ensuremath{\blacksquare}",
    "□": r"\ensuremath{\square}",
    "●": r"\ensuremath{\bullet}",
    "○": r"\ensuremath{\circ}",
    "★": r"\ensuremath{\bigstar}",
    "☆": r"\ensuremath{\star}",
    "◆": r"\ensuremath{\blacklozenge}",
    "▶": r"\ensuremath{\blacktriangleright}",
    "►": r"\ensuremath{\blacktriangleright}",
    " ": r"\,",
    "\u200b": "",
    "﻿": "",
}
_PLACEHOLDER = r"\fbox{\tiny ?}"


def _is_native(char: str) -> bool:
    return ord(char) < 0x180 or char in _NATIVE


def _greek(char: str) -> str | None:
    try:
        name = unicodedata.name(char)
    except ValueError:
        return None
    for prefix, upper in (("GREEK SMALL LETTER ", False), ("GREEK CAPITAL LETTER ", True)):
        if name.startswith(prefix):
            letter = name.removeprefix(prefix).lower()
            if not letter.isalpha():
                return None
            command = letter.capitalize() if upper else letter
            if upper and command in ("Alpha", "Beta", "Epsilon", "Zeta", "Eta", "Iota"):
                return None
            return rf"\ensuremath{{\{command}}}"
    return None


def unicode_declarations(document: str) -> tuple[list[str], list[str]]:
    """\\DeclareUnicodeCharacter lines for characters pdflatex cannot typeset.

    Returns the preamble lines and the characters that had no sensible
    replacement (shown as a small box and reported to the user).
    """
    declarations: list[str] = []
    unknown: list[str] = []
    for char in sorted({c for c in document if not _is_native(c)}):
        replacement = _SYMBOLS.get(char) or _greek(char)
        if replacement is None:
            replacement = _PLACEHOLDER
            unknown.append(char)
        declarations.append(rf"\DeclareUnicodeCharacter{{{ord(char):04X}}}{{{replacement}}}")
    return declarations, unknown
