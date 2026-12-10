"""Small helpers for producing LaTeX source."""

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
