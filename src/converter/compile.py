"""Compiles a generated .tex file to PDF with pdflatex (MiKTeX or TeX Live)."""

import re
import shutil
import subprocess
from dataclasses import dataclass
from pathlib import Path


@dataclass
class CompileOutcome:
    success: bool
    pdf_path: Path
    log_path: Path
    pages: int | None


def find_pdflatex() -> str | None:
    return shutil.which("pdflatex")


def compile_pdf(tex_path: Path, runs: int = 2, timeout: int = 300) -> CompileOutcome:
    """Run pdflatex twice (needed for links and notes) in the file's folder."""
    executable = find_pdflatex()
    if executable is None:
        raise FileNotFoundError("pdflatex wurde nicht gefunden. Ist MiKTeX installiert?")
    tex_path = Path(tex_path)
    log_path = tex_path.with_suffix(".log")
    success = True
    for _ in range(runs):
        process = subprocess.run(
            [executable, "-interaction=nonstopmode", "-halt-on-error", tex_path.name],
            cwd=tex_path.parent,
            capture_output=True,
            timeout=timeout,
            check=False,
            stdin=subprocess.DEVNULL,
            # No console window flashing up when run from the windowed .exe.
            creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
        )
        if process.returncode != 0:
            success = False
            break
    pages = None
    if log_path.exists():
        match = re.search(r"Output written on .*?\((\d+) pages?", log_path.read_text("latin-1"))
        pages = int(match.group(1)) if match else None
    return CompileOutcome(success, tex_path.with_suffix(".pdf"), log_path, pages)
