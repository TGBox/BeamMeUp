"""Runs the conversion (and optional PDF build) outside the UI thread."""

import subprocess
from dataclasses import dataclass
from pathlib import Path

from PySide6.QtCore import QObject, Signal, Slot

from src.converter import ConversionOptions, convert
from src.converter.compile import compile_pdf


@dataclass
class Job:
    pptx_path: Path
    output_dir: Path
    options: ConversionOptions
    build_pdf: bool


@dataclass
class JobResult:
    tex_path: Path
    warnings: list[str]
    pdf_path: Path | None = None
    error: str | None = None


class ConversionWorker(QObject):
    """Lives in a QThread; reports progress and the final result through signals."""

    progress = Signal(int, int, str)  # done, total, message
    finished = Signal(object)  # JobResult

    def __init__(self, job: Job) -> None:
        super().__init__()
        self._job = job

    @Slot()
    def run(self) -> None:
        job = self._job
        try:
            result = convert(
                job.pptx_path,
                job.output_dir,
                job.options,
                progress=lambda done, total: self.progress.emit(
                    done, total, f"Folie {min(done + 1, total)} von {total} wird umgewandelt …"
                ),
            )
        except Exception as error:  # noqa: BLE001 - every failure must reach the user
            self.finished.emit(JobResult(Path(), [], error=f"Umwandeln fehlgeschlagen: {error}"))
            return
        outcome = JobResult(result.tex_path, [str(w) for w in result.warnings])
        if job.build_pdf:
            self.progress.emit(0, 0, "PDF wird mit pdflatex erstellt …")
            try:
                compiled = compile_pdf(result.tex_path)
            except (OSError, subprocess.TimeoutExpired) as error:
                outcome.error = str(error)
            else:
                if compiled.success:
                    outcome.pdf_path = compiled.pdf_path
                else:
                    outcome.error = (
                        f"pdflatex meldet einen Fehler. Details in {compiled.log_path.name}."
                    )
        self.finished.emit(outcome)
