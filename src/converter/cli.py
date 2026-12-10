"""Command line interface: beammeup-convert <datei.pptx> [zielordner] [--modus ...]."""

import argparse
import sys
from pathlib import Path

from src.converter import ConversionOptions, Mode, convert
from src.converter.compile import compile_pdf


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="PowerPoint in LaTeX Beamer umwandeln.")
    parser.add_argument("pptx", type=Path, help="PowerPoint-Datei (.pptx)")
    parser.add_argument("ziel", type=Path, nargs="?", help="Zielordner (Standard: <name>_beamer)")
    parser.add_argument(
        "--modus",
        choices=[mode.value for mode in Mode],
        default=Mode.PRESENTER.value,
        help="presenter (pdfpc), effects (Acrobat) oder compatible (jeder Viewer)",
    )
    parser.add_argument(
        "--ausgeblendete", action="store_true", help="Ausgeblendete Folien übernehmen"
    )
    parser.add_argument("--theme", default="default", help="Beamer-Theme, z. B. webcur oder Madrid")
    parser.add_argument(
        "--beamer-titel",
        action="store_true",
        help="Folientitel als Beamer-Titel setzen (Theme bestimmt das Aussehen)",
    )
    parser.add_argument("--pdf", action="store_true", help="Anschließend mit pdflatex kompilieren")
    args = parser.parse_args(argv)

    target = args.ziel or args.pptx.with_name(args.pptx.stem + "_beamer")
    options = ConversionOptions(
        mode=Mode(args.modus),
        include_hidden_slides=args.ausgeblendete,
        use_frame_titles=args.beamer_titel,
        beamer_theme=args.theme,
    )
    result = convert(args.pptx, target, options)
    print(f"LaTeX-Datei geschrieben: {result.tex_path}")
    for warning in result.warnings:
        print(f"  Hinweis: {warning}")
    if args.pdf:
        outcome = compile_pdf(result.tex_path)
        if not outcome.success:
            print(f"Kompilieren fehlgeschlagen, siehe {outcome.log_path}")
            return 1
        print(f"PDF geschrieben: {outcome.pdf_path} ({outcome.pages} Seiten)")
    return 0


if __name__ == "__main__":
    sys.exit(main())
