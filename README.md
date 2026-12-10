# BeamMeUp

A python based app to convert PowerPoint presentations into LaTeX beamer presentations.

## Voraussetzungen

- Python 3.11+
- [uv](https://docs.astral.sh/uv/)
- Qt 6 (wird automatisch über uv installiert)

## Setup & Ausführung

```bash
uv sync

# GUI starten
uv run main
# oder:
uv run BeamMeUp

# Tests ausführen
uv run test

# Standalone-Exe mit PyInstaller bauen
uv run build

# PowerPoint auf der Kommandozeile umwandeln (optional gleich als PDF)
uv run convert vortrag.pptx [zielordner] [--modus presenter|effects|compatible] [--pdf]
```

## Modi

| Modus | Viewer | Inhalt |
| --- | --- | --- |
| `presenter` (Standard) | pdfpc (`pdfpc --notes=right vortrag.pdf`) | Notizen auf dem zweiten Bildschirm, Übergänge, Videos |
| `effects` | Acrobat Reader | Wie `presenter` ohne Notizen; flüssige Animationen und Klick-Trigger folgen |
| `compatible` | jeder PDF-Viewer | Nur Overlays und Links |

Was sich nicht exakt umsetzen lässt, wird angenähert und als Hinweis ausgegeben
(auch als `% BeamMeUp:`-Kommentar am Ende der .tex-Datei). Zum Kompilieren wird
`pdflatex` aus MiKTeX oder TeX Live benötigt.

## Framework

Dieses Projekt verwendet **PySide6**.

## Projektstruktur

```
BeamMeUp/
├── src/
│   ├── __init__.py
│   ├── converter/      # PowerPoint → Beamer (ohne GUI)
│   ├── main.py
│   ├── build.py
│   └── tools.py
├── tests/
│   ├── fixtures/       # Erzeugt die Test-Präsentationen
│   ├── test_converter.py
│   └── test_main.py
├── pyproject.toml
└── README.md
```