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

## Bedienung

Nach `uv run main` die .pptx-Datei ins Fenster ziehen oder über „Durchsuchen …“ wählen,
Modus und Beamer-Theme auswählen und auf **Umwandeln** klicken. Das Ergebnis landet
standardmäßig im Ordner `<name>_beamer` neben der Präsentation. Danach lassen sich Ordner
und PDF direkt öffnen oder (im Präsentermodus, falls installiert) mit pdfpc präsentieren.
Unter **Ansicht** gibt es das dunkle Design und den Vollbildmodus (F11).

## Themes

Neben den Standard-Themes von Beamer bringt BeamMeUp das Theme **webcur** mit
(Farben, Schrift Nunito, Radien und Logo aus dem data-al Design System). Für den
vollen Effekt „Folientitel im Beamer-Stil“ aktivieren (Kommandozeile:
`--theme webcur --beamer-titel`): Dann werden Folientitel zur Titelzeile des Themes und
die Titelfolie zur webcur-Titelseite. Theme-Datei und Logos werden neben die .tex-Datei kopiert.

## Modi

| Modus | Viewer | Inhalt |
| --- | --- | --- |
| `presenter` (Standard) | pdfpc (`pdfpc --notes=right vortrag.pdf`) | Notizen auf dem zweiten Bildschirm, Übergänge, Videos |
| `effects` | Acrobat Reader | Wie `presenter` ohne Notizen, dazu flüssige Animationen (Verblassen, Wischen, Zoomen, Hereinfliegen, Drehen, Bewegungspfade) und Klick-Trigger |
| `compatible` | jeder PDF-Viewer | Nur Overlays und Links |

Was sich nicht exakt umsetzen lässt, wird angenähert und als Hinweis ausgegeben
(auch als `% BeamMeUp:`-Kommentar am Ende der .tex-Datei). Zum Kompilieren wird
`pdflatex` aus MiKTeX oder TeX Live benötigt.

Im Effektmodus spielt jede Animation einmal ab, sobald die Folie im Acrobat Reader
erscheint (Paket `animate`). Klick-Trigger blenden Ebenen ein und aus (Paket
`ocgx2`), dafür entsteht kein zusätzlicher Klickschritt. Viewer ohne JavaScript
zeigen den Endzustand der Animation. MiKTeX installiert `animate` und `ocgx2`
beim ersten Kompilieren nach.

## Windows-Programm (.exe) bauen

```powershell
uv run build BeamMeUp.spec --noconfirm
```

Das Ergebnis liegt in `dist/BeamMeUp/BeamMeUp.exe` (mit dem Icon aus
`assets/BeamMeUp.ico`). Der ganze Ordner `dist/BeamMeUp` wird weitergegeben;
auf dem Zielrechner muss MiKTeX installiert sein, damit PDFs erstellt werden können.

## Framework

Dieses Projekt verwendet **PySide6**.

## Projektstruktur

```text
BeamMeUp/
├── src/
│   ├── __init__.py
│   ├── converter/      # PowerPoint → Beamer (ohne GUI)
│   ├── gui/            # PySide6-Oberfläche (Hauptfenster, Worker-Thread, Designs)
│   ├── main.py
│   ├── build.py
│   └── tools.py
├── tests/
│   ├── fixtures/       # Erzeugt die Test-Präsentationen
│   ├── test_converter.py
│   ├── test_gui.py
│   └── test_main.py
├── pyproject.toml
└── README.md
```
