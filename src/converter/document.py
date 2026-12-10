"""Builds the complete Beamer document from a presentation."""

import shutil
from collections.abc import Callable
from pathlib import Path

from pptx import Presentation
from pptx.oxml.ns import qn

from src.converter.animations import build_plan
from src.converter.latex import EMU_PER_CM, define_color, escape, unicode_declarations
from src.converter.links import LinkResolver
from src.converter.options import ConversionOptions, Mode
from src.converter.report import ConversionResult, Report
from src.converter.shapes import ShapeConverter, SlideContext
from src.converter.text import TextConverter
from src.converter.theme import ThemeColors
from src.converter.transitions import transition_commands

# Beamer page sizes in cm for the supported aspect ratios.
_ASPECT_RATIOS = {169: (16.0, 9.0), 1610: (16.0, 10.0), 43: (12.8, 9.6), 32: (13.5, 9.0)}
_P14 = "http://schemas.microsoft.com/office/powerpoint/2010/main"
_POINTS_PER_CM = 72.27 / 2.54


def _aspect_ratio(width: int, height: int, report: Report) -> int:
    ratio = width / height
    best = min(
        _ASPECT_RATIOS, key=lambda key: abs(_ASPECT_RATIOS[key][0] / _ASPECT_RATIOS[key][1] - ratio)
    )
    page_w, page_h = _ASPECT_RATIOS[best]
    if abs(page_w / page_h - ratio) > 0.02:
        report.warn(
            "Ungewöhnliches Folienformat, es wird das nächstliegende Beamer-Format genutzt."
        )
    return best


def _sections(presentation) -> dict[str, str]:
    """Map slide id (as string) to the name of the section it starts."""
    starts: dict[str, str] = {}
    for section in presentation.part._element.iter(f"{{{_P14}}}section"):
        ids = [slide.get("id") for slide in section.iter(f"{{{_P14}}}sldId")]
        if ids:
            starts[ids[0]] = section.get("name", "")
    return starts


def _is_hidden(slide) -> bool:
    return slide._element.get("show") in ("0", "false")


def _preamble(ratio: int, options: ConversionOptions) -> str:
    lines = [
        f"\\documentclass[aspectratio={ratio},xcolor=table]{{beamer}}",
        "% Erzeugt mit BeamMeUp. Stellen mit '% BeamMeUp:' wurden angenähert.",
        f"\\usetheme{{{options.beamer_theme}}}",
        r"\setbeamertemplate{navigation symbols}{}",
        r"\usepackage[T1]{fontenc}",
        r"\usepackage{lmodern}",
        r"\usepackage{eurosym}",
        r"\usepackage{graphicx}",
        r"\usepackage{array}",
        r"\usepackage{multirow}",
        r"\usepackage[absolute,overlay]{textpos}",
        r"\setlength{\TPHorizModule}{1cm}",
        r"\setlength{\TPVertModule}{1cm}",
        r"\usepackage{tikz}",
        r"\usetikzlibrary{shapes.geometric,shapes.arrows}",
        r"\usepackage{pgfplots}",
        r"\pgfplotsset{compat=1.18}",
        r"\newsavebox{\bmulinkbox}",
    ]
    if options.mode != Mode.COMPATIBLE:
        lines.append(r"\usepackage{multimedia}")
    if options.mode == Mode.EFFECTS:
        lines += [
            "% Effektmodus: Animationen und Klick-Trigger brauchen Acrobat Reader.",
            r"\usepackage{animate}",
            r"\usepackage{ocgx2}",
            r"\newsavebox{\bmuanimbox}",
            r"\newsavebox{\bmutriggerbox}",
        ]
    if options.mode == Mode.PRESENTER:
        lines += [
            r"\usepackage{pgfpages}",
            "% Notizen auf dem zweiten Bildschirm (pdfpc: --notes=right).",
            "% Zum Drucken ohne Notizen die folgende Zeile auskommentieren.",
            r"\setbeameroption{show notes on second screen=right}",
        ]
    return "\n".join(lines)


def _background(slide, theme: ThemeColors, output_dir: Path, number: int) -> list[str]:
    """Commands that set the slide background (own, layout or master) for one frame."""
    for source in (slide, slide.slide_layout, slide.slide_layout.slide_master):
        background = source._element.find(f"{qn('p:cSld')}/{qn('p:bg')}")
        if background is None:
            continue
        properties = background.find(qn("p:bgPr"))
        if properties is not None:
            blip = properties.find(f"{qn('a:blipFill')}/{qn('a:blip')}")
            if blip is not None and blip.get(qn("r:embed")):
                image = source.part.related_part(blip.get(qn("r:embed")))
                extension = str(image.partname).rsplit(".", 1)[-1].lower()
                if extension not in ("png", "jpg", "jpeg", "pdf"):
                    return []
                images = output_dir / "bilder"
                images.mkdir(exist_ok=True)
                name = f"hintergrund_folie{number}.{extension}"
                (images / name).write_bytes(image.blob)
                size = "width=\\paperwidth,height=\\paperheight"
                return [f"\\usebackgroundtemplate{{\\includegraphics[{size}]{{bilder/{name}}}}}"]
            color = theme.from_element(properties.find(qn("a:solidFill")))
        else:
            color = theme.from_element(background.find(qn("p:bgRef")))
        if color is None or color == "FFFFFF":
            return []
        definition, name = define_color(color)
        return [definition, f"\\setbeamercolor{{background canvas}}{{bg={name}}}"]
    return []


THEMES_DIR = Path(__file__).parent / "themes"


def bundled_themes() -> list[str]:
    """Names of the Beamer themes shipped with BeamMeUp (e.g. 'webcur')."""
    return sorted(
        path.stem.removeprefix("beamertheme") for path in THEMES_DIR.glob("beamertheme*.sty")
    )


def _copy_theme(name: str, output_dir: Path) -> None:
    """Copy a bundled theme and its assets next to the generated .tex file."""
    for path in THEMES_DIR.iterdir():
        if path.name == f"beamertheme{name}.sty" or path.name.startswith(f"{name}-"):
            shutil.copyfile(path, output_dir / path.name)


def _notes(slide) -> str:
    if not slide.has_notes_slide:
        return ""
    text = slide.notes_slide.notes_text_frame.text.strip()
    if not text:
        return ""
    paragraphs = [escape(line) for line in text.splitlines() if line.strip()]
    return "\\note{" + "\\par\n".join(paragraphs) + "}"


def convert(
    pptx_path: Path | str,
    output_dir: Path | str,
    options: ConversionOptions | None = None,
    progress: Callable[[int, int], None] | None = None,
) -> ConversionResult:
    """Convert a .pptx file into a Beamer project inside output_dir.

    progress, if given, is called with (finished slides, total slides).
    """
    options = options or ConversionOptions()
    output_dir = Path(output_dir)
    output_dir.mkdir(parents=True, exist_ok=True)
    report = Report()
    presentation = Presentation(str(pptx_path))
    theme = ThemeColors(presentation)

    ratio = _aspect_ratio(presentation.slide_width, presentation.slide_height, report)
    page_width = _ASPECT_RATIOS[ratio][0]
    slide_width_cm = presentation.slide_width / EMU_PER_CM
    scale = page_width / slide_width_cm
    font_scale = scale  # a 1 cm high glyph stays proportional to the page

    slides = [
        (number, slide)
        for number, slide in enumerate(presentation.slides, start=1)
        if options.include_hidden_slides or not _is_hidden(slide)
    ]
    hidden = len(presentation.slides) - len(slides)
    if hidden:
        report.warn(f"{hidden} ausgeblendete Folie(n) wurden übersprungen.")
    labels = {str(slide.part.partname): f"folie{number}" for number, slide in slides}
    links = LinkResolver(labels, report)
    default_style = presentation.part._element.find(qn("p:defaultTextStyle"))
    text = TextConverter(theme, links, font_scale, default_style)
    sections = _sections(presentation)

    body: list[str] = []
    document_title: str | None = None
    for done, (number, slide) in enumerate(slides):
        if progress is not None:
            progress(done, len(slides))
        report.slide = number
        section = sections.get(str(slide.slide_id))
        if section is not None:
            body.append(f"\\section{{{escape(section)}}}")
        plan = build_plan(slide, report, options.mode)
        context = SlideContext(
            number=number,
            slide=slide,
            plan=plan,
            options=options,
            theme=theme,
            links=links,
            text=text,
            report=report,
            output_dir=output_dir,
            slide_width_cm=page_width,
            slide_height_cm=presentation.slide_height / EMU_PER_CM * scale,
        )
        ShapeConverter(context, scale).convert_all()
        background = _background(slide, theme, output_dir, number)
        frame = [f"% Folie {number}"]
        if background:
            frame += ["{", *background]
        frame.append(f"\\begin{{frame}}[label=folie{number}]")
        if options.mode != Mode.COMPATIBLE:
            frame += transition_commands(slide, report)
        if context.title:
            frame.append(f"\\frametitle{{{context.title}}}")
        if context.title_page_title is not None:
            document_title = document_title or context.title_page_title
            frame.append(f"\\title{{{context.title_page_title}}}")
            frame.append(f"\\subtitle{{{context.title_page_subtitle or ''}}}")
            frame.append("\\titlepage")
        frame += [block for block in context.blocks if block]
        if plan.step_count > 1:
            # Makes sure Beamer creates every step, even if the last ones only hide content.
            frame.append(f"\\only<{plan.step_count}>{{}}")
        notes = _notes(slide)
        if notes:
            frame.append(notes)
        frame.append("\\end{frame}")
        if background:
            frame.append("}")
        body.append("\n".join(frame))
    report.slide = None
    if progress is not None:
        progress(len(slides), len(slides))

    declarations, unknown = unicode_declarations("\n".join(body))
    if unknown:
        characters = ", ".join(f"{char} (U+{ord(char):04X})" for char in unknown)
        report.warn(f"Zeichen ohne LaTeX-Entsprechung werden als Kästchen gezeigt: {characters}")
    document = "\n\n".join(
        [
            "\n".join(
                [
                    _preamble(ratio, options),
                    *declarations,
                    *([f"\\title{{{document_title}}}", "\\date{}"] if document_title else []),
                ]
            ),
            "\\begin{document}",
            *body,
            "\\end{document}",
        ]
    )
    for warning in report.warnings:
        document += f"\n% BeamMeUp: {warning}"
    if options.beamer_theme in bundled_themes():
        _copy_theme(options.beamer_theme, output_dir)
    tex_path = output_dir / (Path(pptx_path).stem + ".tex")
    tex_path.write_text(document + "\n", encoding="utf-8")
    return ConversionResult(tex_path=tex_path, warnings=report.warnings)
