"""Generates the BeamMeUp test presentations.

Usage: uv run python tests/fixtures/make_fixtures.py <target folder>

python-pptx cannot write animations, transitions or click triggers itself, so
they are inserted here as raw PresentationML. Slide texts are German on
purpose: they are user content and exercise umlauts.
"""

import itertools
import shutil
import subprocess
import sys
from pathlib import Path

from lxml import etree
from PIL import Image, ImageDraw
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE
from pptx.oxml.ns import qn
from pptx.util import Cm, Pt

P_NS = "http://schemas.openxmlformats.org/presentationml/2006/main"
A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
P14_NS = "http://schemas.microsoft.com/office/powerpoint/2010/main"
NSDECL = f'xmlns:p="{P_NS}" xmlns:a="{A_NS}"'

LAYOUT_TITLE, LAYOUT_CONTENT, LAYOUT_TITLE_ONLY = 0, 1, 5

FILES = {
    "text": "01_text_und_struktur.pptx",
    "objects": "02_objekte.pptx",
    "animations": "03_animationen.pptx",
    "interaction": "04_interaktion.pptx",
}


def new_presentation() -> Presentation:
    presentation = Presentation()
    presentation.slide_width, presentation.slide_height = Cm(33.867), Cm(19.05)  # 16:9
    return presentation


def add_text(slide, text: str, x: float, y: float, w: float = 8, h: float = 2, size: int = 24):
    box = slide.shapes.add_textbox(Cm(x), Cm(y), Cm(w), Cm(h))
    box.text_frame.text = text
    box.text_frame.paragraphs[0].runs[0].font.size = Pt(size)
    return box


def set_notes(slide, text: str) -> None:
    slide.notes_slide.notes_text_frame.text = text


# ------------------------------------------------------------------ animations


class Timing:
    """Builds a <p:timing> element with a main sequence and optional click triggers."""

    def __init__(self) -> None:
        self._ids = itertools.count(3)
        self.clicks: list[list[str]] = []
        self.triggers: list[tuple[int, list[str]]] = []
        self.builds: dict[int, bool] = {}  # shape id -> built by paragraph

    def next_id(self) -> int:
        return next(self._ids)

    def _target(self, spid: int, paragraph: int | None = None) -> str:
        self.builds[spid] = self.builds.get(spid, False) or paragraph is not None
        if paragraph is None:
            return f'<p:spTgt spid="{spid}"/>'
        return (
            f'<p:spTgt spid="{spid}"><p:txEl><p:pRg st="{paragraph}" end="{paragraph}"/>'
            "</p:txEl></p:spTgt>"
        )

    def _visibility(self, spid: int, value: str, paragraph: int | None = None) -> str:
        return (
            f'<p:set><p:cBhvr><p:cTn id="{self.next_id()}" dur="1" fill="hold"><p:stCondLst>'
            f'<p:cond delay="0"/></p:stCondLst></p:cTn><p:tgtEl>{self._target(spid, paragraph)}'
            "</p:tgtEl><p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst>"
            f'</p:cBhvr><p:to><p:strVal val="{value}"/></p:to></p:set>'
        )

    def _effect(self, preset_id: int, preset_class: str, node: str, behavior: str) -> str:
        return (
            f'<p:par><p:cTn id="{self.next_id()}" presetID="{preset_id}" '
            f'presetClass="{preset_class}" presetSubtype="0" fill="hold" grpId="0" '
            f'nodeType="{node}"><p:stCondLst><p:cond delay="0"/></p:stCondLst>'
            f"<p:childTnLst>{behavior}</p:childTnLst></p:cTn></p:par>"
        )

    def _filter(self, spid: int, name: str, duration: int) -> str:
        return (
            f'<p:animEffect transition="in" filter="{name}"><p:cBhvr><p:cTn '
            f'id="{self.next_id()}" dur="{duration}"/><p:tgtEl>{self._target(spid)}</p:tgtEl>'
            "</p:cBhvr></p:animEffect>"
        )

    def appear(self, spid: int, node: str = "clickEffect", paragraph: int | None = None) -> str:
        return self._effect(1, "entr", node, self._visibility(spid, "visible", paragraph))

    def fade(self, spid: int, node: str = "clickEffect") -> str:
        behavior = self._visibility(spid, "visible") + self._filter(spid, "fade", 500)
        return self._effect(10, "entr", node, behavior)

    def wipe(self, spid: int, node: str = "clickEffect") -> str:
        behavior = self._visibility(spid, "visible") + self._filter(spid, "wipe(left)", 500)
        return self._effect(22, "entr", node, behavior)

    def disappear(self, spid: int, node: str = "clickEffect") -> str:
        return self._effect(1, "exit", node, self._visibility(spid, "hidden"))

    def spin(self, spid: int, node: str = "clickEffect") -> str:
        behavior = (
            f'<p:animRot by="21600000"><p:cBhvr><p:cTn id="{self.next_id()}" dur="1000" '
            f'fill="hold"/><p:tgtEl>{self._target(spid)}</p:tgtEl><p:attrNameLst>'
            "<p:attrName>r</p:attrName></p:attrNameLst></p:cBhvr></p:animRot>"
        )
        return self._effect(8, "emph", node, behavior)

    def motion(self, spid: int, path: str = "M 0 0 L 0.4 0.3 E", node: str = "clickEffect") -> str:
        behavior = (
            f'<p:animMotion origin="layout" path="{path}" pathEditMode="relative" ptsTypes="">'
            f'<p:cBhvr><p:cTn id="{self.next_id()}" dur="2000" fill="hold"/><p:tgtEl>'
            f"{self._target(spid)}</p:tgtEl><p:attrNameLst><p:attrName>ppt_x</p:attrName>"
            "<p:attrName>ppt_y</p:attrName></p:attrNameLst></p:cBhvr></p:animMotion>"
        )
        return self._effect(0, "path", node, behavior)

    def click(self, *effects: str) -> None:
        """One click; further effects in the same click start 'with previous'."""
        self.clicks.append(list(effects))

    def _group(self, effects: list[str], delay: str = "indefinite") -> str:
        return (
            f'<p:par><p:cTn id="{self.next_id()}" fill="hold"><p:stCondLst><p:cond '
            f'delay="{delay}"/></p:stCondLst><p:childTnLst><p:par><p:cTn id="{self.next_id()}" '
            'fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst>'
            f"{''.join(effects)}</p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:par>"
        )

    def xml(self) -> str:
        sequences = []
        main = "".join(self._group(effects) for effects in self.clicks)
        if main:
            sequences.append(
                '<p:seq concurrent="1" nextAc="seek"><p:cTn id="2" dur="indefinite" '
                f'nodeType="mainSeq"><p:childTnLst>{main}</p:childTnLst></p:cTn>'
                '<p:prevCondLst><p:cond evt="onPrev" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl>'
                '</p:cond></p:prevCondLst><p:nextCondLst><p:cond evt="onNext" delay="0">'
                "<p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:nextCondLst></p:seq>"
            )
        for trigger, effects in self.triggers:
            sequences.append(
                f'<p:seq concurrent="1" nextAc="seek"><p:cTn id="{self.next_id()}" '
                'restart="whenNotActive" fill="hold" evtFilter="cancelBubble" '
                'nodeType="interactiveSeq"><p:stCondLst><p:cond evt="onClick" delay="0">'
                f'<p:tgtEl><p:spTgt spid="{trigger}"/></p:tgtEl></p:cond></p:stCondLst>'
                '<p:endSync evt="end" delay="0"><p:rtn val="all"/></p:endSync>'
                f"<p:childTnLst>{self._group(effects, delay='0')}</p:childTnLst></p:cTn>"
                '<p:nextCondLst><p:cond evt="onClick" delay="0"><p:tgtEl>'
                f'<p:spTgt spid="{trigger}"/></p:tgtEl></p:cond></p:nextCondLst></p:seq>'
            )
        builds = "".join(
            f'<p:bldP spid="{spid}" grpId="0"'
            + (' build="p"' if by_paragraph else ' animBg="1"')
            + "/>"
            for spid, by_paragraph in self.builds.items()
        )
        return (
            f'<p:timing {NSDECL}><p:tnLst><p:par><p:cTn id="1" dur="indefinite" '
            f'restart="never" nodeType="tmRoot"><p:childTnLst>{"".join(sequences)}'
            f"</p:childTnLst></p:cTn></p:par></p:tnLst><p:bldLst>{builds}</p:bldLst></p:timing>"
        )


def _insert_slide_element(slide, element) -> None:
    """Insert transition/timing in schema order: cSld, clrMapOvr, transition, timing."""
    order = [qn("p:cSld"), qn("p:clrMapOvr"), qn("p:transition"), qn("p:timing")]
    position = order.index(element.tag)
    previous = None
    for child in slide._element:
        if child.tag in order[:position]:
            previous = child
    previous.addnext(element)


def set_timing(slide, timing: Timing) -> None:
    _insert_slide_element(slide, etree.fromstring(timing.xml()))


def set_transition(slide, effect_xml: str, speed: str = "med", advance_ms: int | None = None):
    attributes = f' spd="{speed}"' + (f' advTm="{advance_ms}"' if advance_ms else "")
    element = etree.fromstring(f"<p:transition {NSDECL}{attributes}>{effect_xml}</p:transition>")
    _insert_slide_element(slide, element)


def set_jump(shape, jump: str) -> None:
    """Click action 'nextslide', 'previousslide', 'firstslide' or 'lastslide'."""
    properties = shape._element.xpath("./*[1]/p:cNvPr")[0]
    properties.append(
        etree.fromstring(
            f'<a:hlinkClick {NSDECL} xmlns:r="{R_NS}" r:id="" '
            f'action="ppaction://hlinkshowjump?jump={jump}"/>'
        )
    )


def add_sections(presentation, sections: list[tuple[str, list[int]]]) -> None:
    ids = [entry.get("id") for entry in presentation.slides._sldIdLst]
    content = "".join(
        f'<p14:section name="{name}" id="{{0000000{index}-0000-0000-0000-000000000000}}">'
        "<p14:sldIdLst>"
        + "".join(f'<p14:sldId id="{ids[number]}"/>' for number in numbers)
        + "</p14:sldIdLst></p14:section>"
        for index, (name, numbers) in enumerate(sections)
    )
    presentation.part._element.append(
        etree.fromstring(
            f'<p:extLst {NSDECL} xmlns:p14="{P14_NS}"><p:ext '
            'uri="{521415D9-36F7-43E2-AB2F-B90AF26B5E84}">'
            f"<p14:sectionLst>{content}</p14:sectionLst></p:ext></p:extLst>"
        )
    )


# ------------------------------------------------------------------ assets


def make_image(path: Path, text: str, color: str) -> Path:
    image = Image.new("RGB", (800, 500), color)
    draw = ImageDraw.Draw(image)
    draw.rectangle([20, 20, 780, 480], outline="white", width=8)
    draw.text((60, 220), text, fill="white")
    image.save(path)
    return path


def make_video(path: Path) -> Path | None:
    """A 3 second test video, or None if ffmpeg is not available."""
    ffmpeg = shutil.which("ffmpeg")
    if ffmpeg is None:
        return None
    source = "testsrc=duration=3:size=640x360:rate=25"
    command = [ffmpeg, "-y", "-loglevel", "error", "-f", "lavfi", "-i", source]
    result = subprocess.run([*command, "-pix_fmt", "yuv420p", str(path)], check=False)
    return path if result.returncode == 0 else None


# ------------------------------------------------------------------ test cases


def make_text_case(target: Path) -> None:
    """Titles, sections, nested lists, formatting, notes, a hidden slide."""
    presentation = new_presentation()
    slide = presentation.slides.add_slide(presentation.slide_layouts[LAYOUT_TITLE])
    slide.shapes.title.text = "Testfall 01: Text und Struktur"
    slide.placeholders[1].text = "BeamMeUp Testpräsentation"
    set_notes(slide, "Notiz auf der Titelfolie.")

    slide = presentation.slides.add_slide(presentation.slide_layouts[LAYOUT_CONTENT])
    slide.shapes.title.text = "Aufzählung mit Ebenen"
    frame = slide.placeholders[1].text_frame
    frame.text = "Erste Ebene, Punkt A"
    for text, level in [
        ("Zweite Ebene A.1", 1),
        ("Dritte Ebene A.1.a", 2),
        ("Erste Ebene, Punkt B", 0),
        ("Sonderzeichen: & % $ # _ { } ~ ^ \\ äöü ß €", 0),
        ("Symbole: → ⇄ ✓ ≤ α Ω – „Zitat“ 🐍", 0),
    ]:
        paragraph = frame.add_paragraph()
        paragraph.text = text
        paragraph.level = level
    set_notes(slide, "Sprechernotiz mit Umlauten: Größe, Übergang.")

    slide = presentation.slides.add_slide(presentation.slide_layouts[LAYOUT_TITLE_ONLY])
    slide.shapes.title.text = "Formatierung und freie Textfelder"
    box = slide.shapes.add_textbox(Cm(2), Cm(5), Cm(20), Cm(6))
    paragraph = box.text_frame.paragraphs[0]
    styles = [
        ("fett ", {"bold": True}),
        ("kursiv ", {"italic": True}),
        ("unterstrichen ", {"underline": True}),
        ("rot ", {"color": RGBColor(0xC0, 0, 0)}),
        ("groß", {"size": 40}),
    ]
    for text, style in styles:
        run = paragraph.add_run()
        run.text = text
        run.font.size = Pt(style.get("size", 24))
        run.font.bold = style.get("bold")
        run.font.italic = style.get("italic")
        run.font.underline = style.get("underline")
        if "color" in style:
            run.font.color.rgb = style["color"]
    add_text(slide, "Textfeld unten rechts", 22, 14, w=10)

    slide = presentation.slides.add_slide(presentation.slide_layouts[LAYOUT_TITLE_ONLY])
    slide.shapes.title.text = "Ausgeblendete Folie"
    slide._element.set("show", "0")

    slide = presentation.slides.add_slide(presentation.slide_layouts[LAYOUT_CONTENT])
    slide.shapes.title.text = "Nummerierte Liste"
    frame = slide.placeholders[1].text_frame
    frame.text = "Schritt eins"
    for text in ["Schritt zwei", "Schritt drei"]:
        frame.add_paragraph().text = text
    for paragraph in frame.paragraphs:
        numbering = etree.fromstring(f'<a:buAutoNum {NSDECL} type="arabicPeriod"/>')
        paragraph._p.get_or_add_pPr().insert(0, numbering)

    add_sections(presentation, [("Einleitung", [0, 1]), ("Hauptteil", [2, 3, 4])])
    presentation.save(target / FILES["text"])


def make_objects_case(target: Path, assets: Path) -> None:
    """Table with merged cells, pictures, shapes, a group and a chart."""
    presentation = new_presentation()
    slide = presentation.slides.add_slide(presentation.slide_layouts[LAYOUT_TITLE_ONLY])
    slide.shapes.title.text = "Tabelle mit verbundenen Zellen"
    table = slide.shapes.add_table(4, 3, Cm(3), Cm(5), Cm(24), Cm(8)).table
    data = [
        ["Quartal", "Umsatz", "Kommentar"],
        ["Q1", "1.200 €", "gut"],
        ["Q2", "1.450 €", ""],
        ["Summe", "2.650 €", ""],
    ]
    for row, values in enumerate(data):
        for column, value in enumerate(values):
            table.cell(row, column).text = value
    table.cell(1, 2).merge(table.cell(2, 2))
    table.cell(1, 2).text = "verbunden (2 Zeilen)"
    table.cell(3, 1).fill.solid()
    table.cell(3, 1).fill.fore_color.rgb = RGBColor(0xFF, 0xE0, 0x80)

    slide = presentation.slides.add_slide(presentation.slide_layouts[LAYOUT_TITLE_ONLY])
    slide.shapes.title.text = "Bilder"
    png = make_image(assets / "bild_a.png", "Bild A (PNG)", "#1f4e79")
    slide.shapes.add_picture(str(png), Cm(2), Cm(5), width=Cm(13))
    jpg = assets / "bild_b.jpg"
    Image.open(make_image(assets / "bild_b.png", "Bild B (JPG, beschnitten)", "#7f3f00")).save(jpg)
    picture = slide.shapes.add_picture(str(jpg), Cm(18), Cm(5), width=Cm(13))
    picture.crop_left = 0.1
    picture.crop_right = 0.1

    slide = presentation.slides.add_slide(presentation.slide_layouts[LAYOUT_TITLE_ONLY])
    slide.shapes.title.text = "Formen, Pfeile und Gruppe"
    shape = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Cm(2), Cm(5), Cm(7), Cm(3))
    shape.text = "Rechteck"
    shape = slide.shapes.add_shape(MSO_SHAPE.OVAL, Cm(13), Cm(5), Cm(6), Cm(3))
    shape.text = "Ellipse"
    shape.fill.solid()
    shape.fill.fore_color.rgb = RGBColor(0x2E, 0x8B, 0x57)
    slide.shapes.add_shape(MSO_SHAPE.RIGHT_ARROW, Cm(9.5), Cm(5.8), Cm(3), Cm(1.4))
    slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Cm(2), Cm(10), Cm(30), Cm(10))
    group = slide.shapes.add_group_shape()
    group.shapes.add_shape(MSO_SHAPE.RECTANGLE, Cm(22), Cm(12), Cm(4), Cm(2)).text = "Gruppe 1"
    group.shapes.add_shape(MSO_SHAPE.RECTANGLE, Cm(27), Cm(12), Cm(4), Cm(2)).text = "Gruppe 2"

    slide = presentation.slides.add_slide(presentation.slide_layouts[LAYOUT_TITLE_ONLY])
    slide.shapes.title.text = "Säulendiagramm"
    chart_data = CategoryChartData()
    chart_data.categories = ["Q1", "Q2", "Q3", "Q4"]
    chart_data.add_series("2025", (12, 15, 11, 18))
    chart_data.add_series("2026", (14, 17, 16, 21))
    slide.shapes.add_chart(
        XL_CHART_TYPE.COLUMN_CLUSTERED, Cm(3), Cm(4.5), Cm(27), Cm(13), chart_data
    )
    presentation.save(target / FILES["objects"])


def make_animations_case(target: Path) -> None:
    """Click animations of every class, with previous, by paragraph, transitions."""
    presentation = new_presentation()

    slide = presentation.slides.add_slide(presentation.slide_layouts[LAYOUT_TITLE_ONLY])
    slide.shapes.title.text = "Eingänge: Erscheinen, Verblassen, Wischen"
    first = add_text(slide, "1. Klick: Erscheinen", 2, 5)
    second = add_text(slide, "2. Klick: Verblassen", 2, 8)
    together = add_text(slide, "2. Klick (mit vorheriger): Wischen", 14, 8, w=14)
    third = add_text(slide, "3. Klick: Erscheinen", 2, 11)
    timing = Timing()
    timing.click(timing.appear(first.shape_id))
    timing.click(timing.fade(second.shape_id), timing.wipe(together.shape_id, node="withEffect"))
    timing.click(timing.appear(third.shape_id))
    set_timing(slide, timing)
    set_transition(slide, "<p:fade/>")

    slide = presentation.slides.add_slide(presentation.slide_layouts[LAYOUT_CONTENT])
    slide.shapes.title.text = "Absatzweise Aufzählung"
    frame = slide.placeholders[1].text_frame
    frame.text = "Punkt 1"
    for number in (2, 3):
        frame.add_paragraph().text = f"Punkt {number}"
    timing = Timing()
    for index in range(3):
        timing.click(timing.appear(slide.placeholders[1].shape_id, paragraph=index))
    set_timing(slide, timing)
    set_transition(slide, '<p:wipe dir="r"/>')

    slide = presentation.slides.add_slide(presentation.slide_layouts[LAYOUT_TITLE_ONLY])
    slide.shapes.title.text = "Ausgang, Hervorheben, Bewegungspfad"
    leaving = add_text(slide, "1. Klick: verschwindet", 2, 5, w=10)
    wheel = slide.shapes.add_shape(MSO_SHAPE.PENTAGON, Cm(14), Cm(5), Cm(4), Cm(4))
    wheel.text = "dreht"
    ball = slide.shapes.add_shape(MSO_SHAPE.OVAL, Cm(2), Cm(11), Cm(3), Cm(3))
    ball.text = "fährt"
    timing = Timing()
    timing.click(timing.disappear(leaving.shape_id))
    timing.click(timing.spin(wheel.shape_id))
    timing.click(timing.motion(ball.shape_id))
    set_timing(slide, timing)
    set_transition(slide, '<p:split orient="vert" dir="in"/>', speed="slow")

    slide = presentation.slides.add_slide(presentation.slide_layouts[LAYOUT_TITLE_ONLY])
    slide.shapes.title.text = "Automatisch weiter nach 5 Sekunden"
    add_text(slide, "Diese Folie hat Übergang 'Auflösen' und wechselt nach 5 s.", 2, 6, w=28)
    set_transition(slide, "<p:dissolve/>", advance_ms=5000)
    presentation.save(target / FILES["animations"])


def make_interaction_case(target: Path, assets: Path) -> None:
    """Links, jumps, navigation buttons, a click trigger and a video."""
    presentation = new_presentation()
    layout = presentation.slide_layouts[LAYOUT_TITLE_ONLY]
    start, middle, end = (presentation.slides.add_slide(layout) for _ in range(3))
    start.shapes.title.text = "Links und Sprünge"
    middle.shapes.title.text = "Klick-Trigger"
    end.shapes.title.text = "Video und Zurück"

    link = add_text(start, "Webseite (Link im Text)", 2, 5, w=12)
    link.text_frame.paragraphs[0].runs[0].hyperlink.address = "https://ctan.org/pkg/beamer"
    buttons = ["Zu Folie 3", "Nächste Folie", "Letzte Folie"]
    for index, text in enumerate(buttons):
        button = start.shapes.add_shape(
            MSO_SHAPE.ROUNDED_RECTANGLE, Cm(2 + 9 * index), Cm(10), Cm(8), Cm(2)
        )
        button.text = text
        if index == 0:
            button.click_action.target_slide = end
        else:
            set_jump(button, "nextslide" if index == 1 else "lastslide")

    button = middle.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Cm(2), Cm(5), Cm(8), Cm(2))
    button.text = "Klick mich"
    answer = add_text(middle, "Erscheint nur nach Klick auf den Knopf", 13, 5, w=18)
    plain = add_text(middle, "Normaler Klick-Schritt", 2, 10, w=12)
    timing = Timing()
    timing.click(timing.appear(plain.shape_id))
    timing.triggers.append((button.shape_id, [timing.appear(answer.shape_id)]))
    set_timing(middle, timing)

    video = make_video(assets / "testvideo.mp4")
    if video is not None:
        poster = make_image(assets / "poster.png", "Testvideo (3 s)", "#333333")
        end.shapes.add_movie(
            str(video),
            Cm(2),
            Cm(4.5),
            Cm(16),
            Cm(9),
            poster_frame_image=str(poster),
            mime_type="video/mp4",
        )
    back = end.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Cm(22), Cm(14), Cm(8), Cm(2))
    back.text = "Zum Anfang"
    set_jump(back, "firstslide")
    presentation.save(target / FILES["interaction"])


def make_all(target: Path) -> dict[str, Path]:
    target.mkdir(parents=True, exist_ok=True)
    assets = target / "_material"
    assets.mkdir(exist_ok=True)
    make_text_case(target)
    make_objects_case(target, assets)
    make_animations_case(target)
    make_interaction_case(target, assets)
    return {key: target / name for key, name in FILES.items()}


if __name__ == "__main__":
    paths = make_all(Path(sys.argv[1] if len(sys.argv) > 1 else ".").resolve())
    print("Testfälle geschrieben nach", next(iter(paths.values())).parent)
