"""Converts the shapes of one slide into absolutely positioned LaTeX blocks."""

import io
from dataclasses import dataclass, field
from pathlib import Path

from PIL import Image
from pptx.enum.chart import XL_CHART_TYPE
from pptx.enum.shapes import MSO_AUTO_SHAPE_TYPE, MSO_SHAPE_TYPE, PP_PLACEHOLDER
from pptx.oxml.ns import qn

from src.converter import effects
from src.converter.animations import ANIMATED_ENTRANCES, AnimationPlan, overlay_spec
from src.converter.latex import EMU_PER_CM, color_name, define_color, escape
from src.converter.links import LinkResolver
from src.converter.options import ConversionOptions, Mode
from src.converter.report import Report
from src.converter.text import TextConverter
from src.converter.theme import ThemeColors

_TITLE_TYPES = {PP_PLACEHOLDER.TITLE, PP_PLACEHOLDER.CENTER_TITLE}
_NON_CONTENT_PLACEHOLDERS = {
    PP_PLACEHOLDER.DATE,
    PP_PLACEHOLDER.FOOTER,
    PP_PLACEHOLDER.SLIDE_NUMBER,
}
_TIKZ_SHAPES = {
    MSO_AUTO_SHAPE_TYPE.RECTANGLE: "rectangle",
    MSO_AUTO_SHAPE_TYPE.ROUNDED_RECTANGLE: "rectangle, rounded corners=4pt",
    MSO_AUTO_SHAPE_TYPE.OVAL: "ellipse",
    MSO_AUTO_SHAPE_TYPE.DIAMOND: "diamond",
    MSO_AUTO_SHAPE_TYPE.ISOSCELES_TRIANGLE: "isosceles triangle, shape border rotate=90",
    MSO_AUTO_SHAPE_TYPE.RIGHT_ARROW: "single arrow",
    MSO_AUTO_SHAPE_TYPE.LEFT_ARROW: "single arrow, shape border rotate=180",
    MSO_AUTO_SHAPE_TYPE.UP_ARROW: "single arrow, shape border rotate=90",
    MSO_AUTO_SHAPE_TYPE.DOWN_ARROW: "single arrow, shape border rotate=270",
    MSO_AUTO_SHAPE_TYPE.PENTAGON: "regular polygon, regular polygon sides=5",
    MSO_AUTO_SHAPE_TYPE.REGULAR_PENTAGON: "regular polygon, regular polygon sides=5",
    MSO_AUTO_SHAPE_TYPE.HEXAGON: "regular polygon, regular polygon sides=6",
}
_CHART_KINDS = {
    XL_CHART_TYPE.COLUMN_CLUSTERED: "ybar",
    XL_CHART_TYPE.COLUMN_STACKED: "ybar stacked",
    XL_CHART_TYPE.BAR_CLUSTERED: "xbar",
    XL_CHART_TYPE.BAR_STACKED: "xbar stacked",
    XL_CHART_TYPE.LINE: "line",
    XL_CHART_TYPE.LINE_MARKERS: "line",
}


@dataclass
class Box:
    """Position and size of a shape in cm on the Beamer page."""

    x: float
    y: float
    w: float
    h: float


@dataclass
class Transform:
    """Maps EMU coordinates of a (possibly grouped) shape to page centimeters."""

    scale: float
    offset_x: float = 0.0
    offset_y: float = 0.0
    factor_x: float = 1.0
    factor_y: float = 1.0

    def box(self, shape) -> Box:
        x = (self.offset_x + (shape.left or 0) * self.factor_x) / EMU_PER_CM * self.scale
        y = (self.offset_y + (shape.top or 0) * self.factor_y) / EMU_PER_CM * self.scale
        w = (shape.width or 0) * self.factor_x / EMU_PER_CM * self.scale
        h = (shape.height or 0) * self.factor_y / EMU_PER_CM * self.scale
        return Box(round(x, 3), round(y, 3), round(w, 3), round(h, 3))

    def child(self, group) -> "Transform":
        xfrm = group._element.find(f"{qn('p:grpSpPr')}/{qn('a:xfrm')}")
        off, ext = xfrm.find(qn("a:off")), xfrm.find(qn("a:ext"))
        ch_off, ch_ext = xfrm.find(qn("a:chOff")), xfrm.find(qn("a:chExt"))
        fx = int(ext.get("cx")) / max(int(ch_ext.get("cx")), 1) * self.factor_x
        fy = int(ext.get("cy")) / max(int(ch_ext.get("cy")), 1) * self.factor_y
        ox = self.offset_x + int(off.get("x")) * self.factor_x - int(ch_off.get("x")) * fx
        oy = self.offset_y + int(off.get("y")) * self.factor_y - int(ch_off.get("y")) * fy
        return Transform(self.scale, ox, oy, fx, fy)


@dataclass
class SlideContext:
    number: int
    slide: object
    plan: AnimationPlan
    options: ConversionOptions
    theme: ThemeColors
    links: LinkResolver
    text: TextConverter
    report: Report
    output_dir: Path
    slide_width_cm: float
    slide_height_cm: float
    title: str | None = None
    title_page_title: str | None = None
    title_page_subtitle: str | None = None
    blocks: list[str] = field(default_factory=list)
    media_count: int = 0


def _block(box: Box, content: str, spec: str | None) -> str:
    if spec == "0":
        return ""
    if spec:
        content = f"\\begin{{onlyenv}}<{spec}>\n{content}\n\\end{{onlyenv}}"
    return (
        f"\\begin{{textblock*}}{{{max(box.w, 0.01)}cm}}({box.x}cm,{box.y}cm)\n"
        f"{content}\n\\end{{textblock*}}"
    )


def _style_color(shape, ref: str, theme: ThemeColors) -> str | None:
    """Color from the shape's <p:style> reference (fillRef, lnRef, fontRef)."""
    style = shape._element.find(qn("p:style"))
    if style is None:
        return None
    return theme.from_element(style.find(qn(f"a:{ref}")))


class ShapeConverter:
    def __init__(self, context: SlideContext, scale: float) -> None:
        self.ctx = context
        self.root_transform = Transform(scale)

    # ---------------------------------------------------------------- entry
    def convert_all(self) -> None:
        for shape in self.ctx.slide.shapes:
            self.convert(shape, self.root_transform)

    def convert(self, shape, transform: Transform) -> None:
        try:
            self._convert(shape, transform)
        except Exception as error:  # noqa: BLE001 - one broken shape must not stop the slide
            self.ctx.report.warn(f"Objekt '{shape.name}' konnte nicht übernommen werden: {error}")

    def _convert(self, shape, transform: Transform) -> None:
        if shape.is_placeholder:
            kind = shape.placeholder_format.type
            if kind in _NON_CONTENT_PLACEHOLDERS:
                return
            if (
                kind == PP_PLACEHOLDER.TITLE
                and self.ctx.options.use_frame_titles
                and self.ctx.title is None
                and not self.ctx.plan.is_animated(shape.shape_id)
            ):
                self.ctx.title = self.ctx.text.inline(shape, self.ctx.slide.part, sized=False)
                return
            if (
                kind in (PP_PLACEHOLDER.CENTER_TITLE, PP_PLACEHOLDER.SUBTITLE)
                and self.ctx.options.use_frame_titles
                and not self.ctx.plan.is_animated(shape.shape_id)
            ):
                text = self.ctx.text.inline(shape, self.ctx.slide.part, sized=False)
                if kind == PP_PLACEHOLDER.CENTER_TITLE:
                    self.ctx.title_page_title = text
                else:
                    self.ctx.title_page_subtitle = text
                return
        shape_type = shape.shape_type
        if shape_type == MSO_SHAPE_TYPE.GROUP:
            child_transform = transform.child(shape)
            for child in shape.shapes:
                self.convert(child, child_transform)
            return
        if self._is_movie(shape):
            self._movie(shape, transform)
        elif shape_type == MSO_SHAPE_TYPE.PICTURE or (
            shape.is_placeholder and hasattr(shape, "image")
        ):
            self._picture(shape, transform)
        elif getattr(shape, "has_table", False) and shape.has_table:
            self._table(shape, transform)
        elif getattr(shape, "has_chart", False) and shape.has_chart:
            self._chart(shape, transform)
        elif shape_type == MSO_SHAPE_TYPE.LINE or shape._element.tag == qn("p:cxnSp"):
            self._line(shape, transform)
        elif shape_type == MSO_SHAPE_TYPE.AUTO_SHAPE and not shape.is_placeholder:
            if self._is_plain_text_box(shape):
                self._textbox(shape, transform)
            else:
                self._autoshape(shape, transform)
        elif getattr(shape, "has_text_frame", False) and shape.has_text_frame:
            self._textbox(shape, transform)
        elif shape_type == MSO_SHAPE_TYPE.GRAPHIC_FRAME or shape._element.tag == qn(
            "p:graphicFrame"
        ):
            self.ctx.report.warn(
                f"Objekt '{shape.name}' (z. B. SmartArt oder eingebettetes Objekt) entfällt."
            )
        else:
            self.ctx.report.warn(f"Objekt '{shape.name}' wird nicht unterstützt und entfällt.")

    # ---------------------------------------------------------- placement
    def _place(self, shape, box: Box, content: str) -> None:
        """Add content, honoring visibility and motion animations of the shape."""
        # Link commands cannot take paragraphs as argument, so box the content first.
        box_ref = r"\usebox{\bmulinkbox}"
        linked = self.ctx.links.wrap(self._click(shape), self.ctx.slide.part, box_ref)
        if linked != box_ref:
            content = f"\\begin{{lrbox}}{{\\bmulinkbox}}{content}\\end{{lrbox}}{linked}"
        if self.ctx.options.mode == Mode.EFFECTS:
            self._place_effects(shape, box, content)
            return
        plan = self.ctx.plan
        first, hidden = plan.visibility((shape.shape_id, None))
        last = None if hidden is None else hidden - 1
        motions = plan.motions.get(shape.shape_id, [])
        if not motions:
            self.ctx.blocks.append(_block(box, content, overlay_spec(first, last)))
            return
        width_cm = self.ctx.slide_width_cm
        height_cm = self.ctx.slide_height_cm
        positions = [(1, box.x, box.y)]
        for motion in sorted(motions, key=lambda m: m.step):
            positions.append(
                (motion.step, box.x + motion.dx * width_cm, box.y + motion.dy * height_cm)
            )
        for index, (start, x, y) in enumerate(positions):
            end = positions[index + 1][0] - 1 if index + 1 < len(positions) else None
            lo = max(start, first)
            hi = end if last is None else (last if end is None else min(end, last))
            if hi is not None and hi < lo:
                continue
            spec = overlay_spec(lo, hi) or None
            moved = Box(round(x, 3), round(y, 3), box.w, box.h)
            self.ctx.blocks.append(_block(moved, content, spec))

    # ------------------------------------------------------------ effects
    def _place_effects(self, shape, box: Box, content: str) -> None:
        """Effects mode: smooth animations (animate) and click triggers (ocgx2)."""
        plan = self.ctx.plan
        spid = shape.shape_id
        content = self._trigger_link(spid, content)
        first, hidden = plan.visibility((spid, None))
        last = None if hidden is None else hidden - 1
        events: dict[int, list] = {}
        entrance = plan.entrances.get((spid, None))
        if entrance is not None and entrance.kind in ANIMATED_ENTRANCES:
            events.setdefault(first, []).append(entrance)
        for motion in plan.motions.get(spid, []):
            events.setdefault(motion.step, []).append(motion)
        for spin in plan.spins.get(spid, []):
            events.setdefault(spin.step, []).append(spin)
        if not events:
            self._add_effect_block(spid, box, content, overlay_spec(first, last))
            return

        state = effects.State()
        start = first
        for step in sorted(events):
            if last is not None and step > last:
                break
            if step > start:
                self._add_static(spid, box, content, state, start, step - 1)
            animation = effects.Animation(
                events[step],
                state,
                self.ctx.slide_width_cm,
                self.ctx.slide_height_cm,
                box.y,
                box.h,
            )
            if step >= first:
                (x, y, w), latex = effects.render(
                    content, animation.poses(), box.x, box.y, box.w, box.h, animated=True
                )
                self._add_effect_block(
                    spid, Box(round(x, 3), round(y, 3), round(w, 3), box.h), latex, str(step)
                )
            state = animation.after()
            start = max(step + 1, first)
        end = plan.step_count if last is None else min(last, plan.step_count)
        if start <= end:
            self._add_static(spid, box, content, state, start, last)

    def _add_static(self, spid, box: Box, content: str, state, first: int, last) -> None:
        spec = overlay_spec(first, last)
        if not state.rotation % 360:
            moved = Box(round(box.x + state.dx, 3), round(box.y + state.dy, 3), box.w, box.h)
            self._add_effect_block(spid, moved, content, spec)
            return
        pose = effects.Pose(state.dx, state.dy, state.rotation)
        (x, y, w), latex = effects.render(
            content, [pose], box.x, box.y, box.w, box.h, animated=False
        )
        self._add_effect_block(spid, Box(round(x, 3), round(y, 3), round(w, 3), box.h), latex, spec)

    def _add_effect_block(self, spid: int, box: Box, content: str, spec: str | None) -> None:
        action = self.ctx.plan.triggers.get((spid, None))
        if action is not None:
            layer = self._layer(spid)
            visible = 0 if action.show else 1
            content = f"\\begin{{ocg}}{{{layer}}}{{{layer}}}{{{visible}}}{content}\\end{{ocg}}"
        if spec and spec != "0" and "animateinline" in content:
            # onlyenv typesets hidden steps into a discarded box, which would leave
            # dangling form fields of the animation behind; \only skips them.
            self.ctx.blocks.append(f"\\only<{spec}>{{{_block(box, content, None)}}}")
            return
        self.ctx.blocks.append(_block(box, content, spec))

    def _layer(self, spid: int) -> str:
        return f"bmuF{self.ctx.number}S{spid}"

    def _trigger_link(self, spid: int, content: str) -> str:
        """Clicking a trigger shape shows or hides the layers of its targets."""
        actions = self.ctx.plan.triggered_by(spid)
        if not actions:
            return content
        shown = " ".join(self._layer(t[0]) for t, show in actions if show and t[1] is None)
        hidden = " ".join(self._layer(t[0]) for t, show in actions if not show and t[1] is None)
        if any(t[1] is not None for t, _ in actions):
            self.ctx.report.warn("Klick-Trigger für einzelne Absätze wird nicht unterstützt.")
        return (
            f"\\begin{{lrbox}}{{\\bmutriggerbox}}{content}\\end{{lrbox}}"
            f"\\setocgs{{}}{{{shown}}}{{{hidden}}}{{\\usebox{{\\bmutriggerbox}}}}"
        )

    @staticmethod
    def _click(shape):
        nv = shape._element.find(".//" + qn("p:cNvPr"))
        return None if nv is None else nv.find(qn("a:hlinkClick"))

    # --------------------------------------------------------------- text
    def _textbox(self, shape, transform: Transform, default_color: str | None = None) -> None:
        if not shape.text_frame.text.strip():
            return
        box = transform.box(shape)
        kind = shape.placeholder_format.type if shape.is_placeholder else None
        body = self.ctx.text.frame(shape, self.ctx.slide.part, self.ctx.plan, default_color)
        if kind in _TITLE_TYPES:
            body = rf"{{\usebeamerfont{{title}}\usebeamercolor[fg]{{title}}{body}}}"
        elif kind == PP_PLACEHOLDER.SUBTITLE:
            body = rf"{{\usebeamerfont{{subtitle}}{body}}}"
        inner, body = self._text_area(shape, box, body)
        self._place(shape, inner, body)

    @staticmethod
    def _text_area(shape, box: Box, body: str) -> tuple[Box, str]:
        """Apply the text frame's insets and vertical anchor to a text body."""
        body_pr = shape.text_frame._txBody.find(qn("a:bodyPr"))
        get = body_pr.get if body_pr is not None else (lambda _key, default=None: default)
        factor = box.w / max((shape.width or 1) / EMU_PER_CM, 0.001)
        left = int(get("lIns", 91440)) / EMU_PER_CM * factor
        right = int(get("rIns", 91440)) / EMU_PER_CM * factor
        top = int(get("tIns", 45720)) / EMU_PER_CM * factor
        bottom = int(get("bIns", 45720)) / EMU_PER_CM * factor
        inner = Box(
            round(box.x + left, 3),
            round(box.y + top, 3),
            round(max(box.w - left - right, 0.1), 3),
            round(max(box.h - top - bottom, 0.1), 3),
        )
        anchor = {"ctr": "c", "b": "b"}.get(get("anchor", "t"), "t")
        body = (
            f"\\begin{{minipage}}[t][{inner.h}cm][{anchor}]{{{inner.w}cm}}\\raggedright\n"
            f"{body}\n\\end{{minipage}}"
        )
        return inner, body

    # ------------------------------------------------------------- shapes
    def _is_plain_text_box(self, shape) -> bool:
        """A rectangle without visible fill or outline is just text on the slide."""
        if shape.auto_shape_type != MSO_AUTO_SHAPE_TYPE.RECTANGLE or not shape.has_text_frame:
            return False
        sp_pr = shape._element.spPr
        style = shape._element.find(qn("p:style"))
        line = sp_pr.find(qn("a:ln"))
        no_fill = sp_pr.find(qn("a:noFill")) is not None or (
            sp_pr.find(qn("a:solidFill")) is None
            and sp_pr.find(qn("a:gradFill")) is None
            and style is None
        )
        no_line = (line is not None and line.find(qn("a:noFill")) is not None) or (
            line is None and style is None
        )
        return no_fill and no_line

    def _autoshape(self, shape, transform: Transform) -> None:
        box = transform.box(shape)
        theme = self.ctx.theme
        geometry = _TIKZ_SHAPES.get(shape.auto_shape_type)
        if geometry is None:
            self.ctx.report.warn(f"Form '{shape.name}' wird als Rechteck dargestellt.")
            geometry = "rectangle"
        if shape.auto_shape_type == MSO_AUTO_SHAPE_TYPE.ROUNDED_RECTANGLE:
            adjustment = 16667
            guide = shape._element.find(".//" + qn("a:gd"))
            if guide is not None and guide.get("fmla", "").startswith("val "):
                adjustment = int(guide.get("fmla")[4:])
            radius = adjustment / 100000 * min(box.w, box.h)
            geometry = f"rectangle, rounded corners={radius:.3f}cm"
        sp_pr = shape._element.spPr
        fill = None
        if sp_pr.find(qn("a:noFill")) is None:
            fill = theme.from_element(sp_pr.find(qn("a:solidFill"))) or _style_color(
                shape, "fillRef", theme
            )
        line = sp_pr.find(qn("a:ln"))
        stroke = None
        if line is None or line.find(qn("a:noFill")) is None:
            stroke = theme.from_element(line) if line is not None else None
            stroke = stroke or _style_color(shape, "lnRef", theme)
        font_color = _style_color(shape, "fontRef", theme)
        options = [geometry, "inner sep=0pt"]
        definitions = []
        for key, value in (("fill", fill), ("draw", stroke)):
            if value:
                definition, name = define_color(value)
                definitions.append(definition)
                options.append(f"{key}={name}")
            else:
                options.append(f"{key}=none")
        if "arrow" in geometry:
            rotated = "rotate=90" in geometry or "rotate=270" in geometry
            length, width = (box.h, box.w) if rotated else (box.w, box.h)
            options += [
                f"minimum height={length}cm",
                f"minimum width={width * 0.6:.3f}cm",
                "single arrow head extend=" + f"{width * 0.2:.3f}cm",
            ]
        else:
            options += [f"minimum width={box.w}cm", f"minimum height={box.h}cm"]
        if "regular polygon" in geometry or "diamond" in geometry:
            options = [o for o in options if not o.startswith("minimum height")]
            options.append(f"minimum size={min(box.w, box.h)}cm")
        tikz = (
            "".join(d + "%\n" for d in definitions) + "\\begin{tikzpicture}\n"
            f"\\node[{', '.join(options)}] {{}};\n"
            "\\end{tikzpicture}"
        )
        self._place(shape, box, tikz)
        if shape.has_text_frame and shape.text_frame.text.strip():
            self._textbox(shape, transform, font_color)

    def _line(self, shape, transform: Transform) -> None:
        box = transform.box(shape)
        theme = self.ctx.theme
        line = shape._element.spPr.find(qn("a:ln"))
        color = theme.from_element(line) if line is not None else None
        color = color or _style_color(shape, "lnRef", theme) or "000000"
        flip_h = bool(getattr(shape, "begin_x", 0) > getattr(shape, "end_x", 0))
        flip_v = bool(getattr(shape, "begin_y", 0) > getattr(shape, "end_y", 0))
        x1, x2 = (box.w, 0) if flip_h else (0, box.w)
        y1, y2 = (box.h, 0) if flip_v else (0, box.h)
        tail = line.find(qn("a:tailEnd")) if line is not None else None
        arrow = "-stealth, " if tail is not None and tail.get("type", "none") != "none" else ""
        definition, name = define_color(color)
        tikz = (
            definition + "%\n\\begin{tikzpicture}[x=1cm, y=-1cm]\n"
            f"\\draw[{arrow}draw={name}, line width=0.8pt] "
            f"({x1},{y1}) -- ({x2},{y2});\n"
            "\\end{tikzpicture}"
        )
        self._place(shape, box, tikz)

    # ------------------------------------------------------------- images
    def _export_image(self, shape) -> str:
        image = shape.poster_frame if self._is_movie(shape) else shape.image
        if image is None:
            raise ValueError("no image data")
        name = f"slide{self.ctx.number}_shape{shape.shape_id}"
        crop = [
            getattr(shape, f"crop_{side}", 0) or 0 for side in ("left", "top", "right", "bottom")
        ]
        images_dir = self.ctx.output_dir / "bilder"
        images_dir.mkdir(exist_ok=True)
        extension = image.ext.lower()
        if extension not in ("png", "jpg", "jpeg", "pdf") or any(crop):
            picture = Image.open(io.BytesIO(image.blob))
            if any(crop):
                width, height = picture.size
                left, top, right, bottom = crop
                picture = picture.crop(
                    (
                        round(width * left),
                        round(height * top),
                        round(width * (1 - right)),
                        round(height * (1 - bottom)),
                    )
                )
            extension = "jpg" if extension in ("jpg", "jpeg") else "png"
            if extension == "png" and picture.mode not in ("RGB", "RGBA", "L", "LA"):
                picture = picture.convert("RGBA")
            path = images_dir / f"{name}.{extension}"
            picture.save(path)
        else:
            path = images_dir / f"{name}.{extension}"
            path.write_bytes(image.blob)
        return f"bilder/{path.name}"

    def _picture(self, shape, transform: Transform) -> None:
        box = transform.box(shape)
        try:
            path = self._export_image(shape)
        except (OSError, ValueError):
            self.ctx.report.warn(f"Bild '{shape.name}' hat ein nicht unterstütztes Format.")
            return
        graphic = rf"\includegraphics[width={box.w}cm,height={box.h}cm]{{{path}}}"
        self._place(shape, box, graphic)

    @staticmethod
    def _is_movie(shape) -> bool:
        return shape._element.find(".//" + qn("a:videoFile")) is not None

    def _movie(self, shape, transform: Transform) -> None:
        box = transform.box(shape)
        video = shape._element.find(".//" + qn("a:videoFile"))
        rid = video.get(qn("r:link"))
        part = self.ctx.slide.part
        poster = (
            rf"\includegraphics[width={box.w}cm,height={box.h}cm]{{{self._export_image(shape)}}}"
        )
        if part.rels[rid].is_external:
            url = part.target_ref(rid)
            self.ctx.report.warn("Online-Video wird als verlinktes Vorschaubild dargestellt.")
            self._place(shape, box, rf"\href{{{url}}}{{{poster}}}")
            return
        media = part.related_part(rid)
        media_dir = self.ctx.output_dir / "medien"
        media_dir.mkdir(exist_ok=True)
        self.ctx.media_count += 1
        extension = str(media.partname).rsplit(".", 1)[-1]
        filename = f"video_folie{self.ctx.number}_{self.ctx.media_count}.{extension}"
        (media_dir / filename).write_bytes(media.blob)
        if self.ctx.options.mode == Mode.COMPATIBLE:
            content = rf"\href{{run:medien/{filename}}}{{{poster}}}"
        else:
            content = (
                rf"\movie[width={box.w}cm,height={box.h}cm,poster,showcontrols]"
                rf"{{{poster}}}{{medien/{filename}}}"
            )
        self._place(shape, box, content)

    # ------------------------------------------------------------- tables
    def _table(self, shape, transform: Transform) -> None:
        box = transform.box(shape)
        table = shape.table
        scale = transform.scale * transform.factor_x
        widths = [column.width / EMU_PER_CM * scale for column in table.columns]
        rows, cols = len(table.rows), len(table.columns)
        part = self.ctx.slide.part
        theme = self.ctx.theme

        def origin(r: int, c: int) -> tuple[int, int]:
            for r0 in range(r, -1, -1):
                for c0 in range(c, -1, -1):
                    cell = table.cell(r0, c0)
                    if (
                        cell.is_merge_origin
                        and r0 + cell.span_height > r
                        and (c0 + cell.span_width > c)
                    ):
                        return r0, c0
            return r, c

        def colspec(c: int, span: int) -> str:
            width = sum(widths[c : c + span])
            return (
                f"|p{{{max(width - 0.2, 0.2):.2f}cm}}|"
                if c == 0
                else (f"p{{{max(width - 0.2, 0.2):.2f}cm}}|")
            )

        def fill(cell) -> str:
            tc_pr = cell._tc.find(qn("a:tcPr"))
            color = theme.from_element(tc_pr.find(qn("a:solidFill"))) if tc_pr is not None else None
            return rf"\cellcolor{color_name(color)}" if color else ""

        def text(cell, bold: bool) -> str:
            paragraphs = [
                self.ctx.text.paragraph_content(p, part) for p in cell.text_frame.paragraphs
            ]
            value = r"\newline ".join(p for p in paragraphs if p.strip())
            return rf"\textbf{{{value}}}" if bold and value else value

        lines = [r"\hline"]
        for r in range(rows):
            cells = []
            c = 0
            while c < cols:
                cell = table.cell(r, c)
                r0, c0 = origin(r, c)
                if (r0, c0) != (r, c):
                    source = table.cell(r0, c0)
                    span = source.span_width
                    cells.append(rf"\multicolumn{{{span}}}{{{colspec(c, span)}}}{{{fill(source)}}}")
                    c = c0 + span
                    continue
                span_w = cell.span_width if cell.is_merge_origin else 1
                span_h = cell.span_height if cell.is_merge_origin else 1
                content = text(cell, table.first_row and r == 0)
                if span_h > 1:
                    content = rf"\multirow{{{span_h}}}{{=}}{{{content}}}"
                content = fill(cell) + content
                if span_w > 1 or c == 0:
                    content = rf"\multicolumn{{{span_w}}}{{{colspec(c, span_w)}}}{{{content}}}"
                cells.append(content)
                c += span_w
            lines.append(" & ".join(cells) + r" \\")
            if r == rows - 1:
                lines.append(r"\hline")
                continue
            covered = [origin(r + 1, c)[0] <= r for c in range(cols)]
            if not any(covered):
                lines.append(r"\hline")
            else:
                ranges = []
                for c in range(cols):
                    if not covered[c]:
                        if ranges and ranges[-1][1] == c:
                            ranges[-1][1] = c + 1
                        else:
                            ranges.append([c, c + 1])
                lines.append("".join(rf"\cline{{{a + 1}-{b}}}" for a, b in ranges))
        spec = "|" + "".join(f"p{{{max(w - 0.2, 0.2):.2f}cm}}|" for w in widths)
        tabular = (
            "{\\footnotesize\\renewcommand{\\arraystretch}{1.3}\\setlength{\\tabcolsep}{0.1cm}\n"
            f"\\begin{{tabular}}{{{spec}}}\n" + "\n".join(lines) + "\n\\end{tabular}}"
        )
        self._place(shape, box, tabular)

    # ------------------------------------------------------------- charts
    def _chart(self, shape, transform: Transform) -> None:
        box = transform.box(shape)
        chart = shape.chart
        kind = _CHART_KINDS.get(chart.chart_type)
        if kind is None:
            self.ctx.report.warn(f"Diagrammtyp von '{shape.name}' wird nicht unterstützt.")
            return
        plot = chart.plots[0]
        categories = [escape(str(category)) for category in plot.categories]
        horizontal = kind.startswith("xbar")
        axis_options = [
            f"width={box.w}cm",
            f"height={box.h}cm",
            "scale only axis=false",
            "legend style={font=\\tiny}",
            "tick label style={font=\\tiny}",
            "enlargelimits=0.15",
        ]
        ticks = f"{{{','.join(str(i + 1) for i in range(len(categories)))}}}"
        labels = f"{{{','.join('{' + c + '}' for c in categories)}}}"
        if horizontal:
            axis_options += [f"ytick={ticks}", f"yticklabels={labels}"]
        else:
            axis_options += [f"xtick={ticks}", f"xticklabels={labels}"]
        if kind != "line":
            axis_options.append(kind)
            axis_options.append("bar width=6pt")
        plots = []
        names = []
        for series in plot.series:
            points = []
            for index, value in enumerate(series.values):
                if value is None:
                    continue
                points.append(f"({value},{index + 1})" if horizontal else f"({index + 1},{value})")
            plots.append(f"\\addplot coordinates {{{' '.join(points)}}};")
            names.append(escape(series.name or ""))
        legend = f"\\legend{{{','.join(names)}}}" if chart.has_legend else ""
        content = (
            "\\begin{tikzpicture}\n"
            f"\\begin{{axis}}[{', '.join(axis_options)}]\n"
            + "\n".join(plots)
            + f"\n{legend}\n\\end{{axis}}\n\\end{{tikzpicture}}"
        )
        self._place(shape, box, content)
