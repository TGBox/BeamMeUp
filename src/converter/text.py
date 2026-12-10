"""Converts PowerPoint text frames (paragraphs and runs) into LaTeX."""

from pptx.enum.shapes import PP_PLACEHOLDER
from pptx.enum.text import PP_ALIGN
from pptx.oxml.ns import qn
from pptx.text.text import _Run

from src.converter.animations import AnimationPlan
from src.converter.latex import color_name, escape
from src.converter.links import LinkResolver
from src.converter.theme import ThemeColors

_BULLETED_PLACEHOLDERS = {PP_PLACEHOLDER.BODY, PP_PLACEHOLDER.OBJECT}
_TITLE_PLACEHOLDERS = {PP_PLACEHOLDER.TITLE, PP_PLACEHOLDER.CENTER_TITLE}
_BODY_PLACEHOLDERS = {PP_PLACEHOLDER.BODY, PP_PLACEHOLDER.OBJECT, PP_PLACEHOLDER.SUBTITLE}


def _level_size(list_style, level: int) -> float | None:
    """Font size in pt defined for a paragraph level in a list style element."""
    if list_style is None:
        return None
    level_props = list_style.find(qn(f"a:lvl{level + 1}pPr"))
    if level_props is None:
        return None
    defaults = level_props.find(qn("a:defRPr"))
    if defaults is None or defaults.get("sz") is None:
        return None
    return int(defaults.get("sz")) / 100


def default_font_size(shape, level: int, default_text_style) -> float | None:
    """Inherited font size (pt) of a paragraph level: shape, layout, master, defaults."""
    candidate = shape
    while candidate is not None:
        body = candidate._element.find(".//" + qn("p:txBody"))
        if body is not None:
            size = _level_size(body.find(qn("a:lstStyle")), level)
            if size is not None:
                return size
        candidate = (
            getattr(candidate, "_base_placeholder", None) if candidate.is_placeholder else None
        )
    if shape.is_placeholder:
        master = (
            shape.part.slide_layout.slide_master if hasattr(shape.part, "slide_layout") else None
        )
        styles = master._element.find(qn("p:txStyles")) if master is not None else None
        if styles is not None:
            kind = shape.placeholder_format.type
            name = (
                "p:titleStyle"
                if kind in _TITLE_PLACEHOLDERS
                else "p:bodyStyle"
                if kind in _BODY_PLACEHOLDERS
                else "p:otherStyle"
            )
            size = _level_size(styles.find(qn(name)), level)
            if size is not None:
                return size
    return _level_size(default_text_style, level)


class TextConverter:
    def __init__(
        self,
        theme: ThemeColors,
        links: LinkResolver,
        font_scale: float,
        default_text_style=None,
    ) -> None:
        self._default_text_style = default_text_style
        self._theme = theme
        self._links = links
        self._font_scale = font_scale

    # ------------------------------------------------------------------ runs
    def run(
        self, run, part, default_color: str | None = None, default_size: float | None = None
    ) -> str:
        text = escape(run.text)
        if not text.strip():
            return text
        rpr = run._r.find(qn("a:rPr"))
        font = run.font
        if font.bold:
            text = rf"\textbf{{{text}}}"
        if font.italic:
            text = rf"\textit{{{text}}}"
        if font.underline:
            text = rf"\underline{{{text}}}"
        color = None
        if rpr is not None:
            color = self._theme.from_element(rpr.find(qn("a:solidFill")))
        color = color or default_color
        if color:
            text = rf"\textcolor{color_name(color)}{{{text}}}"
        points = font.size.pt if font.size is not None else default_size
        if points is not None:
            size = round(points * self._font_scale, 1)
            text = rf"{{\fontsize{{{size}}}{{{round(size * 1.2, 1)}}}\selectfont {text}}}"
        if rpr is not None:
            text = self._links.wrap(rpr.find(qn("a:hlinkClick")), part, text)
        return text

    def paragraph_content(
        self,
        paragraph,
        part,
        default_color: str | None = None,
        default_size: float | None = None,
    ) -> str:
        pieces = []
        for child in paragraph._p:
            tag = child.tag
            if tag == qn("a:r"):
                pieces.append(self.run(_Run(child, paragraph), part, default_color, default_size))
            elif tag == qn("a:br"):
                pieces.append(r"\newline{}")
            elif tag == qn("a:fld"):
                text = child.findtext(qn("a:t")) or ""
                pieces.append(escape(text))
        return "".join(pieces)

    # ------------------------------------------------------------ paragraphs
    @staticmethod
    def _bullet_kind(paragraph, shape) -> str | None:
        """'itemize', 'enumerate' or None for a plain paragraph."""
        ppr = paragraph._p.find(qn("a:pPr"))
        if ppr is not None:
            if ppr.find(qn("a:buNone")) is not None:
                return None
            if ppr.find(qn("a:buAutoNum")) is not None:
                return "enumerate"
            if ppr.find(qn("a:buChar")) is not None:
                return "itemize"
        if shape.is_placeholder and shape.placeholder_format.type in _BULLETED_PLACEHOLDERS:
            return "itemize"
        return None

    def frame(self, shape, part, plan: AnimationPlan, default_color: str | None = None) -> str:
        """Full text of a shape: plain paragraphs and nested lists with overlays."""
        lines: list[str] = []
        stack: list[str] = []  # open list environments, one per level

        def close_to(depth: int) -> None:
            while len(stack) > depth:
                lines.append(rf"\end{{{stack.pop()}}}")

        for index, paragraph in enumerate(shape.text_frame.paragraphs):
            size = self.default_size(shape, paragraph.level)
            content = self.paragraph_content(paragraph, part, default_color, size)
            spec = plan.spec((shape.shape_id, index))
            kind = self._bullet_kind(paragraph, shape)
            if kind is None:
                close_to(0)
                if not content.strip():
                    lines.append(r"\par\medskip")
                    continue
                if spec:
                    content = rf"\begin{{visibleenv}}<{spec}>{content}\end{{visibleenv}}"
                lines.append(self._alignment(paragraph, shape) + content + r"\par")
                continue
            if not content.strip():
                continue
            depth = paragraph.level + 1
            close_to(depth)
            while len(stack) < depth:
                stack.append(kind)
                lines.append(rf"\begin{{{kind}}}")
            if stack[-1] != kind:
                lines.append(rf"\end{{{stack.pop()}}}")
                stack.append(kind)
                lines.append(rf"\begin{{{kind}}}")
            item = rf"\item<{spec}>" if spec else r"\item"
            ppr = paragraph._p.find(qn("a:pPr"))
            char = ppr.find(qn("a:buChar")) if ppr is not None else None
            if kind == "itemize" and char is not None and char.get("char"):
                item += f"[{{{escape(char.get('char'))}}}]"
            lines.append(f"{item} {content}")
        close_to(0)
        return "\n".join(lines)

    @staticmethod
    def _alignment(paragraph, shape) -> str:
        alignment = paragraph.alignment
        if alignment is None and shape.is_placeholder:
            centered = {PP_PLACEHOLDER.CENTER_TITLE, PP_PLACEHOLDER.SUBTITLE}
            if shape.placeholder_format.type in centered:
                alignment = PP_ALIGN.CENTER
        if alignment == PP_ALIGN.CENTER:
            return r"\centering "
        if alignment == PP_ALIGN.RIGHT:
            return r"\raggedleft "
        return ""

    def default_size(self, shape, level: int) -> float | None:
        return default_font_size(shape, level, self._default_text_style)

    def inline(self, shape, part, default_color: str | None = None, sized: bool = True) -> str:
        """Text of a shape as centered lines (for titles and text inside drawn shapes)."""
        paragraphs = [
            self.paragraph_content(
                p, part, default_color, self.default_size(shape, p.level) if sized else None
            )
            for p in shape.text_frame.paragraphs
        ]
        return r"\\".join(p for p in paragraphs if p.strip())
