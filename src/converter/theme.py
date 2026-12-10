"""Resolves theme (scheme) colors of a presentation to RGB values."""

from lxml import etree
from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from pptx.oxml.ns import qn

_ALIASES = {"tx1": "dk1", "bg1": "lt1", "tx2": "dk2", "bg2": "lt2"}


class ThemeColors:
    def __init__(self, presentation) -> None:
        self._colors: dict[str, str] = {}
        master = presentation.slide_masters[0]
        try:
            theme_part = master.part.part_related_by(RT.THEME)
        except KeyError:
            return
        root = etree.fromstring(theme_part.blob)
        scheme = root.find(f".//{qn('a:clrScheme')}")
        if scheme is None:
            return
        for entry in scheme:
            name = etree.QName(entry).localname
            for child in entry:
                value = child.get("lastClr") or child.get("val")
                if value:
                    self._colors[name] = value.upper()

    def resolve(self, name: str) -> str | None:
        return self._colors.get(_ALIASES.get(name, name))

    def from_element(self, element) -> str | None:
        """Read a color from an element containing a:srgbClr or a:schemeClr."""
        if element is None:
            return None
        srgb = element.find(qn("a:srgbClr"))
        if srgb is not None:
            return srgb.get("val").upper()
        system = element.find(qn("a:sysClr"))
        if system is not None:
            return (system.get("lastClr") or "000000").upper()
        scheme = element.find(qn("a:schemeClr"))
        if scheme is not None:
            return self.resolve(scheme.get("val"))
        return None
