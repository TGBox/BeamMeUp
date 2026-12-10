"""Converts PowerPoint hyperlinks and click actions into hyperref commands."""

from pptx.oxml.ns import qn

from src.converter.latex import escape_url
from src.converter.report import Report

_JUMPS = {
    "nextslide": r"\hyperlinkslidenext",
    "previousslide": r"\hyperlinkslideprev",
    "firstslide": r"\hyperlinkpresentationstart",
    "lastslide": r"\hyperlinkpresentationend",
}


class LinkResolver:
    def __init__(self, labels: dict[str, str], report: Report) -> None:
        self._labels = labels  # slide part name -> frame label
        self._report = report

    def wrap(self, click, part, content: str) -> str:
        """Wrap content in a link for an a:hlinkClick element (or return it unchanged)."""
        if click is None:
            return content
        action = click.get("action", "")
        rid = click.get(qn("r:id"))
        if action.startswith("ppaction://hlinkshowjump"):
            jump = action.partition("jump=")[2]
            command = _JUMPS.get(jump)
            if command is None:
                self._report.warn(f"Sprungaktion '{jump}' wird nicht unterstützt.")
                return content
            return f"{command}{{{content}}}"
        if action.startswith("ppaction://hlinksldjump") and rid:
            target = part.related_part(rid)
            label = self._labels.get(str(target.partname))
            if label is None:
                self._report.warn("Link auf eine ausgeblendete Folie entfällt.")
                return content
            return rf"\hyperlink{{{label}}}{{{content}}}"
        if action and not action.startswith("ppaction://hlinkfile"):
            self._report.warn("Aktion 'Programm/Makro ausführen' entfällt.")
            return content
        if rid:
            url = part.target_ref(rid)
            if action.startswith("ppaction://hlinkfile") and "://" not in url:
                url = "run:" + url
            return rf"\href{{{escape_url(url)}}}{{{content}}}"
        return content
