"""Maps PowerPoint slide transitions onto Beamer transition commands."""

from lxml import etree
from pptx.oxml.ns import qn

from src.converter.report import Report

_DIRECTIONS = {"l": 180, "r": 0, "u": 90, "d": 270}


def _command(effect) -> str | None:
    name = etree.QName(effect).localname
    if name == "fade":
        return r"\transfade"
    if name == "dissolve":
        return r"\transdissolve"
    if name == "wipe":
        return rf"\transwipe[direction={_DIRECTIONS.get(effect.get('dir', 'l'), 180)}]"
    if name == "split":
        vertical = effect.get("orient", "horz") == "vert"
        inward = effect.get("dir", "out") == "in"
        return (
            "\\transsplit"
            + ("vertical" if vertical else "horizontal")
            + ("in" if inward else "out")
        )
    if name == "blinds":
        return r"\transblindsvertical" if effect.get("dir") == "vert" else r"\transblindshorizontal"
    if name == "cover" or name == "push" or name == "pull":
        return r"\transglitter"
    if name in ("cut", "random"):
        return None
    if name == "circle" or name == "zoom":
        return r"\transboxin"
    return ""  # unsupported: caller decides on a replacement


def transition_commands(slide, report: Report) -> list[str]:
    """Commands to place at the start of a frame (applied to its first slide only)."""
    transition = slide._element.find(qn("p:transition"))
    if transition is None:
        return []
    commands = []
    effect = next((child for child in transition if isinstance(child.tag, str)), None)
    if effect is not None:
        command = _command(effect)
        if command == "":
            report.warn(
                f"Übergang '{etree.QName(effect).localname}' wird durch 'Auflösen' ersetzt."
            )
            command = r"\transdissolve"
        if command:
            commands.append(command + "<1>")
    advance = transition.get("advTm")
    if advance:
        commands.append(rf"\transduration{{{int(advance) / 1000:g}}}")
    return commands
