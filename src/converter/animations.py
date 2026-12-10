"""Reads PowerPoint animations (<p:timing>) and maps them onto Beamer overlay steps.

Step 1 is the state of a slide before any click. The n-th click of the main
sequence moves to step n + 1. Effects that start "with previous" or "after
previous" share the step of the click that started their group.
"""

import re
from dataclasses import dataclass, field

from pptx.oxml.ns import qn

from src.converter.report import Report

# A target is a whole shape (paragraph None) or one paragraph of a shape.
Target = tuple[int, int | None]

_EMPHASIS_FORMATTING = {"style.color", "fillcolor", "style.fontWeight", "fill.color"}


@dataclass
class Motion:
    step: int
    dx: float  # fraction of slide width
    dy: float  # fraction of slide height


@dataclass
class AnimationPlan:
    step_count: int = 1
    appear: dict[Target, int] = field(default_factory=dict)
    disappear: dict[Target, int] = field(default_factory=dict)
    motions: dict[int, list[Motion]] = field(default_factory=dict)

    def visibility(self, target: Target) -> tuple[int, int | None]:
        """First visible step and first hidden step (None = until the end)."""
        return self.appear.get(target, 1), self.disappear.get(target)

    def spec(self, target: Target) -> str | None:
        first, hidden = self.visibility(target)
        return overlay_spec(first, None if hidden is None else hidden - 1)

    def is_animated(self, spid: int) -> bool:
        return any(key[0] == spid for key in (*self.appear, *self.disappear)) or (
            spid in self.motions
        )


def overlay_spec(first: int, last: int | None) -> str | None:
    """Beamer overlay specification for an inclusive step range."""
    if last is not None and last < first:
        return "0"  # never visible
    if first <= 1 and last is None:
        return None
    if last is None:
        return f"{first}-"
    if first == last:
        return str(first)
    return f"{first}-{last}"


def _targets(effect) -> list[Target]:
    targets: list[Target] = []
    for sp in effect.iter(qn("p:spTgt")):
        spid = int(sp.get("spid"))
        rng = sp.find(f"{qn('p:txEl')}/{qn('p:pRg')}")
        if rng is None:
            targets.append((spid, None))
        else:
            for index in range(int(rng.get("st")), int(rng.get("end")) + 1):
                targets.append((spid, index))
    return list(dict.fromkeys(targets))


def _effects(group) -> list:
    """All effect nodes (cTn with presetClass) below a click group."""
    return [ctn for ctn in group.iter(qn("p:cTn")) if ctn.get("presetClass")]


def _motion_end(effect) -> tuple[float, float] | None:
    motion = next(effect.iter(qn("p:animMotion")), None)
    if motion is None:
        return None
    numbers = re.findall(r"-?\d+(?:\.\d+)?(?:[eE]-?\d+)?", motion.get("path", ""))
    if len(numbers) < 2:
        return None
    return float(numbers[-2]), float(numbers[-1])


def _apply(plan: AnimationPlan, effect, step: int, report: Report) -> None:
    kind = effect.get("presetClass")
    targets = _targets(effect)
    if kind == "entr":
        if effect.get("presetID") not in ("1", None):
            report.warn("Eingangseffekt wird als einfaches Erscheinen dargestellt.")
        for target in targets:
            plan.appear.setdefault(target, step)
    elif kind == "exit":
        for target in targets:
            plan.disappear.setdefault(target, step)
    elif kind == "path":
        end = _motion_end(effect)
        if end is None:
            report.warn("Bewegungspfad konnte nicht gelesen werden und entfällt.")
            return
        report.warn("Bewegungspfad wird als Sprung zur Endposition dargestellt.")
        for spid, _ in targets:
            plan.motions.setdefault(spid, []).append(Motion(step, *end))
    elif kind == "emph":
        attributes = {name.text for name in effect.iter(qn("p:attrName"))}
        if attributes and attributes <= _EMPHASIS_FORMATTING:
            report.warn("Hervorhebung durch Farbe wird nicht übernommen.")
        else:
            report.warn("Hervorhebungseffekt (z. B. Drehen, Pulsieren) entfällt.")
    else:
        report.warn(f"Unbekannter Animationstyp '{kind}' entfällt.")


def _click_groups(sequence) -> list:
    """Top-level parallel groups of a sequence's time node."""
    container = sequence.find(f"{qn('p:cTn')}/{qn('p:childTnLst')}")
    return [] if container is None else list(container.findall(qn("p:par")))


def _starts_on_click(group) -> bool:
    cond = group.find(f"{qn('p:cTn')}/{qn('p:stCondLst')}/{qn('p:cond')}")
    return cond is not None and cond.get("delay") == "indefinite"


def build_plan(slide, report: Report) -> AnimationPlan:
    plan = AnimationPlan()
    timing = slide._element.find(qn("p:timing"))
    if timing is None:
        return plan

    step = 1
    triggers = []
    for sequence in timing.iter(qn("p:seq")):
        node = sequence.find(qn("p:cTn"))
        node_type = node.get("nodeType") if node is not None else None
        if node_type == "interactiveSeq":
            triggers.append(sequence)
            continue
        if node_type != "mainSeq":
            continue
        for group in _click_groups(sequence):
            if _starts_on_click(group):
                step += 1
            for effect in _effects(group):
                _apply(plan, effect, step, report)

    for sequence in triggers:
        report.warn("Klick-Trigger wird als normaler nächster Schritt dargestellt.")
        step += 1
        for effect in _effects(sequence):
            _apply(plan, effect, step, report)

    plan.step_count = step
    return plan
