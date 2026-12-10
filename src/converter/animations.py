"""Reads PowerPoint animations (<p:timing>) and maps them onto Beamer overlay steps.

Step 1 is the state of a slide before any click. The n-th click of the main
sequence moves to step n + 1. Effects that start "with previous" or "after
previous" share the step of the click that started their group.

Besides the steps, the plan keeps what the effects look like (fade, wipe,
motion path, spin) and which shapes are shown by click triggers. Only the
effects mode turns these into real animations; the other modes fall back to
plain overlays.
"""

import re
from dataclasses import dataclass, field

from pptx.oxml.ns import qn

from src.converter.options import Mode
from src.converter.report import Report

# A target is a whole shape (paragraph None) or one paragraph of a shape.
Target = tuple[int, int | None]

_EMPHASIS_FORMATTING = {"style.color", "fillcolor", "style.fontWeight", "fill.color"}
ANIMATED_ENTRANCES = {"fade", "wipe", "zoom", "fly"}
_DEFAULT_DURATION = 500


@dataclass
class Motion:
    step: int
    dx: float  # end offset, fraction of slide width
    dy: float  # end offset, fraction of slide height
    points: list[tuple[float, float]] = field(default_factory=list)  # path, same units
    duration: int = 2000  # ms


@dataclass
class Entrance:
    step: int
    kind: str  # appear, fade, wipe, zoom, fly
    duration: int = _DEFAULT_DURATION
    direction: str = "left"


@dataclass
class Spin:
    step: int
    degrees: float
    duration: int = 1000


@dataclass
class TriggerAction:
    trigger: int  # shape id of the shape that is clicked
    show: bool


@dataclass
class AnimationPlan:
    step_count: int = 1
    appear: dict[Target, int] = field(default_factory=dict)
    disappear: dict[Target, int] = field(default_factory=dict)
    motions: dict[int, list[Motion]] = field(default_factory=dict)
    entrances: dict[Target, Entrance] = field(default_factory=dict)
    spins: dict[int, list[Spin]] = field(default_factory=dict)
    triggers: dict[Target, TriggerAction] = field(default_factory=dict)

    def visibility(self, target: Target) -> tuple[int, int | None]:
        """First visible step and first hidden step (None = until the end)."""
        return self.appear.get(target, 1), self.disappear.get(target)

    def spec(self, target: Target) -> str | None:
        first, hidden = self.visibility(target)
        return overlay_spec(first, None if hidden is None else hidden - 1)

    def is_animated(self, spid: int) -> bool:
        keys = (*self.appear, *self.disappear, *self.triggers)
        return any(key[0] == spid for key in keys) or spid in self.motions or spid in self.spins

    def triggered_by(self, trigger: int) -> list[tuple[Target, bool]]:
        return [(t, a.show) for t, a in self.triggers.items() if a.trigger == trigger]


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


def _duration(effect, default: int = _DEFAULT_DURATION) -> int:
    durations = [
        int(ctn.get("dur"))
        for ctn in effect.iter(qn("p:cTn"))
        if ctn is not effect and (ctn.get("dur") or "").isdigit() and int(ctn.get("dur")) > 1
    ]
    return max(durations, default=default)


def _path_points(effect) -> list[tuple[float, float]]:
    motion = next(effect.iter(qn("p:animMotion")), None)
    if motion is None:
        return []
    numbers = [
        float(n) for n in re.findall(r"-?\d+(?:\.\d+)?(?:[eE]-?\d+)?", motion.get("path", ""))
    ]
    return list(zip(numbers[0::2], numbers[1::2], strict=False))


def _entrance(effect) -> Entrance:
    """Classify an entrance effect by the behaviors it contains."""
    duration = _duration(effect)
    for behavior in effect.iter(qn("p:animEffect")):
        name = behavior.get("filter", "")
        if name.startswith("fade"):
            return Entrance(0, "fade", duration)
        if name.startswith("wipe"):
            direction = name[name.find("(") + 1 : name.find(")")] if "(" in name else "left"
            return Entrance(0, "wipe", duration, direction)
    attributes = {name.text for name in effect.iter(qn("p:attrName"))}
    if next(effect.iter(qn("p:animScale")), None) is not None or {"ppt_w", "ppt_h"} & attributes:
        return Entrance(0, "zoom", duration)
    if {"ppt_x", "ppt_y"} & attributes:
        return Entrance(0, "fly", duration, "bottom")
    if effect.get("presetID") in ("1", None):
        return Entrance(0, "appear", duration)
    return Entrance(0, "other", duration)


def _apply(
    plan: AnimationPlan, effect, step: int, report: Report, mode: Mode, trigger: int | None
) -> None:
    kind = effect.get("presetClass")
    targets = _targets(effect)
    effects_mode = mode == Mode.EFFECTS
    if trigger is not None:
        if kind in ("entr", "exit"):
            for target in targets:
                plan.triggers[target] = TriggerAction(trigger, kind == "entr")
        else:
            report.warn("Klick-Trigger mit diesem Effekt wird nicht unterstützt und entfällt.")
        return
    if kind == "entr":
        entrance = _entrance(effect)
        entrance.step = step
        whole_shapes = all(paragraph is None for _, paragraph in targets)
        supported = effects_mode and whole_shapes and entrance.kind in ANIMATED_ENTRANCES
        if entrance.kind != "appear" and not supported:
            report.warn("Eingangseffekt wird als einfaches Erscheinen dargestellt.")
        for target in targets:
            plan.appear.setdefault(target, step)
            plan.entrances.setdefault(target, entrance)
    elif kind == "exit":
        for target in targets:
            plan.disappear.setdefault(target, step)
    elif kind == "path":
        points = _path_points(effect)
        if not points:
            report.warn("Bewegungspfad konnte nicht gelesen werden und entfällt.")
            return
        if not effects_mode:
            report.warn("Bewegungspfad wird als Sprung zur Endposition dargestellt.")
        end = points[-1]
        for spid, _ in targets:
            plan.motions.setdefault(spid, []).append(
                Motion(step, end[0], end[1], points, _duration(effect, 2000))
            )
    elif kind == "emph":
        rotation = next(effect.iter(qn("p:animRot")), None)
        attributes = {name.text for name in effect.iter(qn("p:attrName"))}
        if rotation is not None and effects_mode:
            degrees = int(rotation.get("by", "21600000")) / 60000
            for spid, _ in targets:
                plan.spins.setdefault(spid, []).append(Spin(step, degrees, _duration(effect, 1000)))
        elif attributes and attributes <= _EMPHASIS_FORMATTING:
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


def _trigger_shape(sequence) -> int | None:
    target = sequence.find(
        f"{qn('p:cTn')}/{qn('p:stCondLst')}/{qn('p:cond')}/{qn('p:tgtEl')}/{qn('p:spTgt')}"
    )
    return None if target is None else int(target.get("spid"))


def build_plan(slide, report: Report, mode: Mode = Mode.PRESENTER) -> AnimationPlan:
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
                _apply(plan, effect, step, report, mode, None)

    for sequence in triggers:
        trigger = _trigger_shape(sequence)
        if mode == Mode.EFFECTS and trigger is not None:
            for effect in _effects(sequence):
                _apply(plan, effect, step, report, mode, trigger)
            continue
        report.warn("Klick-Trigger wird als normaler nächster Schritt dargestellt.")
        step += 1
        for effect in _effects(sequence):
            _apply(plan, effect, step, report, mode, None)

    plan.step_count = step
    return plan
