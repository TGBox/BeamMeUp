"""Smooth animations for the effects mode, rendered as frames of the animate package.

Each animated click step of a shape becomes an ``animateinline`` that plays once
when the page is shown in Acrobat Reader. Every frame draws the shape's content
(stored in a save box) with TikZ, moved, rotated, scaled, clipped or faded as
the effect requires. Viewers without JavaScript show the last frame instead.
"""

import itertools
import math
from dataclasses import dataclass

from src.converter.animations import Entrance, Motion, Spin

FRAME_RATE = 25
_MAX_FRAMES = 75
_SAVE_BOX = r"\bmuanimbox"


@dataclass
class State:
    """Offset (cm, y downwards) and rotation (degrees) of a shape."""

    dx: float = 0.0
    dy: float = 0.0
    rotation: float = 0.0


@dataclass
class Pose:
    """How a shape is drawn in one frame."""

    dx: float
    dy: float
    rotation: float
    opacity: float = 1.0
    scale: float = 1.0
    reveal: float = 1.0  # share of the shape uncovered by a wipe
    wipe_from: str = "left"


def _smooth(t: float) -> float:
    return t * t * (3 - 2 * t)


def _along(points: list[tuple[float, float]], t: float) -> tuple[float, float]:
    """Point at share t of the length of a polyline."""
    if len(points) == 1:
        return points[0]
    lengths = [math.dist(a, b) for a, b in itertools.pairwise(points)]
    total = sum(lengths)
    if total == 0:
        return points[-1]
    remaining = t * total
    for (a, b), length in zip(itertools.pairwise(points), lengths, strict=True):
        if remaining <= length and length > 0:
            share = remaining / length
            return a[0] + (b[0] - a[0]) * share, a[1] + (b[1] - a[1]) * share
        remaining -= length
    return points[-1]


class Animation:
    """Everything that happens to one shape on one click step."""

    def __init__(
        self,
        events: list[Entrance | Motion | Spin],
        before: State,
        slide_width: float,
        slide_height: float,
        box_y: float,
        box_h: float,
    ) -> None:
        self.events = events
        self.before = before
        self.slide_width = slide_width
        self.slide_height = slide_height
        self.box_y = box_y
        self.box_h = box_h

    @property
    def duration(self) -> int:
        return max(event.duration for event in self.events)

    @property
    def frame_count(self) -> int:
        return max(2, min(_MAX_FRAMES, round(self.duration / 1000 * FRAME_RATE) + 1))

    def _motion_points(self, motion: Motion) -> list[tuple[float, float]]:
        points = motion.points or [(0.0, 0.0), (motion.dx, motion.dy)]
        return [(x * self.slide_width, y * self.slide_height) for x, y in points]

    def after(self) -> State:
        return self._state(1.0)

    def _state(self, t: float) -> State:
        state = State(self.before.dx, self.before.dy, self.before.rotation)
        for event in self.events:
            local = min(1.0, t * self.duration / max(event.duration, 1))
            if isinstance(event, Motion):
                points = self._motion_points(event)
                x, y = _along(points, local)
                state.dx, state.dy = x, y
            elif isinstance(event, Spin):
                state.rotation = self.before.rotation + event.degrees * local
        return state

    def pose(self, t: float) -> Pose:
        state = self._state(t)
        pose = Pose(state.dx, state.dy, state.rotation)
        for event in self.events:
            if not isinstance(event, Entrance):
                continue
            local = min(1.0, t * self.duration / max(event.duration, 1))
            if event.kind == "fade":
                pose.opacity = local
            elif event.kind == "zoom":
                pose.scale = max(_smooth(local), 0.01)
            elif event.kind == "wipe":
                pose.reveal = local
                pose.wipe_from = event.direction
            elif event.kind == "fly":
                distance = self.slide_height - self.box_y
                pose.dy += (1 - _smooth(local)) * distance
        return pose

    def poses(self) -> list[Pose]:
        count = self.frame_count
        return [self.pose(index / (count - 1)) for index in range(count)]


def _bounds(poses: list[Pose], x: float, y: float, w: float, h: float) -> tuple[float, ...]:
    """Bounding box (left, top, right, bottom) in page cm of all poses."""
    lefts, tops, rights, bottoms = [], [], [], []
    for pose in poses:
        cx, cy = x + pose.dx + w / 2, y + pose.dy + h / 2
        if pose.rotation % 360:
            half = math.hypot(w, h) / 2
            half_w = half_h = half
        else:
            half_w, half_h = w / 2, h / 2
        lefts.append(cx - half_w)
        rights.append(cx + half_w)
        tops.append(cy - half_h)
        bottoms.append(cy + half_h)
    return min(lefts), min(tops), max(rights), max(bottoms)


def _num(value: float) -> str:
    text = f"{value:.3f}".rstrip("0").rstrip(".")
    return "0" if text in ("-0", "") else text


def _clip(pose: Pose, w: float, h: float) -> str:
    """Clip path of a wipe in coordinates centered on the shape."""
    margin = 2.0
    left, right, bottom, top = -w / 2 - margin, w / 2 + margin, -h / 2 - margin, h / 2 + margin
    shown = max(pose.reveal, 0.001)
    if pose.wipe_from == "right":
        left = w / 2 - shown * w
    elif pose.wipe_from == "up":
        bottom = h / 2 - shown * h
    elif pose.wipe_from == "down":
        top = -h / 2 + shown * h
    else:
        right = -w / 2 + shown * w
    return f"\\clip ({_num(left)},{_num(bottom)}) rectangle ({_num(right)},{_num(top)});"


def _frame(pose: Pose, origin: tuple[float, float], bounds, x, y, w, h) -> str:
    left, top, right, bottom = bounds
    cx = x + pose.dx + w / 2 - origin[0]
    cy = -(y + pose.dy + h / 2 - origin[1])
    options = [f"shift={{({_num(cx)},{_num(cy)})}}"]
    if pose.rotation % 360:
        options.append(f"rotate={_num(-pose.rotation)}")
    if pose.scale != 1:
        options.append(f"scale={_num(pose.scale)}")
    lines = [
        r"\begin{tikzpicture}",
        f"\\useasboundingbox (0,0) rectangle ({_num(right - left)},{_num(bottom - top)});",
        f"\\begin{{scope}}[{', '.join(options)}]",
    ]
    if pose.opacity < 1:
        lines.append(f"\\begin{{scope}}[transparency group, opacity={_num(pose.opacity)}]")
    if pose.reveal < 1:
        lines.append(_clip(pose, w, h))
    lines.append(
        f"\\node[anchor=north west, inner sep=0pt, outer sep=0pt, transform shape] "
        f"at ({_num(-w / 2)},{_num(h / 2)}) {{\\usebox{{{_SAVE_BOX}}}}};"
    )
    if pose.opacity < 1:
        lines.append(r"\end{scope}")
    lines += [r"\end{scope}", r"\end{tikzpicture}"]
    return "\n".join(lines)


def render(
    content: str, poses: list[Pose], x: float, y: float, w: float, h: float, animated: bool
) -> tuple[tuple[float, float, float], str]:
    """LaTeX for one or more poses of a shape and the (x, y, width) of its block.

    The block's top left corner is the top left of the bounding box of all poses,
    so the shape itself appears at its real position.
    """
    left, top, right, bottom = _bounds(poses, x, y, w, h)
    bounds = (left, -top, right, -bottom)  # tikz y axis points upwards
    origin = (left, top)
    frames = [_frame(pose, origin, bounds, x, y, w, h) for pose in poses]
    stored = f"\\begin{{lrbox}}{{{_SAVE_BOX}}}{content}\\end{{lrbox}}%\n"
    if not animated:
        return (left, top, right - left), stored + frames[0]
    body = "\n\\newframe\n".join(frames)
    animation = f"\\begin{{animateinline}}[autoplay,poster=last]{{{FRAME_RATE}}}\n{body}\n\\end{{animateinline}}"
    return (left, top, right - left), stored + animation
