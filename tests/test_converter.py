from pathlib import Path

import pytest

from src.converter import ConversionOptions, Mode, convert
from src.converter.animations import overlay_spec
from src.converter.compile import compile_pdf, find_pdflatex
from src.converter.latex import escape, unicode_declarations
from tests.fixtures.make_fixtures import make_all

# Expected PDF pages per fixture: hidden slide skipped, one page per overlay step.
EXPECTED_PAGES = {"text": 4, "objects": 4, "animations": 13, "interaction": 5}


@pytest.fixture(scope="session")
def fixtures(tmp_path_factory: pytest.TempPathFactory) -> dict[str, Path]:
    return make_all(tmp_path_factory.mktemp("pptx"))


def test_escape_special_characters() -> None:
    assert escape("50 % & $5_x {a} #1 ~ ^ \\ €") == (
        r"50 \% \& \$5\_x \{a\} \#1 \textasciitilde{} \textasciicircum{} "
        r"\textbackslash{} \euro{}"
    )


@pytest.mark.parametrize(
    ("first", "last", "expected"),
    [(1, None, None), (2, None, "2-"), (1, 2, "1-2"), (3, 3, "3"), (3, 2, "0")],
)
def test_overlay_spec(first: int, last: int | None, expected: str | None) -> None:
    assert overlay_spec(first, last) == expected


@pytest.mark.parametrize("mode", list(Mode))
@pytest.mark.parametrize("case", list(EXPECTED_PAGES))
def test_convert_without_errors(
    fixtures: dict[str, Path], tmp_path: Path, case: str, mode: Mode
) -> None:
    result = convert(fixtures[case], tmp_path, ConversionOptions(mode=mode))
    source = result.tex_path.read_text(encoding="utf-8")
    frames = {"text": 4, "objects": 4, "animations": 4, "interaction": 3}
    assert source.count(r"\begin{frame}") == frames[case]
    assert not [w for w in result.warnings if "konnte nicht übernommen" in w.message]


def test_animation_steps(fixtures: dict[str, Path], tmp_path: Path) -> None:
    source = convert(fixtures["animations"], tmp_path).tex_path.read_text(encoding="utf-8")
    assert r"\begin{onlyenv}<2->" in source  # first click
    assert source.count(r"\begin{onlyenv}<3->") == 2  # fade + wipe with previous
    assert r"\item<2->" in source  # paragraph build: one item per click
    assert r"\item<4->" in source
    assert r"\begin{onlyenv}<1>" in source  # exit animation on first click
    assert r"\transfade<1>" in source
    assert r"\transduration{5}" in source


def test_links_and_notes(fixtures: dict[str, Path], tmp_path: Path) -> None:
    source = convert(fixtures["interaction"], tmp_path).tex_path.read_text(encoding="utf-8")
    assert r"\href{https://ctan.org/pkg/beamer}" in source
    assert r"\hyperlink{folie3}" in source
    assert r"\hyperlinkslidenext" in source
    assert r"\hyperlinkpresentationstart" in source
    text = convert(fixtures["text"], tmp_path / "text").tex_path.read_text(encoding="utf-8")
    assert r"\note{Sprechernotiz mit Umlauten: Größe, Übergang.}" in text
    assert r"\section{Hauptteil}" in text


@pytest.mark.skipif(find_pdflatex() is None, reason="pdflatex (MiKTeX/TeX Live) not installed")
@pytest.mark.parametrize("mode", list(Mode))
@pytest.mark.parametrize("case", list(EXPECTED_PAGES))
def test_compiles_to_pdf(fixtures: dict[str, Path], tmp_path: Path, case: str, mode: Mode) -> None:
    result = convert(fixtures[case], tmp_path, ConversionOptions(mode=mode))
    outcome = compile_pdf(result.tex_path)
    assert outcome.success, outcome.log_path.read_text("latin-1")[-3000:]
    expected = EXPECTED_PAGES[case]
    if mode == Mode.EFFECTS and case == "interaction":
        expected -= 1  # the click trigger toggles a layer instead of adding a step
    assert outcome.pages == expected


def test_unicode_symbols_are_declared() -> None:
    declarations, unknown = unicode_declarations("a → ⇄ ✓ α Ω „x“ – 🐍")
    joined = "\n".join(declarations)
    assert r"\DeclareUnicodeCharacter{21C4}{\ensuremath{\rightleftarrows}}" in joined
    assert r"\DeclareUnicodeCharacter{03B1}{\ensuremath{\alpha}}" in joined
    assert r"\DeclareUnicodeCharacter{03A9}{\ensuremath{\Omega}}" in joined
    assert "201E" not in joined  # „ works natively
    assert unknown == ["🐍"]


def test_unknown_characters_are_reported(fixtures: dict[str, Path], tmp_path: Path) -> None:
    result = convert(fixtures["text"], tmp_path)
    assert any("U+1F40D" in warning.message for warning in result.warnings)


@pytest.mark.skipif(find_pdflatex() is None, reason="pdflatex (MiKTeX/TeX Live) not installed")
def test_webcur_theme_compiles(fixtures: dict[str, Path], tmp_path: Path) -> None:
    options = ConversionOptions(beamer_theme="webcur", use_frame_titles=True)
    result = convert(fixtures["text"], tmp_path, options)
    source = result.tex_path.read_text(encoding="utf-8")
    assert r"\usetheme{webcur}" in source
    assert r"\titlepage" in source
    assert (tmp_path / "beamerthemewebcur.sty").is_file()
    assert (tmp_path / "webcur-logo.pdf").is_file()
    outcome = compile_pdf(result.tex_path)
    assert outcome.success, outcome.log_path.read_text("latin-1")[-3000:]
    assert outcome.pages == EXPECTED_PAGES["text"]


def test_effects_mode_animations(fixtures: dict[str, Path], tmp_path: Path) -> None:
    options = ConversionOptions(mode=Mode.EFFECTS)
    result = convert(fixtures["animations"], tmp_path, options)
    source = result.tex_path.read_text(encoding="utf-8")
    assert r"\usepackage{animate}" in source
    # fade + wipe (slide 1), spin + motion path (slide 3; shape and its text each)
    assert source.count(r"\begin{animateinline}") == 6
    assert "transparency group" in source  # fade
    assert r"\clip" in source  # wipe
    assert "rotate=" in source  # spin
    assert not [w for w in result.warnings if "Verblassen" in w.message]
    assert not [w for w in result.warnings if "Sprung zur Endposition" in w.message]


def test_effects_mode_trigger(fixtures: dict[str, Path], tmp_path: Path) -> None:
    options = ConversionOptions(mode=Mode.EFFECTS)
    result = convert(fixtures["interaction"], tmp_path, options)
    source = result.tex_path.read_text(encoding="utf-8")
    assert r"\usepackage{ocgx2}" in source
    assert r"\begin{ocg}" in source
    assert r"\setocgs{}" in source
    assert not [w for w in result.warnings if "Klick-Trigger" in w.message]
