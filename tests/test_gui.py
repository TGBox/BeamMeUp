import os
import time
from pathlib import Path

import pytest

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

from PySide6.QtCore import QSettings
from PySide6.QtWidgets import QApplication

from src.converter import Mode
from src.gui.main_window import MainWindow, default_output_dir
from tests.fixtures.make_fixtures import make_all


@pytest.fixture(scope="module")
def app() -> QApplication:
    return QApplication.instance() or QApplication([])


@pytest.fixture
def window(app: QApplication, tmp_path: Path) -> MainWindow:
    settings = QSettings(str(tmp_path / "settings.ini"), QSettings.Format.IniFormat)
    window = MainWindow(settings)
    yield window
    window.close()


def wait_until_idle(app: QApplication, window: MainWindow, timeout: float = 120) -> None:
    deadline = time.monotonic() + timeout
    while window._thread is not None and time.monotonic() < deadline:
        app.processEvents()
        time.sleep(0.02)
    app.processEvents()
    assert window._thread is None, "conversion did not finish in time"


def test_output_follows_input(window: MainWindow, tmp_path: Path) -> None:
    source = tmp_path / "vortrag.pptx"
    window.set_input_file(source)
    assert window.output_edit.text() == str(default_output_dir(source))
    assert not window.convert_button.isEnabled()  # file does not exist


def test_convert_in_background(app: QApplication, window: MainWindow, tmp_path: Path) -> None:
    pptx = make_all(tmp_path / "in")["animations"]
    window.set_input_file(pptx)
    window.output_edit.setText(str(tmp_path / "out"))
    window.mode_combo.setCurrentIndex(window.mode_combo.findData(Mode.COMPATIBLE))
    window.pdf_check.setChecked(False)
    assert window.convert_button.isEnabled()
    window.start_conversion()
    assert not window.convert_button.isEnabled()
    wait_until_idle(app, window)
    assert (tmp_path / "out" / "03_animationen.tex").is_file()
    assert window.warning_list.count() >= 1
    assert window.status_label.property("state") == "ok"
    assert window.open_folder_button.isEnabled()
    assert not window.open_pdf_button.isEnabled()


def test_settings_are_remembered(app: QApplication, tmp_path: Path) -> None:
    settings = QSettings(str(tmp_path / "settings.ini"), QSettings.Format.IniFormat)
    first = MainWindow(settings)
    first.dark_action.setChecked(True)
    first.mode_combo.setCurrentIndex(first.mode_combo.findData(Mode.EFFECTS))
    first.theme_combo.setCurrentText("Madrid")
    first.close()
    second = MainWindow(settings)
    assert second.dark_action.isChecked()
    assert second._mode() == Mode.EFFECTS
    assert second.theme_combo.currentText() == "Madrid"
    second.close()
