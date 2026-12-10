"""Main window: choose a presentation, pick options, convert, open the result."""

import shutil
import subprocess
from pathlib import Path

from PySide6.QtCore import QSettings, Qt, QThread, QUrl
from PySide6.QtGui import QAction, QDesktopServices, QKeySequence
from PySide6.QtWidgets import (
    QApplication,
    QCheckBox,
    QComboBox,
    QFileDialog,
    QFormLayout,
    QGroupBox,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QListWidget,
    QMainWindow,
    QMessageBox,
    QProgressBar,
    QPushButton,
    QVBoxLayout,
    QWidget,
)

from src.converter import ConversionOptions, Mode
from src.converter.compile import find_pdflatex
from src.converter.document import bundled_themes
from src.gui.styles import stylesheet
from src.gui.worker import ConversionWorker, Job, JobResult

MODES = [
    (Mode.PRESENTER, "Präsentermodus (pdfpc, zwei Bildschirme)"),
    (Mode.EFFECTS, "Effektmodus (Acrobat Reader)"),
    (Mode.COMPATIBLE, "Kompatibel (jeder PDF-Viewer)"),
]
THEMES = [
    "default",
    *bundled_themes(),
    "Madrid",
    "Berlin",
    "Warsaw",
    "CambridgeUS",
    "Boadilla",
    "Singapore",
]


def default_output_dir(pptx: Path) -> Path:
    return pptx.with_name(pptx.stem + "_beamer")


class DropZone(QLabel):
    """Label that accepts a dropped .pptx file."""

    def __init__(self, on_file) -> None:
        super().__init__("PowerPoint-Datei hierher ziehen\noder über „Durchsuchen …“ wählen")
        self.setObjectName("dropzone")
        self.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.setAcceptDrops(True)
        self._on_file = on_file

    def _set_active(self, active: bool) -> None:
        self.setProperty("active", "true" if active else "false")
        self.style().unpolish(self)
        self.style().polish(self)

    @staticmethod
    def _pptx(event) -> Path | None:
        for url in event.mimeData().urls():
            path = Path(url.toLocalFile())
            if path.suffix.lower() == ".pptx":
                return path
        return None

    def dragEnterEvent(self, event) -> None:
        if self._pptx(event):
            self._set_active(True)
            event.acceptProposedAction()

    def dragLeaveEvent(self, event) -> None:
        self._set_active(False)

    def dropEvent(self, event) -> None:
        self._set_active(False)
        path = self._pptx(event)
        if path:
            self._on_file(path)
            event.acceptProposedAction()


class MainWindow(QMainWindow):
    def __init__(self, settings: QSettings | None = None) -> None:
        super().__init__()
        self.settings = settings or QSettings("BeamMeUp", "BeamMeUp")
        self.setWindowTitle("BeamMeUp – PowerPoint zu LaTeX Beamer")
        self.setMinimumSize(640, 560)
        self._thread: QThread | None = None
        self._worker: ConversionWorker | None = None
        self._result: JobResult | None = None
        self._output_touched = False

        self._build_menu()
        self._build_ui()
        self._restore_settings()
        self._update_state()

    # ------------------------------------------------------------------ UI
    def _build_menu(self) -> None:
        view = self.menuBar().addMenu("&Ansicht")
        self.dark_action = QAction("&Dunkles Design", self, checkable=True)
        self.dark_action.toggled.connect(self.apply_theme)
        view.addAction(self.dark_action)
        self.fullscreen_action = QAction("&Vollbild", self, checkable=True)
        self.fullscreen_action.setShortcut(QKeySequence(Qt.Key.Key_F11))
        self.fullscreen_action.toggled.connect(self.set_fullscreen)
        view.addAction(self.fullscreen_action)

    def _build_ui(self) -> None:
        central = QWidget()
        layout = QVBoxLayout(central)
        layout.setContentsMargins(16, 12, 16, 16)
        layout.setSpacing(10)

        layout.addWidget(DropZone(self.set_input_file))

        files = QGroupBox("Dateien")
        form = QFormLayout(files)
        self.input_edit = QLineEdit()
        self.input_edit.setPlaceholderText("Pfad zur .pptx-Datei")
        self.input_edit.textChanged.connect(self._input_changed)
        browse_input = QPushButton("Durchsuchen …")
        browse_input.clicked.connect(self._choose_input)
        form.addRow("Präsentation:", self._row(self.input_edit, browse_input))
        self.output_edit = QLineEdit()
        self.output_edit.setPlaceholderText("Ordner für .tex, Bilder und Medien")
        self.output_edit.textEdited.connect(self._output_edited)
        self.output_edit.textChanged.connect(self._update_state)
        browse_output = QPushButton("Durchsuchen …")
        browse_output.clicked.connect(self._choose_output)
        form.addRow("Zielordner:", self._row(self.output_edit, browse_output))
        layout.addWidget(files)

        options = QGroupBox("Optionen")
        form = QFormLayout(options)
        self.mode_combo = QComboBox()
        for mode, label in MODES:
            self.mode_combo.addItem(label, mode)
        self.mode_combo.currentIndexChanged.connect(self._update_state)
        form.addRow("Modus:", self.mode_combo)
        self.theme_combo = QComboBox()
        self.theme_combo.addItems(THEMES)
        form.addRow("Beamer-Theme:", self.theme_combo)
        self.frame_titles_check = QCheckBox(
            "Folientitel im Beamer-Stil (Theme bestimmt Titelzeile)"
        )
        self.frame_titles_check.setToolTip(
            "Aus: Titel bleiben an ihrer Position aus PowerPoint (Originallayout)."
        )
        form.addRow("", self.frame_titles_check)
        self.hidden_check = QCheckBox("Ausgeblendete Folien übernehmen")
        form.addRow("", self.hidden_check)
        self.pdf_check = QCheckBox("Anschließend PDF erstellen (pdflatex)")
        if find_pdflatex() is None:
            self.pdf_check.setEnabled(False)
            self.pdf_check.setToolTip("pdflatex wurde nicht gefunden. Ist MiKTeX installiert?")
        form.addRow("", self.pdf_check)
        layout.addWidget(options)

        self.convert_button = QPushButton("Umwandeln")
        self.convert_button.setObjectName("primary")
        self.convert_button.clicked.connect(self.start_conversion)
        layout.addWidget(self.convert_button)

        self.progress = QProgressBar()
        self.progress.setTextVisible(False)
        self.progress.hide()
        layout.addWidget(self.progress)
        self.status_label = QLabel("")
        self.status_label.setObjectName("status")
        self.status_label.setWordWrap(True)
        layout.addWidget(self.status_label)

        self.warning_list = QListWidget()
        self.warning_list.setToolTip("Stellen, die nur angenähert umgesetzt werden konnten")
        layout.addWidget(self.warning_list, stretch=1)

        self.open_folder_button = QPushButton("Ordner öffnen")
        self.open_folder_button.clicked.connect(self.open_folder)
        self.open_pdf_button = QPushButton("PDF öffnen")
        self.open_pdf_button.clicked.connect(self.open_pdf)
        self.present_button = QPushButton("Mit pdfpc präsentieren")
        self.present_button.clicked.connect(self.present)
        actions = QHBoxLayout()
        actions.addStretch()
        for button in (self.open_folder_button, self.open_pdf_button, self.present_button):
            actions.addWidget(button)
        layout.addLayout(actions)

        self.setCentralWidget(central)

    @staticmethod
    def _row(*widgets) -> QWidget:
        row = QWidget()
        layout = QHBoxLayout(row)
        layout.setContentsMargins(0, 0, 0, 0)
        for widget in widgets:
            layout.addWidget(widget, stretch=1 if isinstance(widget, QLineEdit) else 0)
        return row

    # ------------------------------------------------------------- inputs
    def set_input_file(self, path: Path) -> None:
        self.input_edit.setText(str(path))

    def _input_changed(self, text: str) -> None:
        if text and not self._output_touched:
            self.output_edit.setText(str(default_output_dir(Path(text))))
        self._result = None
        self._update_state()

    def _output_edited(self, _text: str) -> None:
        self._output_touched = True

    def _choose_input(self) -> None:
        start = self.settings.value("last_folder", str(Path.home()))
        path, _ = QFileDialog.getOpenFileName(
            self, "Präsentation wählen", start, "PowerPoint (*.pptx)"
        )
        if path:
            self.settings.setValue("last_folder", str(Path(path).parent))
            self.set_input_file(Path(path))

    def _choose_output(self) -> None:
        path = QFileDialog.getExistingDirectory(self, "Zielordner wählen", self.output_edit.text())
        if path:
            self._output_touched = True
            self.output_edit.setText(path)

    def _mode(self) -> Mode:
        return self.mode_combo.currentData()

    def _update_state(self) -> None:
        running = self._thread is not None
        source = Path(self.input_edit.text())
        ready = (
            source.suffix.lower() == ".pptx" and source.is_file() and bool(self.output_edit.text())
        )
        self.convert_button.setEnabled(ready and not running)
        has_result = self._result is not None and bool(self._result.tex_path.name)
        has_pdf = has_result and self._result.pdf_path is not None
        self.open_folder_button.setEnabled(has_result)
        self.open_pdf_button.setEnabled(has_pdf)
        self.present_button.setVisible(self._mode() == Mode.PRESENTER)
        self.present_button.setEnabled(has_pdf and shutil.which("pdfpc") is not None)
        if shutil.which("pdfpc") is None:
            self.present_button.setToolTip("pdfpc ist nicht installiert (https://pdfpc.github.io)")

    def _set_status(self, text: str, state: str = "") -> None:
        self.status_label.setText(text)
        self.status_label.setProperty("state", state)
        self.status_label.style().unpolish(self.status_label)
        self.status_label.style().polish(self.status_label)

    # --------------------------------------------------------- conversion
    def start_conversion(self) -> None:
        output = Path(self.output_edit.text())
        if output.exists() and any(output.iterdir()):
            answer = QMessageBox.question(
                self,
                "Zielordner nicht leer",
                f"Der Ordner\n{output}\nenthält bereits Dateien. Gleichnamige Dateien werden "
                "überschrieben. Fortfahren?",
            )
            if answer != QMessageBox.StandardButton.Yes:
                return
        job = Job(
            pptx_path=Path(self.input_edit.text()),
            output_dir=output,
            options=ConversionOptions(
                mode=self._mode(),
                include_hidden_slides=self.hidden_check.isChecked(),
                beamer_theme=self.theme_combo.currentText(),
                use_frame_titles=self.frame_titles_check.isChecked(),
            ),
            build_pdf=self.pdf_check.isChecked() and self.pdf_check.isEnabled(),
        )
        self._result = None
        self.warning_list.clear()
        self.progress.setRange(0, 0)
        self.progress.show()
        self._set_status("Umwandlung läuft …")

        self._thread = QThread(self)
        self._worker = ConversionWorker(job)
        self._worker.moveToThread(self._thread)
        self._thread.started.connect(self._worker.run)
        self._worker.progress.connect(self._on_progress)
        self._worker.finished.connect(self._on_finished)
        self._worker.finished.connect(self._thread.quit)
        self._thread.finished.connect(self._worker.deleteLater)
        self._thread.finished.connect(self._thread_done)
        self._thread.start()
        self._update_state()

    def _on_progress(self, done: int, total: int, message: str) -> None:
        if total:
            self.progress.setRange(0, total)
            self.progress.setValue(done)
        else:
            self.progress.setRange(0, 0)
        self._set_status(message)

    def _on_finished(self, result: JobResult) -> None:
        self._result = result
        self.progress.hide()
        self.warning_list.addItems(result.warnings)
        if result.error and not result.tex_path.name:
            self._set_status(result.error, "error")
        elif result.error:
            self._set_status(f"LaTeX-Datei geschrieben, aber: {result.error}", "error")
        else:
            done = "PDF erstellt." if result.pdf_path else "LaTeX-Datei geschrieben."
            notes = f" {len(result.warnings)} Hinweis(e) unten." if result.warnings else ""
            self._set_status(done + notes, "ok")

    def _thread_done(self) -> None:
        self._thread.deleteLater()
        self._thread = None
        self._worker = None
        self._update_state()

    # ------------------------------------------------------------ results
    def open_folder(self) -> None:
        if self._result:
            QDesktopServices.openUrl(QUrl.fromLocalFile(str(self._result.tex_path.parent)))

    def open_pdf(self) -> None:
        if self._result and self._result.pdf_path:
            QDesktopServices.openUrl(QUrl.fromLocalFile(str(self._result.pdf_path)))

    def present(self) -> None:
        pdfpc = shutil.which("pdfpc")
        if pdfpc and self._result and self._result.pdf_path:
            subprocess.Popen([pdfpc, "--notes=right", str(self._result.pdf_path)])

    # ------------------------------------------------- appearance, state
    def apply_theme(self, dark: bool) -> None:
        app = QApplication.instance()
        if app is not None:
            app.setStyleSheet(stylesheet(dark))
        self.settings.setValue("dark_theme", dark)

    def set_fullscreen(self, fullscreen: bool) -> None:
        if fullscreen:
            self.showFullScreen()
        else:
            self.showNormal()

    def _restore_settings(self) -> None:
        geometry = self.settings.value("geometry")
        if geometry is not None:
            self.restoreGeometry(geometry)
        else:
            self.resize(760, 680)
        dark = self.settings.value("dark_theme", False, type=bool)
        self.dark_action.setChecked(dark)
        self.apply_theme(dark)
        mode = self.settings.value("mode", Mode.PRESENTER.value)
        index = self.mode_combo.findData(Mode(mode)) if mode in [m.value for m in Mode] else 0
        self.mode_combo.setCurrentIndex(max(index, 0))
        theme = self.settings.value("beamer_theme", "default")
        self.theme_combo.setCurrentText(theme if theme in THEMES else "default")
        self.pdf_check.setChecked(
            self.settings.value("build_pdf", True, type=bool) and self.pdf_check.isEnabled()
        )
        self.frame_titles_check.setChecked(self.settings.value("frame_titles", False, type=bool))

    def closeEvent(self, event) -> None:
        if self._thread is not None:
            QMessageBox.information(
                self, "Bitte warten", "Die Umwandlung läuft noch. Bitte kurz warten."
            )
            event.ignore()
            return
        if not self.isFullScreen():
            self.settings.setValue("geometry", self.saveGeometry())
        self.settings.setValue("mode", self._mode().value)
        self.settings.setValue("beamer_theme", self.theme_combo.currentText())
        self.settings.setValue("build_pdf", self.pdf_check.isChecked())
        self.settings.setValue("frame_titles", self.frame_titles_check.isChecked())
        super().closeEvent(event)
