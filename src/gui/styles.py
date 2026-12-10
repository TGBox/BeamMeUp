"""Light and dark Qt stylesheets with high contrast."""

_BASE = """
QWidget {{ background: {background}; color: {text}; font-size: 10pt; }}
QGroupBox {{ border: 1px solid {border}; border-radius: 6px; margin-top: 14px; padding: 8px; }}
QGroupBox::title {{ subcontrol-origin: margin; left: 10px; padding: 0 4px; font-weight: bold; }}
QLineEdit, QComboBox, QListWidget {{
    background: {field}; border: 1px solid {border}; border-radius: 4px; padding: 4px;
}}
QComboBox QAbstractItemView {{ background: {field}; selection-background-color: {accent}; }}
QPushButton {{
    background: {button}; border: 1px solid {border}; border-radius: 4px; padding: 6px 14px;
}}
QPushButton:hover {{ border-color: {accent}; }}
QPushButton:disabled {{ color: {muted}; }}
QPushButton#primary {{ background: {accent}; color: {accent_text}; font-weight: bold; border: none; }}
QPushButton#primary:disabled {{ background: {border}; color: {muted}; }}
QProgressBar {{ border: 1px solid {border}; border-radius: 4px; text-align: center; background: {field}; }}
QProgressBar::chunk {{ background: {accent}; border-radius: 3px; }}
QLabel#dropzone {{
    border: 2px dashed {border}; border-radius: 8px; padding: 18px; color: {muted};
}}
QLabel#dropzone[active="true"] {{ border-color: {accent}; color: {text}; }}
QLabel#status[state="error"] {{ color: {error}; font-weight: bold; }}
QLabel#status[state="ok"] {{ color: {ok}; font-weight: bold; }}
QCheckBox::indicator {{
    width: 14px; height: 14px; border: 1px solid {border}; border-radius: 3px; background: {field};
}}
QCheckBox::indicator:checked {{ background: {accent}; border-color: {accent}; }}
QCheckBox::indicator:disabled {{ background: {button}; }}
QMenuBar, QMenu {{ background: {button}; }}
QMenu::item:selected, QMenuBar::item:selected {{ background: {accent}; color: {accent_text}; }}
"""

LIGHT = _BASE.format(
    background="#f6f7f9",
    text="#14161a",
    field="#ffffff",
    button="#eceef2",
    border="#b8bec9",
    muted="#5b6270",
    accent="#1f5fbf",
    accent_text="#ffffff",
    error="#b3261e",
    ok="#1b6e3a",
)

DARK = _BASE.format(
    background="#1b1d22",
    text="#eef0f4",
    field="#262930",
    button="#2e323a",
    border="#4a505c",
    muted="#a3a9b5",
    accent="#5b9bff",
    accent_text="#0d1117",
    error="#ff8a80",
    ok="#7ee2a0",
)


def stylesheet(dark: bool) -> str:
    return DARK if dark else LIGHT
