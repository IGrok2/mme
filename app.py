"""
app.py
======
Графический интерфейс (PyQt6) для просмотра и редактирования метаданных
файлов Office (Word / Excel / PowerPoint).

Возможности:
  • Открытие файла кнопкой или перетаскиванием (drag-and-drop).
  • Редактирование всех основных метаданных и дат.
  • Смена языка интерфейса (English / Русский) в меню «Настройки».
  • Окно «О программе».
  • Современный дизайн (QSS-тема).

Запуск:
    python app.py
"""

from __future__ import annotations

import os
import sys
from datetime import datetime

from PyQt6.QtCore import Qt, QDateTime, QSettings
from PyQt6.QtGui import QAction, QActionGroup
from PyQt6.QtWidgets import (
    QApplication,
    QDateTimeEdit,
    QFileDialog,
    QFormLayout,
    QFrame,
    QGroupBox,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QMainWindow,
    QMessageBox,
    QPushButton,
    QScrollArea,
    QSpinBox,
    QVBoxLayout,
    QWidget,
)

from office_meta import (
    ALL_FIELDS,
    APP_FIELDS,
    CORE_FIELDS,
    OfficeDocument,
    format_w3cdtf,
    local_naive_to_utc,
    parse_w3cdtf,
    utc_to_local_naive,
)
from i18n import LANGUAGES, STYLESHEET, field_label, tr

SUPPORTED_EXT = {".docx", ".xlsx", ".pptx", ".docm", ".xlsm", ".pptm"}


def _file_filter(lang: str) -> str:
    return (
        "Office (*.docx *.xlsx *.pptx *.docm *.xlsm *.pptm);;"
        "Word (*.docx *.docm);;Excel (*.xlsx *.xlsm);;"
        "PowerPoint (*.pptx *.pptm);;"
        + ("All files (*.*)" if lang == "en" else "Все файлы (*.*)")
    )


class MetaEditor(QMainWindow):
    def __init__(self):
        super().__init__()
        self.settings = QSettings("OfficeMetaEditor", "OfficeMetaEditor")
        self.lang: str = self.settings.value("language", "en")
        if self.lang not in dict(LANGUAGES):
            self.lang = "en"

        self.doc: OfficeDocument | None = None
        self.editors: dict[str, QWidget] = {}
        self.field_label_widgets: dict[str, QLabel] = {}

        self.setAcceptDrops(True)  # включаем drag-and-drop
        self._build_ui()
        self.retranslate()

    # ------------------------------------------------------------------ #
    #  Построение интерфейса
    # ------------------------------------------------------------------ #
    def _build_ui(self) -> None:
        self.resize(680, 820)

        central = QWidget()
        central.setObjectName("central")
        self.setCentralWidget(central)
        root = QVBoxLayout(central)
        root.setContentsMargins(0, 0, 0, 0)
        root.setSpacing(0)

        # --- Шапка ---
        header = QFrame()
        header.setObjectName("header")
        header.setFixedHeight(84)
        h = QVBoxLayout(header)
        h.setContentsMargins(24, 14, 24, 14)
        h.setSpacing(2)
        self.header_title = QLabel()
        self.header_title.setObjectName("headerTitle")
        self.header_subtitle = QLabel()
        self.header_subtitle.setObjectName("headerSubtitle")
        h.addWidget(self.header_title)
        h.addWidget(self.header_subtitle)
        root.addWidget(header)

        # --- Тело с отступами ---
        body = QWidget()
        body_layout = QVBoxLayout(body)
        body_layout.setContentsMargins(20, 18, 20, 16)
        body_layout.setSpacing(14)
        root.addWidget(body, stretch=1)

        # Drop-зона / выбор файла
        self.drop_zone = QFrame()
        self.drop_zone.setObjectName("dropZone")
        self.drop_zone.setProperty("dragActive", False)
        dz = QHBoxLayout(self.drop_zone)
        dz.setContentsMargins(16, 14, 16, 14)
        self.open_btn = QPushButton()
        self.open_btn.clicked.connect(self.open_file)
        info = QVBoxLayout()
        info.setSpacing(2)
        self.path_label = QLabel()
        self.path_label.setObjectName("pathLabel")
        self.drop_hint = QLabel()
        self.drop_hint.setObjectName("dropHint")
        info.addWidget(self.path_label)
        info.addWidget(self.drop_hint)
        dz.addWidget(self.open_btn)
        dz.addLayout(info, stretch=1)
        body_layout.addWidget(self.drop_zone)

        # Прокручиваемая область с полями
        scroll = QScrollArea()
        scroll.setWidgetResizable(True)
        inner = QWidget()
        self.fields_layout = QVBoxLayout(inner)
        self.fields_layout.setContentsMargins(0, 0, 0, 0)
        self.fields_layout.setSpacing(14)

        self.core_group = self._make_group(CORE_FIELDS)
        self.app_group = self._make_group(APP_FIELDS)
        self.fields_layout.addWidget(self.core_group)
        self.fields_layout.addWidget(self.app_group)
        self.fields_layout.addStretch(1)

        scroll.setWidget(inner)
        body_layout.addWidget(scroll, stretch=1)

        # Нижняя панель кнопок
        bottom = QHBoxLayout()
        self.now_created_btn = QPushButton()
        self.now_created_btn.clicked.connect(lambda: self._set_now("created"))
        self.now_modified_btn = QPushButton()
        self.now_modified_btn.clicked.connect(lambda: self._set_now("modified"))
        self.save_as_btn = QPushButton()
        self.save_as_btn.clicked.connect(self.save_file_as)
        self.save_btn = QPushButton()
        self.save_btn.setObjectName("primary")
        self.save_btn.clicked.connect(self.save_file)

        bottom.addWidget(self.now_created_btn)
        bottom.addWidget(self.now_modified_btn)
        bottom.addStretch(1)
        bottom.addWidget(self.save_as_btn)
        bottom.addWidget(self.save_btn)
        body_layout.addLayout(bottom)

        self._build_menu()
        self._set_enabled(False)

    def _make_group(self, specs) -> QGroupBox:
        box = QGroupBox()
        form = QFormLayout(box)
        form.setRowWrapPolicy(QFormLayout.RowWrapPolicy.DontWrapRows)
        form.setHorizontalSpacing(14)
        form.setVerticalSpacing(10)
        box._specs = specs  # сохраняем для retranslate заголовка
        for spec in specs:
            widget = self._make_editor(spec.kind)
            self.editors[spec.key] = widget
            label = QLabel()
            self.field_label_widgets[spec.key] = label
            form.addRow(label, widget)
        return box

    def _make_editor(self, kind: str) -> QWidget:
        if kind == "datetime":
            w = QDateTimeEdit()
            w.setCalendarPopup(True)
            w.setDisplayFormat("yyyy-MM-dd HH:mm:ss")
            w.setDateTime(QDateTime.currentDateTime())
            return w
        if kind == "int":
            w = QSpinBox()
            w.setRange(0, 10_000_000)
            return w
        return QLineEdit()

    def _build_menu(self) -> None:
        menubar = self.menuBar()
        menubar.clear()
        self.settings_menu = menubar.addMenu("")

        self.lang_menu = self.settings_menu.addMenu("")
        self.lang_group = QActionGroup(self)
        self.lang_group.setExclusive(True)
        self.lang_actions: dict[str, QAction] = {}
        for code, _ in LANGUAGES:
            act = QAction("", self, checkable=True)
            act.setChecked(code == self.lang)
            act.triggered.connect(lambda _=False, c=code: self.set_language(c))
            self.lang_group.addAction(act)
            self.lang_menu.addAction(act)
            self.lang_actions[code] = act

        self.settings_menu.addSeparator()
        self.about_action = QAction("", self)
        self.about_action.triggered.connect(self.show_about)
        self.settings_menu.addAction(self.about_action)

    # ------------------------------------------------------------------ #
    #  Переводы / смена языка
    # ------------------------------------------------------------------ #
    def retranslate(self) -> None:
        self.setWindowTitle(tr(self.lang, "window_title"))
        self.header_title.setText(tr(self.lang, "header_title"))
        self.header_subtitle.setText(tr(self.lang, "header_subtitle"))
        self.open_btn.setText(tr(self.lang, "open_btn"))
        self.drop_hint.setText(tr(self.lang, "drop_hint"))
        if self.doc is None:
            self.path_label.setText(tr(self.lang, "no_file"))
        self.core_group.setTitle(tr(self.lang, "core_group"))
        self.app_group.setTitle(tr(self.lang, "app_group"))
        self.now_created_btn.setText(tr(self.lang, "now_created"))
        self.now_modified_btn.setText(tr(self.lang, "now_modified"))
        self.save_btn.setText(tr(self.lang, "save_btn"))
        self.save_as_btn.setText(tr(self.lang, "save_as_btn"))

        for key, label in self.field_label_widgets.items():
            label.setText(field_label(self.lang, key) + ":")

        # Меню
        self.settings_menu.setTitle(tr(self.lang, "menu_settings"))
        self.lang_menu.setTitle(tr(self.lang, "menu_language"))
        self.about_action.setText(tr(self.lang, "menu_about"))
        for code, name_key in LANGUAGES:
            self.lang_actions[code].setText(tr(self.lang, name_key))

        # Статус-бар
        if self.doc is None:
            self.statusBar().showMessage(tr(self.lang, "ready"))
        else:
            self.statusBar().showMessage(
                tr(self.lang, "loaded").format(name=os.path.basename(self.doc.path))
            )

    def set_language(self, code: str) -> None:
        if code == self.lang:
            return
        self.lang = code
        self.settings.setValue("language", code)
        self.lang_actions[code].setChecked(True)
        self.retranslate()

    def show_about(self) -> None:
        QMessageBox.about(
            self, tr(self.lang, "about_title"), tr(self.lang, "about_text")
        )

    # ------------------------------------------------------------------ #
    #  Drag-and-drop
    # ------------------------------------------------------------------ #
    def _first_supported_path(self, event) -> str | None:
        if not event.mimeData().hasUrls():
            return None
        for url in event.mimeData().urls():
            path = url.toLocalFile()
            if path and os.path.splitext(path)[1].lower() in SUPPORTED_EXT:
                return path
        return None

    def dragEnterEvent(self, event) -> None:
        if self._first_supported_path(event):
            event.acceptProposedAction()
            self._set_drag_active(True)
        else:
            event.ignore()

    def dragLeaveEvent(self, event) -> None:
        self._set_drag_active(False)

    def dropEvent(self, event) -> None:
        self._set_drag_active(False)
        path = self._first_supported_path(event)
        if path:
            event.acceptProposedAction()
            self._open_path(path)

    def _set_drag_active(self, active: bool) -> None:
        self.drop_zone.setProperty("dragActive", active)
        # Принудительно перерисовать стиль
        self.drop_zone.style().unpolish(self.drop_zone)
        self.drop_zone.style().polish(self.drop_zone)

    # ------------------------------------------------------------------ #
    #  Открытие / сохранение
    # ------------------------------------------------------------------ #
    def open_file(self) -> None:
        path, _ = QFileDialog.getOpenFileName(
            self, tr(self.lang, "choose_file"), "", _file_filter(self.lang)
        )
        if path:
            self._open_path(path)

    def _open_path(self, path: str) -> None:
        if os.path.splitext(path)[1].lower() not in SUPPORTED_EXT:
            QMessageBox.warning(
                self, tr(self.lang, "open_error_title"), tr(self.lang, "unsupported")
            )
            return
        try:
            self.doc = OfficeDocument(path)
            self._load_into_form()
        except Exception as exc:  # noqa: BLE001
            import traceback
            QMessageBox.critical(
                self, tr(self.lang, "open_error_title"),
                f"{exc}\n\n{traceback.format_exc()}",
            )
            self.doc = None
            return

        self.path_label.setText(path)
        self._set_enabled(True)
        self.statusBar().showMessage(
            tr(self.lang, "loaded").format(name=os.path.basename(path))
        )

    def _load_into_form(self) -> None:
        assert self.doc is not None
        for spec in ALL_FIELDS:
            value = self.doc.get(spec)
            widget = self.editors[spec.key]
            if spec.kind == "datetime":
                dt = parse_w3cdtf(value)
                qdt = QDateTime.currentDateTime()
                if dt is not None:
                    try:
                        local = utc_to_local_naive(dt)
                        cand = QDateTime(
                            local.year, local.month, local.day,
                            local.hour, local.minute, local.second,
                        )
                        if cand.isValid():
                            qdt = cand
                    except (ValueError, OverflowError, OSError):
                        pass
                widget.setDateTime(qdt)
            elif spec.kind == "int":
                num = 0
                try:
                    num = int(float(value)) if value else 0
                except (ValueError, TypeError):
                    num = 0
                num = max(widget.minimum(), min(widget.maximum(), num))
                widget.setValue(num)
            else:
                widget.setText(value or "")

    def _collect_from_form(self) -> None:
        assert self.doc is not None
        for spec in ALL_FIELDS:
            widget = self.editors[spec.key]
            if spec.kind == "datetime":
                qdt = widget.dateTime()
                py_local = datetime(
                    qdt.date().year(), qdt.date().month(), qdt.date().day(),
                    qdt.time().hour(), qdt.time().minute(), qdt.time().second(),
                )
                value = format_w3cdtf(local_naive_to_utc(py_local))
            elif spec.kind == "int":
                value = str(widget.value()) if widget.value() != 0 else ""
            else:
                value = widget.text().strip()
            self.doc.set(spec, value)

    def _set_now(self, key: str) -> None:
        self.editors[key].setDateTime(QDateTime.currentDateTime())

    def save_file(self) -> None:
        if self.doc is not None:
            self._confirm_and_save(self.doc.path)

    def save_file_as(self) -> None:
        if self.doc is None:
            return
        path, _ = QFileDialog.getSaveFileName(
            self, tr(self.lang, "save_as_dialog"), self.doc.path, _file_filter(self.lang)
        )
        if path:
            self._confirm_and_save(path)

    def _confirm_and_save(self, target: str) -> None:
        assert self.doc is not None
        try:
            self._collect_from_form()
            saved = self.doc.save(target)
            self.path_label.setText(saved)
            self.statusBar().showMessage(tr(self.lang, "saved").format(path=saved))
            QMessageBox.information(
                self, tr(self.lang, "done_title"),
                tr(self.lang, "done_text").format(path=saved),
            )
        except Exception as exc:  # noqa: BLE001
            QMessageBox.critical(self, tr(self.lang, "save_error_title"), str(exc))

    def _set_enabled(self, state: bool) -> None:
        for w in self.editors.values():
            w.setEnabled(state)
        for btn in (
            self.save_btn, self.save_as_btn,
            self.now_created_btn, self.now_modified_btn,
        ):
            btn.setEnabled(state)


def main() -> None:
    app = QApplication(sys.argv)
    app.setApplicationName("Office Meta Editor")
    app.setStyleSheet(STYLESHEET)
    win = MetaEditor()
    win.show()
    sys.exit(app.exec())


if __name__ == "__main__":
    main()
