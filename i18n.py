"""
i18n.py
=======
Переводы интерфейса (English по умолчанию + Русский) и красивая тема (QSS).
"""

from __future__ import annotations

# --------------------------------------------------------------------------- #
#  Тексты интерфейса
# --------------------------------------------------------------------------- #
UI = {
    "en": {
        "window_title": "Office Meta Editor",
        "header_title": "Office Meta Editor",
        "header_subtitle": "View & edit metadata inside Word, Excel and PowerPoint files",
        "open_btn": "📂  Open file…",
        "no_file": "No file selected",
        "drop_hint": "Drag & drop a Word / Excel / PowerPoint file here",
        "core_group": "Core properties",
        "app_group": "Application properties",
        "now_created": "Created → now",
        "now_modified": "Modified → now",
        "save_btn": "💾  Save",
        "save_as_btn": "Save as…",
        "ready": "Ready. Open an Office file to start editing.",
        "loaded": "Loaded: {name}",
        "saved": "Saved: {path}",
        "menu_settings": "Settings",
        "menu_language": "Language",
        "menu_about": "About…",
        "lang_en": "English",
        "lang_ru": "Русский",
        "about_title": "About Office Meta Editor",
        "about_text": (
            "<h3>Office Meta Editor</h3>"
            "<p>A desktop tool to view and edit the metadata stored inside "
            "Microsoft Office files (Word, Excel, PowerPoint).</p>"
            "<p>You can change the author, title, subject, keywords, "
            "creation &amp; modification dates and more — directly inside the file.</p>"
            "<p>Built with <b>PyQt6</b>. Works by editing "
            "<code>docProps/core.xml</code> and <code>docProps/app.xml</code> "
            "inside the document package.</p>"
            "<p>Version 1.0</p>"
        ),
        "open_error_title": "Open error",
        "save_error_title": "Save error",
        "done_title": "Done",
        "done_text": "Metadata saved:\n{path}",
        "choose_file": "Choose an Office file",
        "save_as_dialog": "Save as",
        "unsupported": "Unsupported file type. Choose a .docx / .xlsx / .pptx file.",
    },
    "ru": {
        "window_title": "Office Meta Editor",
        "header_title": "Редактор метаданных Office",
        "header_subtitle": "Просмотр и редактирование метаданных в файлах Word, Excel и PowerPoint",
        "open_btn": "📂  Открыть файл…",
        "no_file": "Файл не выбран",
        "drop_hint": "Перетащите сюда файл Word / Excel / PowerPoint",
        "core_group": "Основные свойства",
        "app_group": "Свойства приложения",
        "now_created": "Создан → сейчас",
        "now_modified": "Изменён → сейчас",
        "save_btn": "💾  Сохранить",
        "save_as_btn": "Сохранить как…",
        "ready": "Готово. Откройте файл Office для редактирования.",
        "loaded": "Загружено: {name}",
        "saved": "Сохранено: {path}",
        "menu_settings": "Настройки",
        "menu_language": "Язык",
        "menu_about": "О программе…",
        "lang_en": "English",
        "lang_ru": "Русский",
        "about_title": "О программе Office Meta Editor",
        "about_text": (
            "<h3>Office Meta Editor</h3>"
            "<p>Десктоп-утилита для просмотра и редактирования метаданных внутри "
            "файлов Microsoft Office (Word, Excel, PowerPoint).</p>"
            "<p>Можно менять автора, заголовок, тему, ключевые слова, "
            "даты создания и изменения и многое другое — прямо внутри файла.</p>"
            "<p>Сделано на <b>PyQt6</b>. Работает через правку "
            "<code>docProps/core.xml</code> и <code>docProps/app.xml</code> "
            "внутри пакета документа.</p>"
            "<p>Версия 1.0</p>"
        ),
        "open_error_title": "Ошибка открытия",
        "save_error_title": "Ошибка сохранения",
        "done_title": "Готово",
        "done_text": "Метаданные сохранены:\n{path}",
        "choose_file": "Выберите файл Office",
        "save_as_dialog": "Сохранить как",
        "unsupported": "Неподдерживаемый тип файла. Выберите .docx / .xlsx / .pptx.",
    },
}

# Переводы подписей полей (ключи совпадают с FieldSpec.key)
FIELD_LABELS = {
    "en": {
        "title": "Title",
        "subject": "Subject",
        "creator": "Author",
        "keywords": "Keywords",
        "description": "Description / Comments",
        "lastModifiedBy": "Last modified by",
        "revision": "Revision number",
        "category": "Category",
        "contentStatus": "Content status",
        "language": "Language",
        "created": "Created date",
        "modified": "Modified date",
        "Application": "Application",
        "AppVersion": "App version",
        "Company": "Company",
        "Manager": "Manager",
        "TotalTime": "Editing time (min)",
    },
    "ru": {
        "title": "Заголовок",
        "subject": "Тема",
        "creator": "Автор",
        "keywords": "Ключевые слова",
        "description": "Описание / Комментарии",
        "lastModifiedBy": "Кем изменён",
        "revision": "Номер редакции",
        "category": "Категория",
        "contentStatus": "Статус содержимого",
        "language": "Язык",
        "created": "Дата создания",
        "modified": "Дата изменения",
        "Application": "Приложение",
        "AppVersion": "Версия приложения",
        "Company": "Компания",
        "Manager": "Руководитель",
        "TotalTime": "Время правки (мин)",
    },
}

# Языки, доступные в меню (код -> ключ названия)
LANGUAGES = [("en", "lang_en"), ("ru", "lang_ru")]


def tr(lang: str, key: str) -> str:
    """Возвращает строку UI для языка lang; падает обратно на English."""
    return UI.get(lang, UI["en"]).get(key, UI["en"].get(key, key))


def field_label(lang: str, key: str) -> str:
    return FIELD_LABELS.get(lang, FIELD_LABELS["en"]).get(key, key)


# --------------------------------------------------------------------------- #
#  Современная светлая тема (QSS)
# --------------------------------------------------------------------------- #
STYLESHEET = """
* {
    font-family: "Segoe UI Variable Text", "Segoe UI", "Segoe UI Variable", Arial, sans-serif;
    font-size: 14px;
    color: #1b1b1b;
}
QMainWindow, QWidget#central {
    background: #f3f3f3;
}

/* Шапка (Mica-стиль Windows 11) */
QFrame#header {
    background: #fbfbfb;
    border: none;
    border-bottom: 1px solid #e5e5e5;
}
QLabel#headerTitle {
    color: #1b1b1b;
    font-size: 20px;
    font-weight: 600;
}
QLabel#headerSubtitle {
    color: #5d5d5d;
    font-size: 12px;
}

/* Карточка drop-зоны / пути */
QFrame#dropZone {
    background: #ffffff;
    border: 1px dashed #c4c4c4;
    border-radius: 8px;
}
QFrame#dropZone[dragActive="true"] {
    border: 1px dashed #005fb8;
    background: #f0f6fc;
}
QLabel#dropHint {
    color: #8a8a8a;
    font-size: 12px;
}
QLabel#pathLabel {
    color: #005fb8;
    font-weight: 600;
}

/* Группы полей (карточки WinUI) */
QGroupBox {
    background: #ffffff;
    border: 1px solid #e5e5e5;
    border-radius: 8px;
    margin-top: 16px;
    padding: 14px 16px 10px 16px;
    font-weight: 600;
}
QGroupBox::title {
    subcontrol-origin: margin;
    subcontrol-position: top left;
    left: 14px;
    padding: 2px 8px;
    color: #1b1b1b;
    background: transparent;
}

/* Текстовые поля WinUI: лёгкая нижняя граница, при фокусе — акцентная линия */
QLineEdit, QDateTimeEdit, QSpinBox {
    background: #ffffff;
    border: 1px solid #d1d1d1;
    border-bottom: 2px solid #c4c4c4;
    border-radius: 5px;
    padding: 6px 10px;
    selection-background-color: #005fb8;
    selection-color: #ffffff;
}
QLineEdit:hover, QDateTimeEdit:hover, QSpinBox:hover {
    background: #fafafa;
    border-bottom: 2px solid #b0b0b0;
}
QLineEdit:focus, QDateTimeEdit:focus, QSpinBox:focus {
    border: 1px solid #d1d1d1;
    border-bottom: 2px solid #005fb8;
    background: #ffffff;
}
QLineEdit:disabled, QDateTimeEdit:disabled, QSpinBox:disabled {
    background: #f5f5f5;
    color: #a0a0a0;
    border-bottom: 1px solid #e0e0e0;
}
QDateTimeEdit::drop-down, QSpinBox::up-button, QSpinBox::down-button {
    border: none;
    background: transparent;
    width: 20px;
}
QCalendarWidget QWidget { background: #ffffff; }

/* Кнопки Windows 11 (Standard) */
QPushButton {
    background: #fbfbfb;
    border: 1px solid #d1d1d1;
    border-radius: 5px;
    padding: 8px 18px;
    font-weight: 400;
    min-height: 16px;
}
QPushButton:hover {
    background: #f5f5f5;
    border: 1px solid #c4c4c4;
}
QPushButton:pressed {
    background: #f0f0f0;
    color: #5d5d5d;
}
QPushButton:disabled {
    color: #a0a0a0;
    background: #f5f5f5;
    border: 1px solid #e5e5e5;
}

/* Акцентная кнопка (Accent button) */
QPushButton#primary {
    background: #005fb8;
    color: #ffffff;
    border: 1px solid #005fb8;
    font-weight: 600;
}
QPushButton#primary:hover { background: #1a6fc4; border: 1px solid #1a6fc4; }
QPushButton#primary:pressed { background: #2a7ad0; color: #e8e8e8; }
QPushButton#primary:disabled { background: #cfcfcf; border: 1px solid #cfcfcf; color: #ffffff; }

/* Меню */
QMenuBar {
    background: #f3f3f3;
    border-bottom: 1px solid #e5e5e5;
}
QMenuBar::item { padding: 6px 12px; background: transparent; border-radius: 5px; }
QMenuBar::item:selected { background: #ededed; }
QMenu {
    background: #fbfbfb;
    border: 1px solid #e0e0e0;
    border-radius: 8px;
    padding: 5px;
}
QMenu::item { padding: 7px 28px 7px 14px; border-radius: 5px; }
QMenu::item:selected { background: #ededed; }
QMenu::separator { height: 1px; background: #e5e5e5; margin: 4px 8px; }

/* Статус-бар и скролл */
QStatusBar { background: #fbfbfb; color: #5d5d5d; border-top: 1px solid #e5e5e5; }
QScrollArea { border: none; background: transparent; }
QScrollBar:vertical { background: transparent; width: 12px; margin: 2px; }
QScrollBar::handle:vertical { background: #c4c4c4; border-radius: 6px; min-height: 30px; }
QScrollBar::handle:vertical:hover { background: #a0a0a0; }
QScrollBar::add-line, QScrollBar::sub-line { height: 0; }
"""

