"""
office_meta.py
==============
Движок для чтения и записи метаданных внутри файлов Office Open XML
(.docx, .xlsx, .pptx).

Эти форматы — обычные ZIP-архивы. Метаданные хранятся в двух XML-файлах:
    docProps/core.xml  — основные свойства (автор, заголовок, даты, и т.д.)
    docProps/app.xml   — свойства приложения (программа, компания, и т.д.)

Модуль работает напрямую с XML, поэтому одинаково поддерживает Word, Excel
и PowerPoint без сторонних зависимостей.
"""

from __future__ import annotations

import os
import shutil
import tempfile
import zipfile
from dataclasses import dataclass, field
from datetime import datetime, timezone
from typing import Optional
import xml.etree.ElementTree as ET


# --------------------------------------------------------------------------- #
#  Пространства имён OOXML
# --------------------------------------------------------------------------- #
NS = {
    "cp": "http://schemas.openxmlformats.org/package/2006/metadata/core-properties",
    "dc": "http://purl.org/dc/elements/1.1/",
    "dcterms": "http://purl.org/dc/terms/",
    "dcmitype": "http://purl.org/dc/dcmitype/",
    "xsi": "http://www.w3.org/2001/XMLSchema-instance",
    "ep": "http://schemas.openxmlformats.org/officeDocument/2006/extended-properties",
    "vt": "http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes",
}

# Чтобы ElementTree писал нормальные префиксы (cp:, dc: ...), а не ns0:, ns1:
for prefix, uri in NS.items():
    ET.register_namespace(prefix, uri)

CORE_PART = "docProps/core.xml"
APP_PART = "docProps/app.xml"

CONTENT_TYPES_PART = "[Content_Types].xml"


def _q(prefix: str, tag: str) -> str:
    """Возвращает квалифицированное имя тега вида {uri}tag."""
    return f"{{{NS[prefix]}}}{tag}"


# --------------------------------------------------------------------------- #
#  Описание полей
# --------------------------------------------------------------------------- #
@dataclass
class FieldSpec:
    key: str            # внутренний ключ (используется в UI)
    label: str          # человекочитаемое имя
    prefix: str         # префикс пространства имён
    tag: str            # имя тега
    part: str           # CORE_PART или APP_PART
    kind: str = "text"  # "text" | "datetime" | "int"
    dcterms_type: bool = False  # нужен ли атрибут xsi:type="dcterms:W3CDTF"


# Поля из core.xml — самые важные метаданные документа.
CORE_FIELDS = [
    FieldSpec("title",          "Заголовок",            "dc", "title",            CORE_PART),
    FieldSpec("subject",        "Тема",                 "dc", "subject",          CORE_PART),
    FieldSpec("creator",        "Автор",                "dc", "creator",          CORE_PART),
    FieldSpec("keywords",       "Ключевые слова",       "cp", "keywords",         CORE_PART),
    FieldSpec("description",    "Описание / Комментарии","dc","description",       CORE_PART),
    FieldSpec("lastModifiedBy", "Кем изменён",          "cp", "lastModifiedBy",   CORE_PART),
    FieldSpec("revision",       "Номер редакции",       "cp", "revision",         CORE_PART, kind="int"),
    FieldSpec("category",       "Категория",            "cp", "category",         CORE_PART),
    FieldSpec("contentStatus",  "Статус содержимого",   "cp", "contentStatus",    CORE_PART),
    FieldSpec("language",       "Язык",                 "dc", "language",         CORE_PART),
    FieldSpec("created",        "Дата создания",        "dcterms", "created",     CORE_PART, kind="datetime", dcterms_type=True),
    FieldSpec("modified",       "Дата изменения",       "dcterms", "modified",    CORE_PART, kind="datetime", dcterms_type=True),
]

# Поля из app.xml — свойства приложения.
APP_FIELDS = [
    FieldSpec("Application", "Приложение",        "ep", "Application", APP_PART),
    FieldSpec("AppVersion",  "Версия приложения", "ep", "AppVersion",  APP_PART),
    FieldSpec("Company",     "Компания",          "ep", "Company",     APP_PART),
    FieldSpec("Manager",     "Руководитель",      "ep", "Manager",     APP_PART),
    FieldSpec("TotalTime",   "Время правки (мин)","ep", "TotalTime",   APP_PART, kind="int"),
]

ALL_FIELDS = CORE_FIELDS + APP_FIELDS


# --------------------------------------------------------------------------- #
#  Работа с датами (формат W3CDTF, например 2021-01-01T12:30:00Z)
# --------------------------------------------------------------------------- #
def parse_w3cdtf(value: str) -> Optional[datetime]:
    """Парсит дату из формата OOXML в datetime (в UTC). None при ошибке."""
    if not value:
        return None
    v = value.strip()
    # Нормализуем суффикс Z к +00:00, чтобы понял fromisoformat
    if v.endswith("Z"):
        v = v[:-1] + "+00:00"
    try:
        dt = datetime.fromisoformat(v)
    except ValueError:
        # Запасные форматы без таймзоны
        for fmt in ("%Y-%m-%dT%H:%M:%S", "%Y-%m-%d"):
            try:
                dt = datetime.strptime(value.strip().rstrip("Z"), fmt)
                break
            except ValueError:
                continue
        else:
            return None
    if dt.tzinfo is None:
        dt = dt.replace(tzinfo=timezone.utc)
    return dt.astimezone(timezone.utc)


def format_w3cdtf(dt: datetime) -> str:
    """datetime -> строка формата OOXML (UTC, с суффиксом Z)."""
    if dt.tzinfo is None:
        dt = dt.replace(tzinfo=timezone.utc)
    dt = dt.astimezone(timezone.utc)
    return dt.strftime("%Y-%m-%dT%H:%M:%SZ")


def _local_offset():
    """Текущее смещение местного времени от UTC (timedelta).

    Берётся один раз для «сейчас». Используем фиксированное смещение и
    ручную арифметику, чтобы не вызывать astimezone() для произвольных дат —
    на Windows он падает с OSError для дат раньше 1970 года.
    """
    return datetime.now(timezone.utc).astimezone().utcoffset() or timezone.utc.utcoffset(None)


def utc_to_local_naive(dt: datetime) -> datetime:
    """UTC-datetime -> наивный datetime в местном времени (безопасно для любых дат)."""
    if dt.tzinfo is None:
        dt = dt.replace(tzinfo=timezone.utc)
    dt = dt.astimezone(timezone.utc)
    return (dt + _local_offset()).replace(tzinfo=None)


def local_naive_to_utc(dt: datetime) -> datetime:
    """Наивный datetime в местном времени -> UTC-datetime (безопасно для любых дат)."""
    return (dt - _local_offset()).replace(tzinfo=timezone.utc)


# --------------------------------------------------------------------------- #
#  Шаблоны частей, если их нет в архиве
# --------------------------------------------------------------------------- #
_CORE_TEMPLATE = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n'
    '<cp:coreProperties '
    'xmlns:cp="{cp}" xmlns:dc="{dc}" xmlns:dcterms="{dcterms}" '
    'xmlns:dcmitype="{dcmitype}" xmlns:xsi="{xsi}"></cp:coreProperties>'
).format(**NS)

_APP_TEMPLATE = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n'
    '<Properties xmlns="{ep}" xmlns:vt="{vt}"></Properties>'
).format(**NS)

_CORE_OVERRIDE = (
    '<Override PartName="/docProps/core.xml" '
    'ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>'
)
_APP_OVERRIDE = (
    '<Override PartName="/docProps/app.xml" '
    'ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>'
)


# --------------------------------------------------------------------------- #
#  Основной класс
# --------------------------------------------------------------------------- #
class OfficeDocument:
    """Открывает Office-файл и даёт доступ к его метаданным."""

    SUPPORTED_EXT = {".docx", ".xlsx", ".pptx", ".docm", ".xlsm", ".pptm"}

    def __init__(self, path: str):
        self.path = path
        if not zipfile.is_zipfile(path):
            raise ValueError(
                "Файл не является корректным Office-документом (не ZIP-контейнер)."
            )
        self._names: list[str] = []
        self._core_tree: Optional[ET.ElementTree] = None
        self._app_tree: Optional[ET.ElementTree] = None
        self._content_types: Optional[bytes] = None
        self._load()

    # ---------------------- загрузка ---------------------- #
    def _load(self) -> None:
        with zipfile.ZipFile(self.path, "r") as zf:
            self._names = zf.namelist()

            if CORE_PART in self._names:
                self._core_tree = ET.ElementTree(
                    ET.fromstring(zf.read(CORE_PART))
                )
            else:
                self._core_tree = ET.ElementTree(ET.fromstring(_CORE_TEMPLATE))

            if APP_PART in self._names:
                self._app_tree = ET.ElementTree(ET.fromstring(zf.read(APP_PART)))
            else:
                self._app_tree = ET.ElementTree(ET.fromstring(_APP_TEMPLATE))

            if CONTENT_TYPES_PART in self._names:
                self._content_types = zf.read(CONTENT_TYPES_PART)

    def _tree_for(self, part: str) -> ET.ElementTree:
        return self._core_tree if part == CORE_PART else self._app_tree

    # ---------------------- чтение ---------------------- #
    def get(self, spec: FieldSpec) -> str:
        root = self._tree_for(spec.part).getroot()
        el = root.find(_q(spec.prefix, spec.tag))
        return el.text or "" if el is not None else ""

    def read_all(self) -> dict[str, str]:
        """Возвращает словарь {key: значение} по всем известным полям."""
        return {spec.key: self.get(spec) for spec in ALL_FIELDS}

    # ---------------------- запись ---------------------- #
    def set(self, spec: FieldSpec, value: str) -> None:
        root = self._tree_for(spec.part).getroot()
        el = root.find(_q(spec.prefix, spec.tag))
        value = value if value is not None else ""

        if value == "":
            # Пустое значение — удаляем элемент (кроме app-полей оставляем как есть пустыми)
            if el is not None and spec.part == CORE_PART:
                root.remove(el)
            elif el is not None:
                el.text = ""
            return

        if el is None:
            el = ET.SubElement(root, _q(spec.prefix, spec.tag))
            if spec.dcterms_type:
                el.set(_q("xsi", "type"), "dcterms:W3CDTF")
        el.text = value

    def set_value(self, key: str, value: str) -> None:
        spec = next((s for s in ALL_FIELDS if s.key == key), None)
        if spec is not None:
            self.set(spec, value)

    # ---------------------- сохранение ---------------------- #
    def save(self, out_path: Optional[str] = None) -> str:
        """
        Записывает изменения. Если out_path не задан — перезаписывает исходный
        файл (через временный файл, чтобы не повредить оригинал при сбое).
        Возвращает путь к сохранённому файлу.
        """
        target = out_path or self.path
        core_bytes = self._serialize(self._core_tree)
        app_bytes = self._serialize(self._app_tree)
        content_types = self._ensure_content_types()

        # Пишем во временный файл рядом с целью, затем заменяем.
        dir_name = os.path.dirname(os.path.abspath(target)) or "."
        fd, tmp_path = tempfile.mkstemp(suffix=".tmp", dir=dir_name)
        os.close(fd)

        try:
            with zipfile.ZipFile(self.path, "r") as zin, \
                 zipfile.ZipFile(tmp_path, "w", zipfile.ZIP_DEFLATED) as zout:
                written = set()
                for item in zin.infolist():
                    name = item.filename
                    if name == CORE_PART:
                        zout.writestr(item, core_bytes)
                    elif name == APP_PART:
                        zout.writestr(item, app_bytes)
                    elif name == CONTENT_TYPES_PART:
                        zout.writestr(item, content_types)
                    else:
                        zout.writestr(item, zin.read(name))
                    written.add(name)

                # Добавляем части, которых раньше не было.
                if CORE_PART not in written:
                    zout.writestr(CORE_PART, core_bytes)
                if APP_PART not in written:
                    zout.writestr(APP_PART, app_bytes)

            shutil.move(tmp_path, target)
        finally:
            if os.path.exists(tmp_path):
                os.remove(tmp_path)

        self.path = target
        return target

    def _serialize(self, tree: ET.ElementTree) -> bytes:
        return ET.tostring(tree.getroot(), encoding="UTF-8", xml_declaration=True)

    def _ensure_content_types(self) -> bytes:
        """Гарантирует, что [Content_Types].xml объявляет core.xml и app.xml."""
        if self._content_types is None:
            return b""  # не трогаем, если части не было (маловероятно)
        text = self._content_types.decode("utf-8")
        injected = ""
        if "docProps/core.xml" not in text:
            injected += _CORE_OVERRIDE
        if "docProps/app.xml" not in text:
            injected += _APP_OVERRIDE
        if injected:
            text = text.replace("</Types>", injected + "</Types>")
        return text.encode("utf-8")


# --------------------------------------------------------------------------- #
#  Небольшой self-test при прямом запуске
# --------------------------------------------------------------------------- #
if __name__ == "__main__":
    import sys

    if len(sys.argv) < 2:
        print("Использование: python office_meta.py <файл.docx|xlsx|pptx>")
        sys.exit(1)

    doc = OfficeDocument(sys.argv[1])
    print(f"Метаданные файла: {sys.argv[1]}\n" + "-" * 40)
    for spec in ALL_FIELDS:
        print(f"{spec.label:25}: {doc.get(spec)}")
