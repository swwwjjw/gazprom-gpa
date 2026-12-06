"""Сервис чтения и подготовки данных для раздела III итоговой ведомости.

Для раздела III используется только лист «ГТК» файла «Раздел-3.xlsx».
Сервис предоставляет интерфейсу список доступных позиций, а Excel-сервису —
полные данные выбранных строк. Исходная книга при этом не изменяется.
"""

from __future__ import annotations

from pathlib import Path
from typing import Any

import pandas as pd


class Section3DataError(RuntimeError):
    """Возникает при ошибках чтения или проверки справочника раздела III."""


class Section3Service:
    """Читает позиции листа «ГТК» и проверяет выбор пользователя."""

    SHEET_NAME = "ГТК"
    FIRST_DATA_ROW = 3
    REQUIRED_COLUMNS = ("A", "B", "D", "F", "G", "H")

    def __init__(self, workbook_path: Path) -> None:
        """Сохраняет путь к исходному файлу; чтение выполняется по запросу."""
        self.workbook_path = workbook_path
        self._items_by_id: dict[str, dict[str, Any]] | None = None
        self._items: list[dict[str, str]] = []
        self._cached_mtime: float | None = None

    def _read_items(self) -> None:
        """Читает лист «ГТК» и обновляет кэш после изменения файла."""
        if not self.workbook_path.is_file():
            raise Section3DataError(
                f"Файл справочника раздела III не найден: {self.workbook_path.name}"
            )

        # Проверяем время изменения файла, чтобы не перечитывать большой Excel
        # при каждом запросе и при этом подхватывать его обновлённую версию.
        current_mtime = self.workbook_path.stat().st_mtime
        if self._items_by_id is not None and self._cached_mtime == current_mtime:
            return

        try:
            # В первой строке листа расположен заголовок раздела, во второй —
            # названия колонок. Поэтому данные начинаются с третьей строки.
            # Читаем A:H, поскольку нужные поля находятся в A, B, D, F, G и H.
            table = pd.read_excel(
                self.workbook_path,
                sheet_name=self.SHEET_NAME,
                header=None,
                skiprows=self.FIRST_DATA_ROW - 1,
                usecols="A:H",
                # Столбец A содержит текстовые идентификаторы (например, 2.10).
                # Без dtype Pandas может распознать их как числа и убрать ноль
                # в конце: «2.10» превратится в «2.1». Явно сохраняем строковый тип.
                dtype={0: str},
                engine="openpyxl",
            )
        except ValueError as exc:
            raise Section3DataError(
                f"В файле раздела III отсутствует лист «{self.SHEET_NAME}»."
            ) from exc
        except Exception as exc:
            raise Section3DataError("Не удалось прочитать файл раздела III.") from exc

        # После чтения диапазона A:H индекс DataFrame совпадает с номером
        # столбца Excel, начиная с нуля: A -> 0, B -> 1, ..., H -> 7.
        column_indexes = {
            letter: ord(letter) - ord("A") for letter in self.REQUIRED_COLUMNS
        }
        items_by_id: dict[str, dict[str, Any]] = {}
        items: list[dict[str, str]] = []

        for row_number, row in table.iterrows():
            position = self._clean_text(row.iloc[column_indexes["A"]])
            equipment_name = self._clean_text(row.iloc[column_indexes["B"]])

            # Строки без номера или наименования не являются выбираемыми работами.
            if not position or not equipment_name:
                continue

            # Составной ключ однозначно идентифицирует запись по номеру и названию.
            item_id = f"{position}||{equipment_name}"
            if item_id in items_by_id:
                raise Section3DataError(
                    f"В справочнике раздела III повторяется позиция {position}: "
                    f"{equipment_name}."
                )

            item_data = {
                "id": item_id,
                "label": f"{position} — {equipment_name}",
                "A": position,
                "B": equipment_name,
                "D": self._normalize_value(row.iloc[column_indexes["D"]]),
                "F": self._normalize_value(row.iloc[column_indexes["F"]]),
                "G": self._normalize_value(row.iloc[column_indexes["G"]]),
                "H": self._normalize_value(row.iloc[column_indexes["H"]]),
                # Исходный номер строки помогает диагностировать данные справочника.
                "source_row": int(row_number) + self.FIRST_DATA_ROW,
            }
            items_by_id[item_id] = item_data
            items.append({"id": item_id, "label": item_data["label"]})

        if not items:
            raise Section3DataError(
                f"На листе «{self.SHEET_NAME}» не найдены позиции для раздела III."
            )

        self._items_by_id = items_by_id
        self._items = items
        self._cached_mtime = current_mtime

    def get_items(self) -> list[dict[str, str]]:
        """Возвращает список выбора в порядке расположения строк в Excel."""
        self._read_items()
        return list(self._items)

    def get_selected_items(self, selected_ids: list[str]) -> list[dict[str, Any]]:
        """Проверяет идентификаторы и возвращает выбранные работы в исходном порядке."""
        self._read_items()
        assert self._items_by_id is not None

        selected_id_set = set(selected_ids)
        if len(selected_id_set) != len(selected_ids):
            raise Section3DataError("В списке выбранных работ раздела III есть дубликаты.")

        unknown_ids = selected_id_set.difference(self._items_by_id)
        if unknown_ids:
            raise Section3DataError(
                "Одна или несколько выбранных позиций отсутствуют "
                "в справочнике раздела III."
            )

        # Выбираем записи проходом по исходному списку, а не по порядку кликов.
        return [
            self._items_by_id[item["id"]]
            for item in self._items
            if item["id"] in selected_id_set
        ]

    @staticmethod
    def _clean_text(value: Any) -> str:
        """Преобразует значение ячейки в очищенный текст или пустую строку."""
        if value is None or pd.isna(value):
            return ""
        return str(value).strip()

    @staticmethod
    def _normalize_value(value: Any) -> Any:
        """Заменяет пустые значения Pandas на None и преобразует даты в datetime."""
        if value is None or pd.isna(value):
            return None
        if isinstance(value, pd.Timestamp):
            return value.to_pydatetime()
        return value
