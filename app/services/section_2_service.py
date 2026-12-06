"""Сервис чтения и подготовки данных для раздела II итоговой ведомости.

Модуль отвечает только за справочник дополнительных работ из файла
«Раздел-2.xlsx». Он не изменяет исходную книгу и возвращает данные в том
порядке, в котором позиции расположены на листе «ГТК».
"""

from __future__ import annotations

from pathlib import Path
from typing import Any

import pandas as pd


class Section2DataError(RuntimeError):
    """Возникает при ошибках чтения или проверки справочника раздела II."""


class Section2Service:
    """Предоставляет список доступных работ и данные выбранных позиций."""

    SHEET_NAME = "ГТК"
    FIRST_DATA_ROW = 3
    REQUIRED_COLUMNS = ("A", "B", "D", "F", "G", "H")

    def __init__(self, workbook_path: Path) -> None:
        """Сохраняет путь к справочнику; чтение выполняется при первом запросе."""
        self.workbook_path = workbook_path
        self._items_by_id: dict[str, dict[str, Any]] | None = None
        self._items: list[dict[str, str]] = []
        self._cached_mtime: float | None = None

    def _read_items(self) -> None:
        """Читает лист «ГТК» и обновляет кэш при изменении исходного файла."""
        if not self.workbook_path.is_file():
            raise Section2DataError(
                f"Файл справочника раздела II не найден: {self.workbook_path.name}"
            )

        # Время изменения позволяет не перечитывать Excel при каждом запросе,
        # но автоматически подхватывать новую версию файла после его замены.
        current_mtime = self.workbook_path.stat().st_mtime
        if self._items_by_id is not None and self._cached_mtime == current_mtime:
            return

        try:
            # В исходной книге строка 2 содержит заголовки, а данные начинаются
            # со строки 3. Читаем только нужные колонки, сохраняя их порядок.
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
            raise Section2DataError(
                f"В файле раздела II отсутствует лист «{self.SHEET_NAME}»."
            ) from exc
        except Exception as exc:
            raise Section2DataError("Не удалось прочитать файл раздела II.") from exc

        # Индексы DataFrame соответствуют колонкам A:H исходного Excel.
        column_indexes = {letter: ord(letter) - ord("A") for letter in self.REQUIRED_COLUMNS}
        items_by_id: dict[str, dict[str, Any]] = {}
        items: list[dict[str, str]] = []

        for row_number, row in table.iterrows():
            position = self._clean_text(row.iloc[column_indexes["A"]])
            equipment_name = self._clean_text(row.iloc[column_indexes["B"]])

            # Пустые строки и строки без идентификатора/наименования не являются
            # доступными для выбора позициями справочника.
            if not position or not equipment_name:
                continue

            # Столбец A служит идентификатором записи, столбец B — её названием.
            # Вместе они дают устойчивый ключ и исключают совпадение названий.
            item_id = f"{position}||{equipment_name}"
            if item_id in items_by_id:
                raise Section2DataError(
                    f"В справочнике раздела II повторяется позиция {position}: "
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
                # Номер строки сохраняет связь с исходным Excel для диагностики.
                "source_row": int(row_number) + self.FIRST_DATA_ROW,
            }
            items_by_id[item_id] = item_data
            items.append({"id": item_id, "label": item_data["label"]})

        if not items:
            raise Section2DataError(
                f"На листе «{self.SHEET_NAME}» не найдены позиции для раздела II."
            )

        self._items_by_id = items_by_id
        self._items = items
        self._cached_mtime = current_mtime

    def get_items(self) -> list[dict[str, str]]:
        """Возвращает элементы списка выбора в исходном порядке справочника."""
        self._read_items()
        return list(self._items)

    def get_selected_items(self, selected_ids: list[str]) -> list[dict[str, Any]]:
        """Возвращает данные выбранных работ в порядке исходного Excel.

        Порядок кликов пользователя намеренно не используется: ведомость всегда
        формируется в том же порядке, в котором позиции перечислены в справочнике.
        """
        self._read_items()
        assert self._items_by_id is not None

        selected_id_set = set(selected_ids)
        if len(selected_id_set) != len(selected_ids):
            raise Section2DataError("В списке выбранных работ обнаружены дубликаты.")

        unknown_ids = selected_id_set.difference(self._items_by_id)
        if unknown_ids:
            raise Section2DataError(
                "Одна или несколько выбранных позиций отсутствуют в справочнике раздела II."
            )

        # Фильтрация по исходному списку гарантирует стабильную сортировку.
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
        """Преобразует пустые значения Pandas в None и даты в datetime."""
        if value is None or pd.isna(value):
            return None
        if isinstance(value, pd.Timestamp):
            return value.to_pydatetime()
        return value
