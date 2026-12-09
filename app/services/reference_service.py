"""Чтение справочника технических мест и поиск газоперекачивающих агрегатов."""

from __future__ import annotations

from pathlib import Path
from typing import Any

import pandas as pd


class ReferenceDataError(RuntimeError):
    """Возникает при ошибках чтения или поиска данных в справочнике ГПА."""


class ReferenceService:
    """Предоставляет списки КС/ГПА и данные конкретного агрегата."""

    # Позиции колонок в исходном справочнике: E — КС, G — наименование ГПА.
    KS_COLUMN_INDEX = 4
    GPA_COLUMN_INDEX = 6
    EXPECTED_COLUMN_COUNT = 37

    def __init__(self, workbook_path: Path) -> None:
        """Сохраняет путь к Excel-файлу; таблица загружается по требованию."""
        self.workbook_path = workbook_path
        self._cached_table: pd.DataFrame | None = None
        self._cached_mtime: float | None = None

    def _read_table(self) -> pd.DataFrame:
        """Читает справочник и повторно использует кэш, пока файл не менялся."""
        if not self.workbook_path.is_file():
            raise ReferenceDataError(
                f"Файл справочника не найден: {self.workbook_path.name}"
            )

        current_mtime = self.workbook_path.stat().st_mtime
        if self._cached_table is not None and self._cached_mtime == current_mtime:
            return self._cached_table

        try:
            # Заголовки находятся во второй строке исходной книги.
            table = pd.read_excel(
                self.workbook_path,
                sheet_name=0,
                header=1,
                usecols="A:AK",
                engine="openpyxl",
            )
        except Exception as exc:
            raise ReferenceDataError("Не удалось прочитать файл техмест.") from exc

        # Дополняем таблицу пустыми колонками, если в источнике отсутствуют
        # крайние столбцы. Это сохраняет стабильную адресацию A:AK ниже по коду.
        while len(table.columns) < self.EXPECTED_COLUMN_COUNT:
            next_index = len(table.columns)
            table[f"__empty_{next_index}"] = None

        self._cached_table = table
        self._cached_mtime = current_mtime
        return table

    @staticmethod
    def _clean_text(value: Any) -> str:
        """Нормализует текстовое значение для фильтрации и сравнения."""
        if value is None or pd.isna(value):
            return ""
        return str(value).strip()

    def get_stations(self) -> list[str]:
        """Возвращает уникальные непустые названия КС в алфавитном порядке."""
        table = self._read_table()
        values = table.iloc[:, self.KS_COLUMN_INDEX].map(self._clean_text)
        return sorted({value for value in values if value}, key=str.casefold)

    def get_equipment(self, station: str) -> list[str]:
        """Возвращает уникальные ГПА, относящиеся к указанной КС."""
        table = self._read_table()
        station_values = table.iloc[:, self.KS_COLUMN_INDEX].map(self._clean_text)
        equipment_values = table.iloc[:, self.GPA_COLUMN_INDEX].map(self._clean_text)
        selected = equipment_values[station_values == station]
        return sorted({value for value in selected if value}, key=str.casefold)

    def find_equipment(self, station: str, equipment: str) -> dict[str, Any]:
        """Находит ровно одну строку справочника и возвращает значения A:AK."""
        table = self._read_table()
        station_values = table.iloc[:, self.KS_COLUMN_INDEX].map(self._clean_text)
        equipment_values = table.iloc[:, self.GPA_COLUMN_INDEX].map(self._clean_text)
        matches = table[(station_values == station) & (equipment_values == equipment)]

        if matches.empty:
            raise ReferenceDataError("Выбранный ГПА не найден для указанной КС.")
        if len(matches) > 1:
            raise ReferenceDataError(
                "В справочнике найдено несколько строк для выбранного ГПА. "
                "Требуется уточнить запись."
            )

        row = matches.iloc[0]
        return {
            column_letter: self._normalize_value(row.iloc[column_index])
            for column_letter, column_index in self._excel_column_indexes().items()
        }

    @staticmethod
    def _excel_column_indexes() -> dict[str, int]:
        """Возвращает соответствие букв колонок Excel их индексам с нуля."""
        return {
            "A": 0, "B": 1, "C": 2, "D": 3, "E": 4, "F": 5, "G": 6,
            "H": 7, "I": 8, "J": 9, "K": 10, "L": 11, "M": 12,
            "N": 13, "O": 14, "P": 15, "Q": 16, "R": 17, "S": 18,
            "T": 19, "U": 20, "V": 21, "W": 22, "X": 23, "Y": 24,
            "Z": 25, "AA": 26, "AB": 27, "AC": 28, "AD": 29,
            "AE": 30, "AF": 31, "AG": 32, "AH": 33, "AI": 34, "AJ": 35, "AK": 36,
        }

    @staticmethod
    def _normalize_value(value: Any) -> Any:
        """Преобразует NaN в None и pandas.Timestamp в стандартный datetime."""
        if value is None or pd.isna(value):
            return None
        if isinstance(value, pd.Timestamp):
            return value.to_pydatetime()
        return value
