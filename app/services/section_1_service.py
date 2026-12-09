"""Правила отбора типовых ремонтных работ для раздела I."""

from __future__ import annotations

from typing import Any

from openpyxl.worksheet.worksheet import Worksheet


class Section1DataError(RuntimeError):
    """Возникает, если для раздела I не удалось определить подходящие строки."""


class Section1Service:
    """Выбирает строки раздела I по характеристикам конкретной ГПА."""

    # Вид работ в интерфейсе -> название листа в файле Раздел-1-типгпа.xlsx.
    WORK_TYPE_SHEETS = {
        "Капитальный ремонт": "ГТК КР",
        "Средний ремонт": "ГТК СР",
        "Текущий ремонт": "ГТК ТР",
        "Техническое обслуживание": "ГТК ТО",
    }

    # Номера строк с данными начинаются после заголовка таблицы и названия раздела.
    FIRST_DATA_ROW = 3

    def get_sheet_name(self, work_type: str) -> str:
        """Возвращает лист раздела I для выбранного вида работ."""
        sheet_name = self.WORK_TYPE_SHEETS.get(work_type)
        if sheet_name is None:
            raise Section1DataError(
                f"Для вида работ «{work_type}» в шаблоне раздела I нет отдельного листа."
            )
        return sheet_name

    def select_rows(
        self,
        worksheet: Worksheet,
        equipment_data: dict[str, Any],
    ) -> list[int]:
        """Возвращает номера строк, которые нужно перенести в итоговую ведомость.

        Для заполненных характеристик выбор выполняется по значению из техмест.
        Если характеристика отсутствует, выбирается белый вариант строки из
        шаблона раздела I. Цвет не участвует в сравнении заполненных значений.
        """
        last_data_row = self._find_last_data_row(worksheet)
        source_rows = list(range(self.FIRST_DATA_ROW, last_data_row + 1))
        selected_rows = set(source_rows)

        # Тип ЦБН определяет не только заголовок 1.4.2, но и весь блок его
        # дочерних строк. Поэтому оставляем один блок целиком.
        compressor_rows_to_remove = self._get_compressor_rows_to_remove(
            worksheet,
            source_rows,
            equipment_data.get("O"),
        )
        selected_rows.difference_update(compressor_rows_to_remove)

        # Для каждого кода с альтернативными исполнениями выбирается ровно одна
        # строка по значению соответствующей характеристики техместа.
        self._replace_code_rows(
            worksheet,
            selected_rows,
            "1.4.1.5",
            lambda row: self._select_camera_row(worksheet, row, equipment_data.get("X")),
        )
        self._replace_code_rows(
            worksheet,
            selected_rows,
            "1.4.3.3",
            lambda row: self._select_oil_cooler_row(worksheet, row, equipment_data.get("S")),
        )
        self._replace_regulation_rows(worksheet, selected_rows, equipment_data.get("W"))
        self._replace_code_rows(
            worksheet,
            selected_rows,
            "1.4.3.6",
            lambda row: self._select_air_intake_row(worksheet, row, equipment_data.get("Y")),
        )
        self._replace_code_rows(
            worksheet,
            selected_rows,
            "1.4.3.8",
            lambda row: self._select_regenerator_row(worksheet, row, equipment_data.get("Z")),
        )

        return sorted(selected_rows)

    @staticmethod
    def get_output_code(source_code: Any, equipment_name: Any) -> Any:
        """Исправляет коды системы регулирования и системы уплотнения.

        В исходных листах коды этих двух систем местами перепутаны. В итоговом
        документе регулирование всегда имеет код 1.4.3.4, а уплотнение — 1.4.3.5.
        """
        name = Section1Service._clean_text(equipment_name).casefold()
        if "система уплотнения нагнетателя" in name:
            return "1.4.3.5"
        if "система регулирования" in name:
            return "1.4.3.4"
        return source_code

    @staticmethod
    def _find_last_data_row(worksheet: Worksheet) -> int:
        """Находит последнюю строку с номером или наименованием оборудования."""
        for row_number in range(worksheet.max_row, Section1Service.FIRST_DATA_ROW - 1, -1):
            has_code = worksheet.cell(row_number, 1).value is not None
            has_name = worksheet.cell(row_number, 2).value is not None
            if has_code or has_name:
                return row_number
        raise Section1DataError("В шаблоне раздела I не найдены строки с работами.")

    @staticmethod
    def _clean_text(value: Any) -> str:
        """Приводит значение к строке для нечувствительного к регистру сравнения."""
        if value is None:
            return ""
        return " ".join(str(value).replace("ё", "е").replace("Ё", "Е").split()).casefold()

    @staticmethod
    def _is_empty(value: Any) -> bool:
        """Проверяет пустое значение с учётом NaN и строк из пробелов."""
        if value is None:
            return True
        try:
            # pandas.NA и numpy.nan не должны попадать в сравнение как текст.
            if value != value:
                return True
        except (TypeError, ValueError):
            pass
        return not str(value).strip()

    @staticmethod
    def _is_white_row(worksheet: Worksheet, row_number: int) -> bool:
        """Определяет белый вариант строки только для правила пустой ячейки.

        В загруженном шаблоне белый цвет задан индексированным цветом Excel.
        Для заполненных техмест цвет вообще не читается: там используется текст.
        """
        color = worksheet.cell(row_number, 1).fill.fgColor
        if color.type == "indexed":
            indexed_colors = worksheet.parent._colors
            if color.indexed is not None and color.indexed < len(indexed_colors):
                return str(indexed_colors[color.indexed]).lower() in {"ffffffff", "ffffff"}
        if color.type == "rgb" and color.rgb:
            return color.rgb[-6:].lower() == "ffffff"
        return False

    def _get_compressor_rows_to_remove(
        self,
        worksheet: Worksheet,
        source_rows: list[int],
        compressor_type: Any,
    ) -> set[int]:
        """Оставляет заголовок нужного ЦБН вместе со всеми его дочерними строками."""
        headers = [
            row_number
            for row_number in source_rows
            if self._clean_text(worksheet.cell(row_number, 1).value) == "1.4.2"
        ]
        if not headers:
            raise Section1DataError(
                "В шаблоне раздела I не найден блок газового компрессора 1.4.2."
            )

        if self._is_empty(compressor_type):
            matching_headers = [row for row in headers if self._is_white_row(worksheet, row)]
        else:
            normalized_type = self._clean_text(compressor_type)
            if "370" in normalized_type:
                matching_headers = [
                    row for row in headers
                    if "370" in self._clean_text(worksheet.cell(row, 2).value)
                ]
            elif "235" in normalized_type:
                matching_headers = [
                    row for row in headers
                    if "235" in self._clean_text(worksheet.cell(row, 2).value)
                ]
            else:
                raise Section1DataError(
                    f"Неизвестный тип ЦБН в техместе: «{compressor_type}»."
                )

        selected_header = self._require_one_row(
            matching_headers,
            "подходящий блок газового компрессора",
        )
        selected_index = headers.index(selected_header)
        if selected_index + 1 < len(headers):
            selected_end = headers[selected_index + 1]
        else:
            selected_end = self._find_next_major_block(
                worksheet,
                source_rows,
                selected_header,
            )

        selected_block = {
            row for row in source_rows
            if row >= selected_header and (selected_end is None or row < selected_end)
        }
        all_compressor_blocks = {
            row for row in source_rows
            if self._clean_text(worksheet.cell(row, 1).value) == "1.4.2"
            or self._clean_text(worksheet.cell(row, 1).value).startswith("1.4.2.")
        }
        return all_compressor_blocks - selected_block

    def _find_next_major_block(
        self,
        worksheet: Worksheet,
        source_rows: list[int],
        start_row: int,
    ) -> int | None:
        """Находит начало следующего раздела 1.4.3 после последнего блока ЦБН."""
        for row in source_rows:
            if row > start_row and self._clean_text(worksheet.cell(row, 1).value) == "1.4.3":
                return row
        return None

    def _replace_code_rows(
        self,
        worksheet: Worksheet,
        selected_rows: set[int],
        code: str,
        selector: Any,
    ) -> None:
        """Заменяет все строки указанного кода одной выбранной альтернативой."""
        candidates = [
            row for row in selected_rows
            if self._clean_text(worksheet.cell(row, 1).value) == code
        ]
        if not candidates:
            raise Section1DataError(f"В шаблоне раздела I не найден код {code}.")
        if len(candidates) == 1:
            return
        selected_row = selector(candidates)
        selected_rows.difference_update(candidates)
        selected_rows.add(selected_row)

    def _replace_regulation_rows(
        self,
        worksheet: Worksheet,
        selected_rows: set[int],
        regulation_type: Any,
    ) -> None:
        """Выбирает вариант системы регулирования, не затрагивая систему уплотнения."""
        candidates = [
            row for row in selected_rows
            if "система регулирования" in self._clean_text(worksheet.cell(row, 2).value)
        ]
        if not candidates:
            raise Section1DataError(
                "В шаблоне раздела I не найдены варианты системы регулирования."
            )
        if len(candidates) == 1:
            return

        if self._is_empty(regulation_type):
            matching = [row for row in candidates if self._is_white_row(worksheet, row)]
        elif self._clean_text(regulation_type) == "пневмогидро":
            matching = [
                row for row in candidates
                if "пневматическая система регулирования гтк-10м"
                in self._clean_text(worksheet.cell(row, 2).value)
            ]
        else:
            # «Пневмо», «Электромех.» и остальные непустые значения относятся
            # к варианту «Пневмогидравлическая система регулирования».
            matching = [
                row for row in candidates
                if "пневмогидравлическая система регулирования"
                in self._clean_text(worksheet.cell(row, 2).value)
            ]

        selected_row = self._require_one_row(matching, "вариант системы регулирования")
        selected_rows.difference_update(candidates)
        selected_rows.add(selected_row)

    def _select_camera_row(self, worksheet: Worksheet, candidates: list[int], value: Any) -> int:
        """Выбирает обычную камеру сгорания или исполнение с ПСТ."""
        if self._is_empty(value):
            matching = [row for row in candidates if self._is_white_row(worksheet, row)]
        elif "пст" in self._clean_text(value):
            matching = [
                row for row in candidates
                if "пст" in self._clean_text(worksheet.cell(row, 2).value)
            ]
        else:
            matching = [
                row for row in candidates
                if "пст" not in self._clean_text(worksheet.cell(row, 2).value)
            ]
        return self._require_one_row(matching, "вариант камеры сгорания")

    def _select_oil_cooler_row(self, worksheet: Worksheet, candidates: list[int], value: Any) -> int:
        """Пустое S означает трубчатый АВО, заполненное — пластинчатый."""
        if self._is_empty(value):
            matching = [
                row for row in candidates
                if "трубчатого типа" in self._clean_text(worksheet.cell(row, 2).value)
            ]
        else:
            matching = [
                row for row in candidates
                if "пластинчатого типа" in self._clean_text(worksheet.cell(row, 2).value)
            ]
        return self._prefer_non_medium_repair_row(worksheet, matching, "вариант АВО масла")

    def _select_air_intake_row(self, worksheet: Worksheet, candidates: list[int], value: Any) -> int:
        """Выбирает базовую или циклонную систему воздухозабора."""
        if self._is_empty(value):
            matching = [row for row in candidates if self._is_white_row(worksheet, row)]
        elif "циклон" in self._clean_text(value):
            matching = [row for row in candidates if "циклон" in self._clean_text(worksheet.cell(row, 2).value)]
        elif "базов" in self._clean_text(value):
            matching = [row for row in candidates if "базовая" in self._clean_text(worksheet.cell(row, 2).value)]
        else:
            raise Section1DataError(
                f"Неизвестный тип воздухозаборной системы в техместе: «{value}»."
            )
        return self._require_one_row(matching, "вариант системы воздухозабора")

    def _select_regenerator_row(self, worksheet: Worksheet, candidates: list[int], value: Any) -> int:
        """Выбирает тип регенератора; для пустого Z используется белая строка."""
        if self._is_empty(value):
            matching = [row for row in candidates if self._is_white_row(worksheet, row)]
        elif "труб" in self._clean_text(value):
            matching = [row for row in candidates if "трубчатый" in self._clean_text(worksheet.cell(row, 2).value)]
        elif "пласт" in self._clean_text(value):
            matching = [row for row in candidates if "пластинчатый" in self._clean_text(worksheet.cell(row, 2).value)]
        else:
            raise Section1DataError(
                f"Неизвестный тип регенератора в техместе: «{value}»."
            )
        return self._prefer_non_medium_repair_row(worksheet, matching, "вариант регенератора")

    def _prefer_non_medium_repair_row(
        self,
        worksheet: Worksheet,
        candidates: list[int],
        description: str,
    ) -> int:
        """Убирает дублирующий вариант, предназначенный отдельно для среднего ремонта."""
        if len(candidates) > 1:
            # В листе ТР может быть отдельная строка с пометкой «при среднем
            # ремонте». Для текущего ремонта оставляем обычную строку.
            without_medium_repair = [
                row for row in candidates
                if "при среднем ремонте" not in self._clean_text(worksheet.cell(row, 8).value)
            ]
            if without_medium_repair:
                candidates = without_medium_repair

        if len(candidates) > 1:
            # В листах КР/СР отдельная копия может иметь служебную пометку
            # «для выборок» в колонке I. В итоговую ведомость она не переносится.
            without_sample_marker = [
                row for row in candidates
                if "для выборок" not in self._clean_text(worksheet.cell(row, 9).value)
            ]
            if without_sample_marker:
                candidates = without_sample_marker

        return self._require_one_row(candidates, description)

    @staticmethod
    def _require_one_row(rows: list[int], description: str) -> int:
        """Требует ровно один результат, чтобы не выбирать вариант наугад."""
        if len(rows) != 1:
            raise Section1DataError(
                f"Не удалось однозначно определить {description} в шаблоне раздела I."
            )
        return rows[0]
