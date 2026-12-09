"""Формирование итогового файла ведомости ГПА на основе Excel-шаблона.

Здесь сосредоточена логика заполнения шапки и разделов I–III.
Исходный шаблон никогда не перезаписывается: каждый результат сохраняется
в отдельный файл каталога output/.
"""

from __future__ import annotations

from copy import copy
from datetime import datetime
import math
from pathlib import Path
import re
from typing import Any

from openpyxl import load_workbook
from openpyxl.cell.cell import MergedCell
from openpyxl.utils.cell import range_boundaries

from .reference_service import ReferenceDataError, ReferenceService
from .section_1_service import Section1DataError, Section1Service
from .section_2_service import Section2DataError, Section2Service
from .section_3_service import Section3DataError, Section3Service


# Название вида работ в интерфейсе -> сокращение, которое записывается в шаблон.
WORK_TYPES = {
    "Капитальный ремонт": "КР",
    "Средний ремонт": "СР",
    "Техническое обслуживание": "ТО",
    "Текущий ремонт": "ТР",
}

# Адрес ячейки в шаблоне -> буква столбца в справочнике технических мест.
# Соответствие сохранено таким, каким оно реализовано в переданной текущей версии.
HEADER_CELL_MAP = {
    "D18": "B",
    "D19": "A",
    "D20": "L",
    "D21": "J",
    "D22": "AA",
    "C23": "M",
    "C24": "O",
    "E23": "AB",
    "E24": "AC",
    "D25": "C",
    "D26": "B",
    "D27": "AD",
    "D29": "AE",
    "F29": "AF",
    "C30": "AI",
    "C31": "AH",
}

# В разделе II итогового шаблона данные располагаются в колонках A, B, C, E, G, H.
# Колонки C:D и E:F объединены; записывать значение нужно в левую ячейку диапазона.
SECTION_2_TARGET_MAP = {
    "A": "A",  # Номер позиции.
    "B": "B",  # Наименование оборудования.
    "C": "D",  # Техническое состояние оборудования.
    "E": "F",  # Единица измерения.
    "G": "G",  # Количество.
    "H": "H",  # Примечание.
}

SECTION_1_FIRST_DATA_ROW = 36
SECTION_1_NEXT_SECTION_ROW = 37

SECTION_2_FIRST_ROW = 39
SECTION_2_NEXT_SECTION_ROW = 40

# В разделе III шаблона одна строка данных (42), за которой начинается раздел IV.
# При расширении раздела II эти строки смещаются на количество добавленных строк.
SECTION_3_FIRST_ROW = 42
SECTION_3_NEXT_SECTION_ROW = 43


class ExcelGenerationError(RuntimeError):
    """Возникает, когда итоговый файл не может быть сформирован."""


class ExcelService:
    """Заполняет шаблон данными выбранного ГПА и разделами I–III."""

    def __init__(
        self,
        template_path: Path,
        output_dir: Path,
        reference_service: ReferenceService,
        section_2_service: Section2Service,
        section_3_service: Section3Service,
        section_1_templates_dir: Path | None = None,
        section_1_service: Section1Service | None = None,
    ) -> None:
        """Сохраняет справочники и пути, необходимые для генерации ведомости."""
        self.template_path = template_path
        self.output_dir = output_dir
        self.reference_service = reference_service
        self.section_2_service = section_2_service
        self.section_3_service = section_3_service
        # Шаблоны раздела I хранятся рядом с остальными Excel-источниками.
        self.section_1_templates_dir = section_1_templates_dir or template_path.parent
        self.section_1_service = section_1_service or Section1Service()

    def generate(
        self,
        work_type: str,
        station: str,
        equipment: str,
        section_2_item_ids: list[str] | None = None,
        section_3_item_ids: list[str] | None = None,
    ) -> Path:
        """Создаёт ведомость с выбранными работами и возвращает путь к файлу."""
        if work_type not in WORK_TYPES:
            raise ExcelGenerationError("Неизвестный вид работ.")
        if not station or not equipment:
            raise ExcelGenerationError("Необходимо выбрать КС и ГПА.")
        if not self.template_path.is_file():
            raise ExcelGenerationError(f"Файл-шаблон не найден: {self.template_path.name}")

        # Сначала проверяем выбранный ГПА и идентификаторы дополнительных работ.
        # Это позволяет завершить запрос до открытия/изменения книги при ошибке.
        source_data = self.reference_service.find_equipment(station, equipment)
        try:
            selected_section_2_items = self.section_2_service.get_selected_items(
                section_2_item_ids or []
            )
            selected_section_3_items = self.section_3_service.get_selected_items(
                section_3_item_ids or []
            )
        except (Section2DataError, Section3DataError) as exc:
            raise ExcelGenerationError(str(exc)) from exc

        workbook = None
        try:
            workbook = load_workbook(self.template_path)
            worksheet = workbook[workbook.sheetnames[0]]

            # Заполняем шапку данными выбранной строки справочника техмест.
            worksheet["D32"] = WORK_TYPES[work_type]
            for target_cell, source_column in HEADER_CELL_MAP.items():
                worksheet[target_cell] = source_data.get(source_column)

            # Порядковый номер ремонта рассчитывается по наработке с начала
            # эксплуатации; правило округления зависит от выбранного вида работ.
            operating_hours = worksheet["C31"].value
            if operating_hours is not None:
                # В обновлённом файле техмест значения могут приходить строкой.
                # Преобразуем только числовое значение, не пытаясь делить текст.
                try:
                    operating_hours = float(str(operating_hours).replace(",", ".").strip())
                except ValueError as exc:
                    raise ExcelGenerationError(
                        "В техместе не удалось прочитать числовую наработку ГПА с начала эксплуатации."
                    ) from exc
                repair_number = operating_hours / 24000
                worksheet["D33"] = (
                    math.ceil(repair_number)
                    if work_type == "Капитальный ремонт"
                    else math.floor(repair_number)
                )

            # Сначала формируем раздел I по групповому типу и характеристикам ГПА.
            # Все последующие разделы сдвигаются на число вставленных строк.
            section_1_added_rows = self._fill_section_1(
                worksheet,
                work_type,
                source_data,
            )

            # Раздел II располагается после раздела I. Если выбранных работ больше
            # одной, он дополнительно расширяется и сдвигает раздел III.
            self._fill_section_2(
                worksheet,
                selected_section_2_items,
                row_shift=section_1_added_rows,
            )

            # Раздел III учитывает сдвиг от раздела I и добавленные строки раздела II.
            section_2_added_rows = max(0, len(selected_section_2_items) - 1)
            self._fill_section_3(
                worksheet,
                selected_section_3_items,
                row_shift=section_1_added_rows + section_2_added_rows,
            )

            self.output_dir.mkdir(parents=True, exist_ok=True)
            filename = self._build_filename(station, equipment, WORK_TYPES[work_type])
            output_path = self.output_dir / filename
            workbook.save(output_path)
            return output_path
        except (ReferenceDataError, Section1DataError, ExcelGenerationError):
            raise
        except Exception as exc:
            raise ExcelGenerationError(
                "Не удалось сформировать итоговый Excel-файл. Проверьте шаблон и исходные данные."
            ) from exc
        finally:
            # Закрываем книгу и при успешном сохранении, и при возникновении ошибки.
            if workbook is not None:
                workbook.close()

    def _fill_section_1(
        self,
        worksheet: Any,
        work_type: str,
        equipment_data: dict[str, Any],
    ) -> int:
        """Копирует подходящие строки раздела I в итоговую книгу.

        Возвращает количество вставленных строк сверх одной строки, уже
        предусмотренной итоговым шаблоном. Это значение используется для
        пересчёта координат разделов II–V.
        """
        group_type = str(equipment_data.get("K") or "").strip()
        if not group_type:
            raise Section1DataError(
                "В техместе выбранной ГПА не заполнен столбец «Групповой тип ГПА»."
            )

        # Имя файла формируется по групповому типу ГПА. Проверка допустимых
        # символов не позволяет значению из справочника выйти за каталог data/.
        if not re.fullmatch(r"[A-Za-zА-Яа-яЁё0-9._ -]+", group_type):
            raise Section1DataError(
                f"Недопустимое значение группового типа ГПА: «{group_type}»."
            )
        source_path = self.section_1_templates_dir / f"Раздел-1-{group_type}.xlsx"
        if not source_path.is_file():
            raise Section1DataError(
                f"Не найден шаблон раздела I для группового типа ГПА «{group_type}»: "
                f"{source_path.name}."
            )

        source_workbook = None
        try:
            source_workbook = load_workbook(source_path)
            sheet_name = self.section_1_service.get_sheet_name(work_type)
            if sheet_name not in source_workbook.sheetnames:
                raise Section1DataError(
                    f"В файле {source_path.name} отсутствует лист «{sheet_name}»."
                )
            source_worksheet = source_workbook[sheet_name]
            selected_source_rows = self.section_1_service.select_rows(
                source_worksheet,
                equipment_data,
            )

            # В итоговом шаблоне под заголовком раздела I уже есть одна строка
            # (36). Используем её для первой работы, а остальные добавляем перед
            # заголовком раздела II, не перезаписывая исходные разделы.
            additional_rows = max(0, len(selected_source_rows) - 1)
            if additional_rows:
                self._insert_rows_preserving_merges(
                    worksheet,
                    SECTION_1_NEXT_SECTION_ROW,
                    additional_rows,
                )

            # Снимаем стандартные объединения пустой строки 36. Далее объединения
            # каждой строки будут восстановлены по исходному шаблону раздела I.
            for merged_range in list(worksheet.merged_cells.ranges):
                min_col, min_row, max_col, max_row = range_boundaries(str(merged_range))
                if min_row == max_row == SECTION_1_FIRST_DATA_ROW:
                    worksheet.unmerge_cells(str(merged_range))

            for offset, source_row in enumerate(selected_source_rows):
                target_row = SECTION_1_FIRST_DATA_ROW + offset
                self._copy_section_1_row(
                    source_worksheet,
                    source_row,
                    worksheet,
                    target_row,
                )

                # Исправляем нумерацию систем регулирования и уплотнения только
                # в итоговом файле; исходный справочник остаётся неизменным.
                source_code = source_worksheet.cell(source_row, 1).value
                equipment_name = source_worksheet.cell(source_row, 2).value
                worksheet.cell(target_row, 1).value = self.section_1_service.get_output_code(
                    source_code,
                    equipment_name,
                )

            return additional_rows
        finally:
            if source_workbook is not None:
                source_workbook.close()

    @staticmethod
    def _copy_section_1_row(
        source_worksheet: Any,
        source_row: int,
        target_worksheet: Any,
        target_row: int,
    ) -> None:
        """Копирует значения, оформление, высоту и объединения строки раздела I."""
        # Сначала переносим значения в обычные ячейки. Объединения создаются
        # после копирования значений, чтобы не пытаться записывать в MergedCell.
        for column_number in range(1, 9):
            source_cell = source_worksheet.cell(source_row, column_number)
            target_cell = target_worksheet.cell(target_row, column_number)
            if not isinstance(source_cell, MergedCell) and source_cell.value is not None:
                target_cell.value = source_cell.value

        # В разделе I используются только колонки A:H. Колонка I и далее в
        # исходном файле содержат внутренние пометки для отбора, а не данные ведомости.
        for merged_range in list(source_worksheet.merged_cells.ranges):
            min_col, min_row, max_col, max_row = range_boundaries(str(merged_range))
            if min_row == max_row == source_row and max_col <= 8:
                target_worksheet.merge_cells(
                    start_row=target_row,
                    start_column=min_col,
                    end_row=target_row,
                    end_column=max_col,
                )

        # После создания объединений копируем стили, включая границы крайних
        # ячеек объединённых диапазонов. Значения из служебных колонок не копируются.
        for column_number in range(1, 9):
            source_cell = source_worksheet.cell(source_row, column_number)
            target_cell = target_worksheet.cell(target_row, column_number)
            if source_cell.has_style:
                target_cell._style = copy(source_cell._style)
            if source_cell.number_format:
                target_cell.number_format = source_cell.number_format
            if source_cell.alignment:
                target_cell.alignment = copy(source_cell.alignment)
            if source_cell.protection:
                target_cell.protection = copy(source_cell.protection)

        source_dimension = source_worksheet.row_dimensions[source_row]
        target_dimension = target_worksheet.row_dimensions[target_row]
        target_dimension.height = source_dimension.height
        target_dimension.hidden = source_dimension.hidden
        target_dimension.outlineLevel = source_dimension.outlineLevel

    def _fill_section_2(
        self,
        worksheet: Any,
        selected_items: list[dict[str, Any]],
        row_shift: int = 0,
    ) -> None:
        """Заполняет строки раздела II с учётом размера раздела I."""
        first_row = SECTION_2_FIRST_ROW + row_shift
        next_section_row = SECTION_2_NEXT_SECTION_ROW + row_shift
        if not selected_items:
            # В шаблоне уже предусмотрена одна пустая строка раздела II.
            # При отсутствии выбора оставляем её пустой и не меняем структуру.
            for column in SECTION_2_TARGET_MAP:
                worksheet[f"{column}{first_row}"] = None
            return

        # В шаблоне есть одна подготовленная строка данных. Для остальных работ
        # добавляем строки непосредственно перед заголовком раздела III.
        additional_rows = len(selected_items) - 1
        if additional_rows:
            self._insert_rows_preserving_merges(
                worksheet,
                next_section_row,
                additional_rows,
            )
            for row_number in range(first_row + 1, first_row + len(selected_items)):
                self._copy_row_style(worksheet, first_row, row_number)
                # В каждой строке раздела II должны сохраняться объединения колонок.
                worksheet.merge_cells(f"C{row_number}:D{row_number}")
                worksheet.merge_cells(f"E{row_number}:F{row_number}")

        # Значения переносятся строго по исходному порядку листа «ГТК»,
        # который возвращает Section2Service, независимо от порядка кликов.
        for offset, item in enumerate(selected_items):
            target_row = first_row + offset
            for target_column, source_column in SECTION_2_TARGET_MAP.items():
                worksheet[f"{target_column}{target_row}"] = item.get(source_column)

            # Высота строки зависит от длины текста наименования и состояния.
            # Минимум сохраняет исходный вид шаблона, длинные значения получают
            # дополнительное пространство, чтобы текст не обрезался.
            self._adjust_row_height(worksheet, target_row, item)

    def _fill_section_3(
        self,
        worksheet: Any,
        selected_items: list[dict[str, Any]],
        row_shift: int = 0,
    ) -> None:
        """Заполняет раздел III выбранными работами с учётом сдвига раздела II.

        В исходном шаблоне для раздела III предусмотрена одна строка данных.
        Дополнительные строки вставляются перед заголовком раздела IV. Параметр
        row_shift учитывает вставки как в разделе I, так и в разделе II.
        """
        first_row = SECTION_3_FIRST_ROW + row_shift
        next_section_row = SECTION_3_NEXT_SECTION_ROW + row_shift

        if not selected_items:
            # Если пользователь ничего не выбрал, сохраняем штатную пустую строку.
            for column in SECTION_2_TARGET_MAP:
                worksheet[f"{column}{first_row}"] = None
            return

        # Дополнительные строки нужны только сверх одной, уже предусмотренной
        # шаблоном. Вставка выполняется перед разделом IV, не затрагивая раздел II.
        additional_rows = len(selected_items) - 1
        if additional_rows:
            self._insert_rows_preserving_merges(
                worksheet,
                next_section_row,
                additional_rows,
            )
            for row_number in range(first_row + 1, first_row + len(selected_items)):
                self._copy_row_style(worksheet, first_row, row_number)
                # Структура строки раздела III совпадает с разделом II:
                # техническое состояние занимает C:D, единица измерения — E:F.
                worksheet.merge_cells(f"C{row_number}:D{row_number}")
                worksheet.merge_cells(f"E{row_number}:F{row_number}")

        # Данные переносим в порядке листа «ГТК», который возвращает сервис,
        # независимо от последовательности выбора пользователем.
        for offset, item in enumerate(selected_items):
            target_row = first_row + offset
            for target_column, source_column in SECTION_2_TARGET_MAP.items():
                worksheet[f"{target_column}{target_row}"] = item.get(source_column)
            self._adjust_row_height(worksheet, target_row, item)

    @staticmethod
    def _copy_row_style(worksheet: Any, source_row: int, target_row: int) -> None:
        """Копирует оформление ячеек и высоту строки с образца раздела II."""
        for column_number in range(1, worksheet.max_column + 1):
            source_cell = worksheet.cell(source_row, column_number)
            target_cell = worksheet.cell(target_row, column_number)

            if isinstance(source_cell, MergedCell) or isinstance(target_cell, MergedCell):
                continue

            # Копируются все основные атрибуты оформления, но не значения:
            # содержимое новой строки будет записано отдельно по маппингу.
            if source_cell.has_style:
                target_cell._style = copy(source_cell._style)
            if source_cell.number_format:
                target_cell.number_format = source_cell.number_format
            if source_cell.alignment:
                target_cell.alignment = copy(source_cell.alignment)
            if source_cell.protection:
                target_cell.protection = copy(source_cell.protection)

        source_dimension = worksheet.row_dimensions[source_row]
        target_dimension = worksheet.row_dimensions[target_row]
        target_dimension.height = source_dimension.height
        target_dimension.hidden = source_dimension.hidden
        target_dimension.outlineLevel = source_dimension.outlineLevel

    @staticmethod
    def _insert_rows_preserving_merges(worksheet: Any, insert_at: int, amount: int) -> None:
        """Вставляет строки и вручную переносит объединения, расположенные ниже.

        OpenPyXL не обновляет координаты объединённых диапазонов автоматически
        при insert_rows(). Поэтому перед вставкой сохраняем объединения ниже точки
        вставки, снимаем их, вставляем строки и создаём диапазоны на новых адресах.
        """
        if amount <= 0:
            return

        merges_to_shift: list[tuple[int, int, int, int]] = []
        for merged_range in list(worksheet.merged_cells.ranges):
            min_col, min_row, max_col, max_row = range_boundaries(str(merged_range))
            if min_row >= insert_at:
                merges_to_shift.append((min_col, min_row, max_col, max_row))
                worksheet.unmerge_cells(str(merged_range))

        # OpenPyXL не сдвигает высоты строк автоматически. Сохраняем явно
        # заданные параметры строк ниже точки вставки, чтобы высота разделов,
        # примечаний и подписей осталась привязана к исходным строкам.
        row_dimensions_to_shift = {
            row_number: copy(dimension)
            for row_number, dimension in worksheet.row_dimensions.items()
            if row_number >= insert_at
        }
        for row_number in row_dimensions_to_shift:
            del worksheet.row_dimensions[row_number]

        worksheet.insert_rows(insert_at, amount)

        # Возвращаем параметры строк на новые номера после вставки.
        for old_row_number, dimension in row_dimensions_to_shift.items():
            new_row_number = old_row_number + amount
            dimension.index = new_row_number
            worksheet.row_dimensions[new_row_number] = dimension

        # Восстанавливаем диапазоны ниже вставленных строк с увеличенными номерами.
        for min_col, min_row, max_col, max_row in merges_to_shift:
            worksheet.merge_cells(
                start_row=min_row + amount,
                start_column=min_col,
                end_row=max_row + amount,
                end_column=max_col,
            )

    @staticmethod
    def _adjust_row_height(worksheet: Any, row_number: int, item: dict[str, Any]) -> None:
        """Увеличивает высоту строки для длинных наименований и описаний."""
        name = str(item.get("B") or "")
        condition = str(item.get("D") or "")
        # Оценка по числу символов приблизительная, но достаточна для типового
        # текстового оформления ведомости и не требует сторонних библиотек.
        estimated_lines = max(
            1,
            math.ceil(len(name) / 42),
            math.ceil(len(condition) / 34),
        )
        worksheet.row_dimensions[row_number].height = max(19.5, estimated_lines * 15)

    @staticmethod
    def _build_filename(station: str, equipment: str, work_type_code: str) -> str:
        """Формирует безопасное уникальное имя выходного файла."""
        safe_name = re.sub(
            r"[^\w\- ]+",
            "",
            f"{station} {equipment}",
            flags=re.UNICODE,
        )
        safe_name = re.sub(r"\s+", "_", safe_name).strip("_")
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S_%f")
        return f"ВД_{work_type_code}_{safe_name}_{timestamp}.xlsx"
