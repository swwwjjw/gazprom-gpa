"""Проверки чтения справочника и формирования раздела III на реальных файлах."""

from pathlib import Path
import tempfile
import unittest

from openpyxl import load_workbook

from app.services.excel_service import ExcelService
from app.services.reference_service import ReferenceService
from app.services.section_1_service import Section1Service
from app.services.section_2_service import Section2Service
from app.services.section_3_service import Section3Service


PROJECT_DIR = Path(__file__).resolve().parents[1]
DATA_DIR = PROJECT_DIR / "data"


class Section3GenerationTests(unittest.TestCase):
    """Проверяет лист ГТК, маппинг раздела III и совместную работу с разделом II."""

    def setUp(self) -> None:
        """Подготавливает сервисы и временную директорию для результатов."""
        self.section_1_service = Section1Service()
        self.section_2_service = Section2Service(DATA_DIR / "Раздел-2.xlsx")
        self.section_3_service = Section3Service(DATA_DIR / "Раздел-3.xlsx")
        self.reference_service = ReferenceService(DATA_DIR / "Тех-Места-ГПА.xlsx")
        self.template_path = DATA_DIR / "ПВД-УВД-ДВД-ГПА.xlsx"
        self.temp_directory = tempfile.TemporaryDirectory()
        self.excel_service = ExcelService(
            self.template_path,
            Path(self.temp_directory.name),
            self.reference_service,
            self.section_2_service,
            self.section_3_service,
            DATA_DIR,
            self.section_1_service,
        )

    def tearDown(self) -> None:
        """Удаляет временные файлы, созданные тестами."""
        self.temp_directory.cleanup()

    def _generate(
        self,
        section_3_ids: list[str] | None,
        section_2_ids: list[str] | None = None,
    ) -> Path:
        """Формирует ведомость на первом доступном ГПА справочника."""
        station = 'КС-00 "Ново-Уренгойская"'
        equipment = "ГПА-11"
        return self.excel_service.generate(
            "Текущий ремонт",
            station,
            equipment,
            section_2_ids or [],
            section_3_ids or [],
        )

    def _section_1_shift(self) -> int:
        """Возвращает сдвиг разделов после формирования раздела I для тестовой ГПА."""
        station = 'КС-00 "Ново-Уренгойская"'
        equipment = "ГПА-11"
        equipment_data = self.reference_service.find_equipment(station, equipment)
        workbook = load_workbook(DATA_DIR / "Раздел-1-ГТК-10.xlsx")
        try:
            worksheet = workbook["ГТК ТР"]
            return len(self.section_1_service.select_rows(worksheet, equipment_data)) - 1
        finally:
            workbook.close()

    def test_only_gtk_sheet_is_loaded(self) -> None:
        """Сервис возвращает 220 позиций именно листа ГТК."""
        items = self.section_3_service.get_items()
        self.assertEqual(len(items), 220)
        self.assertEqual(
            items[0]["label"],
            "3.1 — Базовый ремонт. Динамическая балансировка ротора массой свыше 3-х тонн на балансировочных станках",
        )
        selected = self.section_3_service.get_selected_items([items[0]["id"]])
        self.assertEqual(selected[0]["source_row"], 3)

    def test_identifier_with_trailing_zero_is_preserved(self) -> None:
        """Идентификатор 3.10 сохраняется без потери нуля во всём процессе."""
        items = self.section_3_service.get_items()
        item = next(item for item in items if item["label"].startswith("3.10 — "))

        self.assertTrue(item["id"].startswith("3.10||"))
        selected = self.section_3_service.get_selected_items([item["id"]])
        self.assertEqual(selected[0]["A"], "3.10")

        output_path = self._generate([item["id"]])
        workbook = load_workbook(output_path, data_only=False)
        try:
            self.assertEqual(workbook.active[f"A{42 + self._section_1_shift()}"].value, "3.10")
        finally:
            workbook.close()

    def test_multiple_items_are_written_in_source_order(self) -> None:
        """Несколько работ заполняют строки 42+, а раздел IV смещается вниз."""
        items = self.section_3_service.get_items()
        output_path = self._generate([items[2]["id"], items[0]["id"], items[1]["id"]])

        workbook = load_workbook(output_path, data_only=False)
        worksheet = workbook.active
        try:
            shift = self._section_1_shift()
            self.assertEqual(worksheet[f"A{42 + shift}"].value, "3.1")
            self.assertEqual(worksheet[f"A{43 + shift}"].value, "3.2")
            self.assertEqual(worksheet[f"A{44 + shift}"].value, "3.3")
            first_item = self.section_3_service.get_selected_items([items[0]["id"]])[0]
            self.assertEqual(worksheet[f"B{42 + shift}"].value, first_item["B"])
            self.assertEqual(worksheet[f"C{42 + shift}"].value, first_item["D"])
            self.assertEqual(worksheet[f"E{42 + shift}"].value, first_item["F"])
            self.assertEqual(worksheet[f"G{42 + shift}"].value, first_item["G"])
            self.assertEqual(worksheet[f"H{42 + shift}"].value, first_item["H"])
            self.assertEqual(
                worksheet[f"B{45 + shift}"].value,
                "Раздел IV. Дефектоскопия узлов и деталей ГПА",
            )
            self.assertIn(f"C{43 + shift}:D{43 + shift}", {str(value) for value in worksheet.merged_cells.ranges})
            self.assertIn(f"E{43 + shift}:F{43 + shift}", {str(value) for value in worksheet.merged_cells.ranges})
            self.assertIn(f"B{45 + shift}:H{45 + shift}", {str(value) for value in worksheet.merged_cells.ranges})
        finally:
            workbook.close()

    def test_section_three_accounts_for_section_two_row_shift(self) -> None:
        """Раздел III правильно заполняется после расширения раздела II."""
        section_2_items = self.section_2_service.get_items()
        section_3_items = self.section_3_service.get_items()
        output_path = self._generate(
            [section_3_items[0]["id"], section_3_items[1]["id"]],
            [section_2_items[0]["id"], section_2_items[1]["id"], section_2_items[2]["id"]],
        )

        workbook = load_workbook(output_path, data_only=False)
        worksheet = workbook.active
        try:
            # Три строки раздела II добавляют две строки к сдвигу после раздела I.
            shift = self._section_1_shift()
            self.assertEqual(worksheet[f"A{39 + shift}"].value, "2.2")
            self.assertEqual(worksheet[f"A{41 + shift}"].value, "2.5")
            self.assertEqual(worksheet[f"A{44 + shift}"].value, "3.1")
            self.assertEqual(worksheet[f"A{45 + shift}"].value, "3.2")
            self.assertEqual(
                worksheet[f"B{46 + shift}"].value,
                "Раздел IV. Дефектоскопия узлов и деталей ГПА",
            )
        finally:
            workbook.close()

    def test_empty_selection_keeps_section_three_empty(self) -> None:
        """Без выбора раздел III остаётся пустым и раздел IV не сдвигается."""
        output_path = self._generate([])
        workbook = load_workbook(output_path, data_only=False)
        worksheet = workbook.active
        try:
            shift = self._section_1_shift()
            self.assertIsNone(worksheet[f"A{42 + shift}"].value)
            self.assertIsNone(worksheet[f"B{42 + shift}"].value)
            self.assertEqual(
                worksheet[f"B{43 + shift}"].value,
                "Раздел IV. Дефектоскопия узлов и деталей ГПА",
            )
        finally:
            workbook.close()


if __name__ == "__main__":
    unittest.main()
