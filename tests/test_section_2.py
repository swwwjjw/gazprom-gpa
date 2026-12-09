"""Интеграционные проверки формирования раздела II на реальных Excel-источниках."""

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


class Section2GenerationTests(unittest.TestCase):
    """Проверяет чтение справочника и заполнение строк раздела II."""

    def setUp(self) -> None:
        """Создаёт сервисы, использующие копии реальных исходных файлов."""
        self.section_1_service = Section1Service()
        self.section_2_service = Section2Service(DATA_DIR / "Раздел-2.xlsx")
        self.section_3_service = Section3Service(DATA_DIR / "Раздел-3.xlsx")
        self.reference_service = ReferenceService(DATA_DIR / "Тех-Места-ГПА.xlsx")
        self.template_path = DATA_DIR / "ПВД-УВД-ДВД-ГПА.xlsx"
        self.temp_directory = tempfile.TemporaryDirectory()
        self.output_dir = Path(self.temp_directory.name)
        self.excel_service = ExcelService(
            self.template_path,
            self.output_dir,
            self.reference_service,
            self.section_2_service,
            self.section_3_service,
            DATA_DIR,
            self.section_1_service,
        )

    def tearDown(self) -> None:
        """Удаляет временные результаты тестов."""
        self.temp_directory.cleanup()

    def _generate(self, selected_ids: list[str] | None) -> Path:
        """Формирует тестовую ведомость на ГТК-10 с известными характеристиками."""
        station = 'КС-00 "Ново-Уренгойская"'
        equipment = "ГПА-11"
        return self.excel_service.generate(
            "Текущий ремонт",
            station,
            equipment,
            selected_ids or [],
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

    def test_source_items_are_loaded_from_sheet(self) -> None:
        """Справочник возвращает позиции с идентификатором A+B и подписью."""
        items = self.section_2_service.get_items()
        self.assertEqual(len(items), 77)
        self.assertIn("2.2 — Замена направляющих лопаток осевого компрессора", items[0]["label"])
        self.assertIn("2.2||Замена направляющих лопаток осевого компрессора", items[0]["id"])

    def test_identifier_with_trailing_zero_is_preserved(self) -> None:
        """Идентификатор 2.10 остаётся строкой при чтении и записи в ведомость."""
        items = self.section_2_service.get_items()
        item = next(item for item in items if item["label"].startswith("2.10 — "))

        self.assertTrue(item["id"].startswith("2.10||"))
        selected = self.section_2_service.get_selected_items([item["id"]])
        self.assertEqual(selected[0]["A"], "2.10")

        output_path = self._generate([item["id"]])
        workbook = load_workbook(output_path, data_only=False)
        try:
            self.assertEqual(workbook.active[f"A{39 + self._section_1_shift()}"].value, "2.10")
        finally:
            workbook.close()

    def test_multiple_selected_items_are_written_in_source_order(self) -> None:
        """Выбранные позиции заполняют строки 39+, а раздел III смещается."""
        items = self.section_2_service.get_items()
        # Передаём идентификаторы в обратном порядке: в ведомости должен
        # сохраниться порядок исходного справочника, а не порядок выбора.
        selected_ids = [items[2]["id"], items[0]["id"], items[1]["id"]]
        output_path = self._generate(selected_ids)

        workbook = load_workbook(output_path, data_only=False)
        worksheet = workbook.active
        try:
            shift = self._section_1_shift()
            self.assertEqual(worksheet[f"A{39 + shift}"].value, "2.2")
            self.assertEqual(worksheet[f"A{40 + shift}"].value, "2.3")
            self.assertEqual(worksheet[f"A{41 + shift}"].value, "2.5")
            self.assertEqual(
                worksheet[f"B{39 + shift}"].value,
                "Замена направляющих лопаток осевого компрессора",
            )
            # Проверяем перенос всех остальных полей по согласованному маппингу:
            # D -> C (состояние), F -> E (единица), G -> G (количество), H -> H.
            source_item = self.section_2_service.get_selected_items([items[0]["id"]])[0]
            self.assertEqual(worksheet[f"C{39 + shift}"].value, source_item["D"])
            self.assertEqual(worksheet[f"E{39 + shift}"].value, source_item["F"])
            self.assertEqual(worksheet[f"G{39 + shift}"].value, source_item["G"])
            self.assertEqual(worksheet[f"H{39 + shift}"].value, source_item["H"])
            self.assertEqual(
                worksheet[f"B{42 + shift}"].value,
                "Раздел III. Специальные ремонтные работы. Раздел 12",
            )
            self.assertIn(f"C{40 + shift}:D{40 + shift}", {str(value) for value in worksheet.merged_cells.ranges})
            self.assertIn(f"E{40 + shift}:F{40 + shift}", {str(value) for value in worksheet.merged_cells.ranges})
            self.assertIn(f"B{42 + shift}:H{42 + shift}", {str(value) for value in worksheet.merged_cells.ranges})
            self.assertEqual(worksheet[f"A{39 + shift}"].style_id, worksheet[f"A{40 + shift}"].style_id)
            # Высота исходной строки заголовка раздела III должна переехать
            # вместе с ним, а не остаться на месте вставленной строки.
            self.assertEqual(worksheet.row_dimensions[42 + shift].height, 20.1)
        finally:
            workbook.close()

    def test_empty_selection_keeps_section_two_empty(self) -> None:
        """Без выбранных работ раздел II остаётся пустым, раздел III не сдвигается."""
        output_path = self._generate([])
        workbook = load_workbook(output_path, data_only=False)
        worksheet = workbook.active
        try:
            self.assertIsNone(worksheet[f"A{39 + self._section_1_shift()}"].value)
            self.assertIsNone(worksheet[f"B{39 + self._section_1_shift()}"].value)
            self.assertEqual(
                worksheet[f"B{40 + self._section_1_shift()}"].value,
                "Раздел III. Специальные ремонтные работы. Раздел 12",
            )
        finally:
            workbook.close()


if __name__ == "__main__":
    unittest.main()
