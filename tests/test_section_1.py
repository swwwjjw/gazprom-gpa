"""Проверки отбора типовых ремонтных работ раздела I для ГТК-10."""

from pathlib import Path
import tempfile
import unittest

from openpyxl import load_workbook

from app.services.excel_service import ExcelService
from app.services.reference_service import ReferenceService
from app.services.section_1_service import Section1DataError, Section1Service
from app.services.section_2_service import Section2Service
from app.services.section_3_service import Section3Service


PROJECT_DIR = Path(__file__).resolve().parents[1]
DATA_DIR = PROJECT_DIR / "data"


class Section1SelectionTests(unittest.TestCase):
    """Проверяет соответствие характеристик техмест выбранным строкам шаблона."""

    def setUp(self) -> None:
        self.reference_service = ReferenceService(DATA_DIR / "Тех-Места-ГПА.xlsx")
        self.section_1_service = Section1Service()
        self.workbook = load_workbook(DATA_DIR / "Раздел-1-ГТК-10.xlsx")

    def tearDown(self) -> None:
        self.workbook.close()

    def _equipment_data(self, station: str, equipment: str) -> dict:
        return self.reference_service.find_equipment(station, equipment)

    def _selected_names(self, sheet_name: str, equipment_data: dict) -> list[str]:
        worksheet = self.workbook[sheet_name]
        selected_rows = self.section_1_service.select_rows(worksheet, equipment_data)
        return [str(worksheet.cell(row, 2).value or "") for row in selected_rows]

    def test_empty_characteristics_select_white_variants(self) -> None:
        """Пустые X и S выбирают стандартную камеру и трубчатый АВО."""
        equipment_data = self._equipment_data('КС-00 "Ново-Уренгойская"', "ГПА-11")
        names = self._selected_names("ГТК ТР", equipment_data)

        self.assertIn("Камера сгорания", names)
        self.assertNotIn("Камера сгорания (c ПСТ)", names)
        self.assertIn(
            "АВО масла (трубчатого типа) (на 1 аппарат, состоящей из 1-й секции)",
            names,
        )
        self.assertFalse(any("пластинчатого типа" in name for name in names))
        self.assertIn("Пневмогидравлическая система регулирования", names)

    def test_filled_characteristics_select_matching_variants(self) -> None:
        """Заполненные S и X выбирают пластинчатый АВО и камеру с ПСТ."""
        equipment_data = self._equipment_data('КС-4 "Приобская"', "ГПА-11")
        names = self._selected_names("ГТК ТР", equipment_data)

        self.assertIn("Камера сгорания (c ПСТ)", names)
        self.assertNotIn("Камера сгорания", names)
        self.assertTrue(any("пластинчатого типа" in name for name in names))
        self.assertFalse(any("трубчатого типа" in name for name in names))
        self.assertTrue(any(name.startswith("Газовый компрессор - Н-370") for name in names))
        self.assertFalse(any(name.startswith("Газовый компрессор - Н-235") for name in names))

    def test_pneumohydro_value_selects_pneumatic_system(self) -> None:
        """ПневмоГидро выбирает именно пневматическую систему регулирования ГТК-10М."""
        equipment_data = self._equipment_data('КС-2 "Ортьягунская"', "ГПА-11")
        names = self._selected_names("ГТК ТР", equipment_data)

        self.assertIn("Пневматическая система регулирования ГТК-10М", names)
        self.assertNotIn("Пневмогидравлическая система регулирования", names)

    def test_regulation_and_sealing_codes_are_corrected(self) -> None:
        """В итоговой ведомости регулирование имеет код 1.4.3.4, уплотнение — 1.4.3.5."""
        self.assertEqual(
            self.section_1_service.get_output_code("1.4.3.5", "Пневмогидравлическая система регулирования"),
            "1.4.3.4",
        )
        self.assertEqual(
            self.section_1_service.get_output_code("1.4.3.4", "Система уплотнения нагнетателя"),
            "1.4.3.5",
        )

    def test_generate_copies_section_one_and_shifts_following_sections(self) -> None:
        """Раздел I переносится в итоговую книгу, а разделы II–V сдвигаются."""
        station = 'КС-4 "Приобская"'
        equipment = "ГПА-11"
        equipment_data = self._equipment_data(station, equipment)
        selected_rows = self.section_1_service.select_rows(
            self.workbook["ГТК ТР"],
            equipment_data,
        )
        section_1_shift = len(selected_rows) - 1

        with tempfile.TemporaryDirectory() as temporary_directory:
            excel_service = ExcelService(
                DATA_DIR / "ПВД-УВД-ДВД-ГПА.xlsx",
                Path(temporary_directory),
                self.reference_service,
                Section2Service(DATA_DIR / "Раздел-2.xlsx"),
                Section3Service(DATA_DIR / "Раздел-3.xlsx"),
                DATA_DIR,
                self.section_1_service,
            )
            output_path = excel_service.generate("Текущий ремонт", station, equipment)
            output_workbook = load_workbook(output_path, data_only=False)
            try:
                output_sheet = output_workbook.active
                section_rows = {
                    str(output_sheet.cell(row, 2).value): row
                    for row in range(36, 36 + len(selected_rows))
                    if output_sheet.cell(row, 2).value is not None
                }

                self.assertIn("Камера сгорания (c ПСТ)", section_rows)
                self.assertNotIn("Камера сгорания", section_rows)
                self.assertTrue(
                    any("АВО масла (пластинчатого типа" in name for name in section_rows)
                )
                self.assertFalse(
                    any("АВО масла (трубчатого типа" in name for name in section_rows)
                )

                regulation_row = section_rows["Пневмогидравлическая система регулирования"]
                sealing_row = section_rows["Система уплотнения нагнетателя"]
                self.assertEqual(output_sheet.cell(regulation_row, 1).value, "1.4.3.4")
                self.assertEqual(output_sheet.cell(sealing_row, 1).value, "1.4.3.5")

                self.assertEqual(
                    output_sheet[f"B{37 + section_1_shift}"].value,
                    "Раздел II. Дополнительные работы, выполняемые в условиях КС. Раздел 11",
                )
                self.assertEqual(
                    output_sheet[f"B{40 + section_1_shift}"].value,
                    "Раздел III. Специальные ремонтные работы. Раздел 12",
                )
                merged_ranges = {str(value) for value in output_sheet.merged_cells.ranges}
                self.assertIn("B36:D36", merged_ranges)
                self.assertIn("E36:G36", merged_ranges)

                # Проверяем сдвинувшиеся колонки в шапке по обновлённому файлу техмест.
                self.assertEqual(output_sheet["D27"].value, equipment_data["AD"])
                self.assertEqual(output_sheet["D29"].value, equipment_data["AE"])
                self.assertEqual(output_sheet["F29"].value, equipment_data["AF"])
                self.assertEqual(output_sheet["C30"].value, equipment_data["AI"])
                self.assertEqual(output_sheet["C31"].value, equipment_data["AH"])
            finally:
                output_workbook.close()

    def test_work_type_selects_expected_sheet(self) -> None:
        self.assertEqual(self.section_1_service.get_sheet_name("Капитальный ремонт"), "ГТК КР")
        self.assertEqual(self.section_1_service.get_sheet_name("Средний ремонт"), "ГТК СР")
        self.assertEqual(self.section_1_service.get_sheet_name("Текущий ремонт"), "ГТК ТР")
        with self.assertRaises(Section1DataError):
            self.section_1_service.get_sheet_name("Техническое обслуживание")


if __name__ == "__main__":
    unittest.main()
