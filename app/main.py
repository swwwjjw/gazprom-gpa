"""Точка входа веб-приложения для формирования ведомостей ГПА.

FastAPI предоставляет браузерному интерфейсу списки для выбора и принимает
параметры формирования готовой книги Excel. Все исходные файлы читаются
непосредственно из каталога data/ на сервере.
"""

from pathlib import Path

from fastapi import FastAPI, HTTPException
from fastapi.responses import FileResponse
from fastapi.staticfiles import StaticFiles
from pydantic import BaseModel, Field

from .services.excel_service import (
    WORK_TYPES,
    ExcelGenerationError,
    ExcelService,
)
from .services.reference_service import ReferenceDataError, ReferenceService
from .services.section_1_service import Section1DataError
from .services.section_2_service import Section2DataError, Section2Service
from .services.section_3_service import Section3DataError, Section3Service


# Все пути вычисляются относительно корня проекта, а не текущей директории
# процесса. Благодаря этому приложение одинаково запускается из разных папок.
BASE_DIR = Path(__file__).resolve().parent.parent
DATA_DIR = BASE_DIR / "data"
OUTPUT_DIR = BASE_DIR / "output"
TEMPLATE_PATH = DATA_DIR / "ПВД-УВД-ДВД-ГПА.xlsx"
REFERENCE_PATH = DATA_DIR / "Тех-Места-ГПА.xlsx"
SECTION_2_PATH = DATA_DIR / "Раздел-2.xlsx"
SECTION_3_PATH = DATA_DIR / "Раздел-3.xlsx"
STATIC_DIR = Path(__file__).parent / "static"
TEMPLATE_DIR = Path(__file__).parent / "templates"


# Сервисы создаются один раз при запуске. Каждый из них самостоятельно
# контролирует актуальность кэша справочника по времени изменения файла.
reference_service = ReferenceService(REFERENCE_PATH)
section_2_service = Section2Service(SECTION_2_PATH)
section_3_service = Section3Service(SECTION_3_PATH)
excel_service = ExcelService(
    TEMPLATE_PATH,
    OUTPUT_DIR,
    reference_service,
    section_2_service,
    section_3_service,
    DATA_DIR,
)

app = FastAPI(
    title="Формирование ведомости ГПА",
    version="0.3.0",
    description="Формирование ведомости на основе серверных Excel-справочников.",
)
app.mount("/static", StaticFiles(directory=STATIC_DIR), name="static")


class GenerateRequest(BaseModel):
    """Параметры, которые интерфейс передаёт для создания ведомости."""

    work_type: str = Field(..., description="Полное название вида работ")
    station: str = Field(..., description="Название компрессорной станции")
    equipment: str = Field(..., description="Название выбранного ГПА")
    section_2_item_ids: list[str] = Field(
        default_factory=list,
        description="Идентификаторы выбранных позиций раздела II",
    )
    section_3_item_ids: list[str] = Field(
        default_factory=list,
        description="Идентификаторы выбранных позиций раздела III",
    )


@app.get("/")
def home() -> FileResponse:
    """Возвращает главную HTML-страницу приложения."""
    return FileResponse(TEMPLATE_DIR / "index.html")


@app.get("/api/work-types")
def get_work_types() -> dict[str, str]:
    """Возвращает поддерживаемые виды работ и их сокращения."""
    return WORK_TYPES


@app.get("/api/stations")
def get_stations() -> dict[str, list[str]]:
    """Возвращает уникальные названия КС из справочника технических мест."""
    try:
        return {"stations": reference_service.get_stations()}
    except ReferenceDataError as exc:
        raise HTTPException(status_code=500, detail=str(exc)) from exc


@app.get("/api/equipment")
def get_equipment(station: str) -> dict[str, list[str]]:
    """Возвращает агрегаты выбранной КС."""
    try:
        return {"equipment": reference_service.get_equipment(station)}
    except ReferenceDataError as exc:
        raise HTTPException(status_code=500, detail=str(exc)) from exc


@app.get("/api/section-2/items")
def get_section_2_items() -> dict[str, list[dict[str, str]]]:
    """Возвращает варианты оборудования для множественного выбора раздела II."""
    try:
        return {"items": section_2_service.get_items()}
    except Section2DataError as exc:
        raise HTTPException(status_code=500, detail=str(exc)) from exc


@app.get("/api/section-3/items")
def get_section_3_items() -> dict[str, list[dict[str, str]]]:
    """Возвращает позиции листа «ГТК» файла справочника раздела III."""
    try:
        return {"items": section_3_service.get_items()}
    except Section3DataError as exc:
        raise HTTPException(status_code=500, detail=str(exc)) from exc


@app.post("/api/generate")
def generate(request: GenerateRequest) -> FileResponse:
    """Формирует XLSX по параметрам шапки и выбранным дополнительным работам."""
    try:
        output_path = excel_service.generate(
            request.work_type,
            request.station,
            request.equipment,
            request.section_2_item_ids,
            request.section_3_item_ids,
        )
    except (
        ReferenceDataError,
        Section1DataError,
        Section2DataError,
        Section3DataError,
        ExcelGenerationError,
    ) as exc:
        raise HTTPException(status_code=400, detail=str(exc)) from exc

    # FileResponse отдаёт готовую книгу браузеру как скачиваемый XLSX-файл.
    return FileResponse(
        path=output_path,
        filename=output_path.name,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )
