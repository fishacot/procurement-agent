from __future__ import annotations

import hashlib
import json
import time
from pathlib import Path

from agent.archives import classify_entries, extract_nested, list_zip, reset_dir
from agent.inbox_zip import extract_zip
from agent.operator_audit import audit_analysis
from agent.storage import (
    InputError,
    ensure_distinct,
    list_procedures,
    local_directory,
    normalize_procedure,
    procedure_dir,
)
from app.jobs import get_job, snapshot, start_job
from app.operator.inbox_report import inspect_inbox
from app.operator.settings import INBOX_ROOT, site_base_url
from app.operator.svod_audit import audit_workbook
from app.operator.workbook_tools import (
    FACTOR_STATUSES,
    bind_requirement_rows,
    copy_offer_rates,
    copy_xlsx,
    drop_sheets,
    list_bid_forms,
    list_folder,
    patch_sheet_cells,
    read_embedded_xlsx,
    read_offer_rows,
    read_text,
    read_xlsx,
    sheet_sums,
    tool_result,
    unpack_zip,
    upsert_sheet,
    write_xlsx,
)

MAX_LISTED_ENTRIES = 80
_REVIEW_CHECK_SCHEMA = {
    "type": "object",
    "properties": {
        "status": {"type": "string", "enum": ["verified", "not_applicable", "issue"]},
        "note": {"type": "string"},
        "evidence": {
            "type": "array",
            "items": {
                "type": "object",
                "properties": {
                    "path": {"type": "string"},
                    "location": {"type": "string"},
                    "finding": {"type": "string"},
                },
                "required": ["path", "location", "finding"],
                "additionalProperties": False,
            },
        },
    },
    "required": ["status", "note", "evidence"],
    "additionalProperties": False,
}

TOOL_DEFINITIONS: list[dict] = [
    {
        "type": "function",
        "function": {
            "name": "list_procedures",
            "description": "Список номеров процедур, для которых уже есть папка в хранилище процедур сайта.",
            "parameters": {"type": "object", "properties": {}, "additionalProperties": False},
        },
    },
    {
        "type": "function",
        "function": {
            "name": "check_inbox",
            "description": "Проверить подготовленные папки docs и bids в хранилище входящих файлов (число файлов, участники).",
            "parameters": {
                "type": "object",
                "properties": {
                    "procedure": {"type": "string", "description": "Номер COM…"},
                },
                "required": ["procedure"],
                "additionalProperties": False,
            },
        },
    },
    {
        "type": "function",
        "function": {
            "name": "inspect_archive",
            "description": (
                "Посмотреть содержимое zip БЕЗ распаковки и определить тип: bids (папки «УчастникN_…»), "
                "docs (закупочная документация, приложения) или mixed/unknown. ВСЕГДА вызывать перед "
                "распаковкой незнакомого архива, чтобы не положить его не в ту папку."
            ),
            "parameters": {
                "type": "object",
                "properties": {"zip_path": {"type": "string", "description": "Локальный путь к .zip"}},
                "required": ["zip_path"],
                "additionalProperties": False,
            },
        },
    },
    {
        "type": "function",
        "function": {
            "name": "unpack_bids_zip",
            "description": (
                "Распаковать zip ЗАЯВОК участников (папки «УчастникN_…») во входящее хранилище текущей процедуры, подпапка bids. "
                "Папка очищается перед распаковкой. Архив документации сюда НЕ класть — есть unpack_docs_zip."
            ),
            "parameters": {
                "type": "object",
                "properties": {
                    "procedure": {"type": "string"},
                    "zip_path": {"type": "string", "description": "Локальный путь к .zip"},
                },
                "required": ["procedure", "zip_path"],
                "additionalProperties": False,
            },
        },
    },
    {
        "type": "function",
        "function": {
            "name": "unpack_docs_zip",
            "description": (
                "Распаковать zip ЗАКУПОЧНОЙ ДОКУМЕНТАЦИИ (procedure_documents_*.zip: закупочная документация, "
                "ТЗ, Приложения, блок-факторы, форма КП) во входящее хранилище текущей процедуры, подпапка docs. Вложенные .7z/.rar/.zip "
                "(например «Формы_к_закупочной_документации.7z») распаковываются в подпапку _unpacked."
            ),
            "parameters": {
                "type": "object",
                "properties": {
                    "procedure": {"type": "string"},
                    "zip_path": {"type": "string", "description": "Локальный путь к .zip"},
                },
                "required": ["procedure", "zip_path"],
                "additionalProperties": False,
            },
        },
    },
    {
        "type": "function",
        "function": {
            "name": "inspect_inbox",
            "description": (
                "Подробная проверка подготовленных docs и bids ДО запуска разбора: файлы, участники "
                "(номер, название, время подачи из имени папки), пустые Описи, наличие формы КП, "
                "папки Переторжки, вложенные архивы, пропущенные номера участников, сверка предмета "
                "документации и заявок (subject_cross_check) и список warnings. Вызывать всегда после "
                "распаковки и перед start_procedure_analysis."
            ),
            "parameters": {
                "type": "object",
                "properties": {"procedure": {"type": "string"}},
                "required": ["procedure"],
                "additionalProperties": False,
            },
        },
    },
    {
        "type": "function",
        "function": {
            "name": "start_procedure_analysis",
            "description": "Запустить разбор заявок (как кнопка на главной). Возвращает job_id для опроса статуса.",
            "parameters": {
                "type": "object",
                "properties": {
                    "procedure": {"type": "string"},
                    "docs": {"type": "string", "description": "Абсолютный путь к папке документации"},
                    "bids": {"type": "string", "description": "Абсолютный путь к папке заявок"},
                    "template": {
                        "type": "string",
                        "enum": ["auto", "svod1", "svod2"],
                        "description": "Шаблон свода, по умолчанию auto",
                    },
                    "executor": {"type": "string"},
                    "initiator": {"type": "string"},
                    "event_date": {"type": "string"},
                    "confirm_subject_match": {
                        "type": "boolean",
                        "description": (
                            "true ТОЛЬКО если оператор явно подтвердил, что документация и заявки "
                            "относятся к одной процедуре, хотя inspect_inbox показал расхождение предмета"
                        ),
                    },
                },
                "required": ["procedure", "docs", "bids"],
                "additionalProperties": False,
            },
        },
    },
    {
        "type": "function",
        "function": {
            "name": "get_job_status",
            "description": "Статус фоновой задачи разбора и последние строки лога.",
            "parameters": {
                "type": "object",
                "properties": {
                    "job_id": {"type": "string"},
                    "log_tail": {
                        "type": "integer",
                        "description": "Сколько последних строк лога вернуть (по умолчанию 40)",
                    },
                },
                "required": ["job_id"],
                "additionalProperties": False,
            },
        },
    },
    {
        "type": "function",
        "function": {
            "name": "get_procedure_summary",
            "description": (
                "Сводка готового analysis.json: участники (price_vat, received_at, bf_failed, "
                "dumping, rank), winner, artifacts (html/xlsx/pptx на диске), ссылки report/download."
            ),
            "parameters": {
                "type": "object",
                "properties": {
                    "procedure": {"type": "string"},
                },
                "required": ["procedure"],
                "additionalProperties": False,
            },
        },
    },
    {
        "type": "function",
        "function": {
            "name": "wait_for_job",
            "description": "Дождаться завершения фоновой задачи разбора (done/error/timeout). Вызывать после start_procedure_analysis.",
            "parameters": {
                "type": "object",
                "properties": {
                    "job_id": {"type": "string"},
                    "timeout_sec": {
                        "type": "integer",
                        "description": "Максимум секунд ожидания (по умолчанию 300)",
                    },
                },
                "required": ["job_id"],
                "additionalProperties": False,
            },
        },
    },
    {
        "type": "function",
        "function": {
            "name": "list_folder",
            "description": (
                "Список файлов в папке проекта или на рабочем столе. "
                "Для длинных описей включи compact=true. Каждый files[].path тогда относителен к пути самой папки из верхнего поля path. "
                "Если truncated=true, вызови снова с offset=next_offset, пока список не кончится. "
                "Фраза «заявок нет» допустима только когда offset=0 и shown=0."
            ),
            "parameters": {
                "type": "object",
                "properties": {
                    "path": {"type": "string", "description": "Абсолютный путь к папке"},
                    "limit": {"type": "integer", "description": "Сколько файлов вернуть, по умолчанию 80"},
                    "compact": {"type": "boolean", "description": "Вернуть только пути файлов относительно папки, без повторения общего пути."},
                    "offset": {
                        "type": "integer",
                        "description": "С какого файла продолжить. Бери next_offset из прошлого ответа.",
                    },
                },
                "required": ["path"],
                "additionalProperties": False,
            },
        },
    },
    {
        "type": "function",
        "function": {
            "name": "read_text",
            "description": (
                "Прочитать pdf, doc, docx, rtf, txt, md, html, csv, json, xml и изображения png/jpg/tiff/bmp/webp через локальный OCR; таблицы PDF извлекаются отдельно. "
                "Укажи find для поиска буквальной фразы и получения фрагмента с её окружением. Поиск не подтверждает полноту чтения. "
                "Без find при truncated=true продолжай с start_char=next_start. Проверь warnings: они могут указывать на неполное извлечение страниц, лимит текста или недоступный OCR; по таким предупреждениям нельзя делать вывод, что данных в документе нет. Книгу Excel открывай через read_xlsx."
            ),
            "parameters": {
                "type": "object",
                "properties": {
                    "path": {"type": "string"},
                    "start_char": {
                        "type": "integer",
                        "description": "С какого символа продолжить. Бери next_start из прошлого ответа.",
                    },
                    "max_chars": {"type": "integer"},
                    "find": {"type": "string", "description": "Буквальная фраза без учёта регистра. Для следующего совпадения укажи start_char=next_match_start."},
                },
                "required": ["path"],
                "additionalProperties": False,
            },
        },
    },
    {
        "type": "function",
        "function": {
            "name": "read_xlsx",
            "description": (
                "Прочитать видимые строки книги Excel. Листай start_row=next_start_row, пока truncated=false. "
                "Если embeddings пуст, числа на этих листах, а не во вложенной книге. "
                "other_sheets показывает другие листы. При cols_truncated увеличь max_cols, при cells_truncated увеличь max_cell_chars."
            ),
            "parameters": {
                "type": "object",
                "properties": {
                    "path": {"type": "string"},
                    "sheet": {"type": "string", "description": "Имя листа. Пусто — первый лист и список листов."},
                    "start_row": {"type": "integer"},
                    "max_rows": {"type": "integer"},
                    "max_cols": {"type": "integer"},
                    "max_cell_chars": {"type": "integer", "description": "Размер текста ячейки, по умолчанию 1200, до 8000."},
                },
                "required": ["path"],
                "additionalProperties": False,
            },
        },
    },
    {
        "type": "function",
        "function": {
            "name": "read_offer_rows",
            "description": (
                "Строки коммерческого предложения: позиция, количество и цены, включая столбцы справа от наименования. "
                "Вызывай по форме КП и по спецификации. Если truncated=true, продолжи с start_row=next_start_row. "
                "Перебери все листы из sheets."
            ),
            "parameters": {
                "type": "object",
                "properties": {
                    "path": {"type": "string"},
                    "sheet": {"type": "string"},
                    "start_row": {"type": "integer"},
                    "max_rows": {"type": "integer"},
                },
                "required": ["path"],
                "additionalProperties": False,
            },
        },
    },
    {
        "type": "function",
        "function": {
            "name": "unpack_zip",
            "description": (
                "Распаковать zip, который лежит в папке заявок или документации, в соседнюю папку. "
                "Нужен, когда форма КП или форма №1 лежит внутри zip, а не отдельным файлом. При truncated=true часть файлов не извлечена; не делай вывод о полной проверке архива."
            ),
            "parameters": {
                "type": "object",
                "properties": {
                    "path": {"type": "string", "description": "Путь к .zip"},
                },
                "required": ["path"],
                "additionalProperties": False,
            },
        },
    },
    {
        "type": "function",
        "function": {
            "name": "sheet_sums",
            "description": (
                "Суммы количества и цен по каждому листу Excel. Листы между собой не складываются. "
                "Цена поставки по листу — line_with_vat. НДС этой поставки — line_vat_amount. "
                "Объём заказчика — сумма столбцов quantity на его листе спецификации."
            ),
            "parameters": {
                "type": "object",
                "properties": {
                    "path": {"type": "string"},
                },
                "required": ["path"],
                "additionalProperties": False,
            },
        },
    },
    {
        "type": "function",
        "function": {
            "name": "copy_offer_rates",
            "description": (
                "Скопировать на лист «Сравнение расценок» цену за единицу с НДС из формы КП, сохраняя существующие столбцы. "
                "НМЦ заполни по документации заказчика; из заявки она автоматически не переносится. "
                "Статистику считает только среди переданных в passed участников, прошедших БФ. "
                "Демпинг позиции — цена участника более чем на 25% ниже среднего остальных прошедших участников "
                "с этой позицией; если сравнивать не с кем, демпинг не ставится. "
                "Лист группы пропускается, если есть отдельные листы."
            ),
            "parameters": {
                "type": "object",
                "properties": {
                    "path": {"type": "string", "description": "Путь к своду .xlsx"},
                    "offer": {"type": "string", "description": "Путь к форме КП .xlsx"},
                    "participant": {"type": "string"},
                    "passed": {
                        "type": "array",
                        "items": {"type": "string"},
                        "description": "Участники, прошедшие блок-факторы. Пустой список — статистику не считать.",
                    },
                },
                "required": ["path", "offer", "participant"],
                "additionalProperties": False,
            },
        },
    },
    {
        "type": "function",
        "function": {
            "name": "copy_xlsx",
            "description": "Скопировать готовую книгу .xlsx во второй разрешённый путь: output процедуры или файл на рабочем столе.",
            "parameters": {
                "type": "object",
                "properties": {
                    "path": {"type": "string", "description": "Куда скопировать"},
                    "source": {"type": "string", "description": "Откуда скопировать"},
                },
                "required": ["path", "source"],
                "additionalProperties": False,
            },
        },
    },
    {
        "type": "function",
        "function": {
            "name": "list_bid_forms",
            "description": (
                "По папке заявок показать, какие формы лежат у каждого участника. "
                "Укажи form_number для поиска конкретной формы по имени. Метка form1 относится к имени файла; отдельно проверь подпись, полноту "
                "и документы столбца 3 общих требований."
            ),
            "parameters": {
                "type": "object",
                "properties": {
                    "path": {"type": "string", "description": "Папка заявок или папка этого участника"},
                    "form_number": {"type": "integer", "minimum": 1, "maximum": 99},
                },
                "required": ["path"],
                "additionalProperties": False,
            },
        },
    },
    {
        "type": "function",
        "function": {
            "name": "drop_sheets",
            "description": "Удалить названные листы из книги свода. Нужен, чтобы убрать старый лист «Блок-факторы», когда уже есть два листа БФ.",
            "parameters": {
                "type": "object",
                "properties": {
                    "path": {"type": "string"},
                    "names": {"type": "array", "items": {"type": "string"}},
                },
                "required": ["path", "names"],
                "additionalProperties": False,
            },
        },
    },
    {
        "type": "function",
        "function": {
            "name": "read_embedded_xlsx",
            "description": (
                "Прочитать вложенную книгу Excel внутри xlsx (объект OLE, иконка Excel в форме КП). "
                "Если вложений нет, вернись к видимым листам read_xlsx или к PDF через read_text."
            ),
            "parameters": {
                "type": "object",
                "properties": {
                    "path": {"type": "string", "description": "Файл, внутри которого лежит книга"},
                    "index": {"type": "integer", "description": "Номер вложенной книги с нуля"},
                    "sheet": {"type": "string"},
                    "start_row": {"type": "integer"},
                    "max_rows": {"type": "integer"},
                    "max_cols": {"type": "integer"},
                    "max_cell_chars": {"type": "integer"},
                },
                "required": ["path"],
                "additionalProperties": False,
            },
        },
    },
    {
        "type": "function",
        "function": {
            "name": "write_xlsx",
            "description": (
                "Создать книгу Excel заново. sheets: [{name, rows}], rows — список строк, "
                "строка — список ячеек (текст или число). Первая строка — заголовки. "
                "Денежные значения сохраняются числами с русским финансовым форматом; "
                "лист «Свод КП» автоматически группируется по лотам. "
                "Путь: абсолютный путь каталога процедуры из состояния сайта, файл output/Свод_<COM>.xlsx; либо файл .xlsx на рабочем столе."
            ),
            "parameters": {
                "type": "object",
                "properties": {
                    "path": {"type": "string"},
                    "sheets": {
                        "type": "array",
                        "items": {
                            "type": "object",
                            "properties": {
                                "name": {"type": "string"},
                                "rows": {"type": "array"},
                            },
                            "required": ["name", "rows"],
                        },
                    },
                },
                "required": ["path", "sheets"],
                "additionalProperties": False,
            },
        },
    },
    {
        "type": "function",
        "function": {
            "name": "upsert_sheet",
            "description": (
                "Добавить или заменить один лист в уже существующем xlsx. "
                "Денежные значения сохраняются числами с русским финансовым форматом; "
                "лист «Свод КП» автоматически группируется по лотам. "
                "Используй для большого листа расценок и для копии на рабочий стол. "
                "Для переноса требований без пересказа передай requirement_source, а первым значением каждой строки после заголовка — номер строки исходного листа. "
                "После записи смотри поле audit: пока ready=false, файл не сдавай."
            ),
            "parameters": {
                "type": "object",
                "properties": {
                    "path": {"type": "string"},
                    "requirement_source": {
                        "type": "object",
                        "properties": {
                            "path": {"type": "string"},
                            "sheet": {"type": "string"},
                            "column": {"type": "integer"},
                        },
                        "required": ["path", "sheet", "column"],
                        "additionalProperties": False,
                    },
                    "sheet": {
                        "type": "object",
                        "properties": {
                            "name": {"type": "string"},
                            "rows": {"type": "array"},
                        },
                        "required": ["name", "rows"],
                    },
                },
                "required": ["path", "sheet"],
                "additionalProperties": False,
            },
        },
    },
    {
        "type": "function",
        "function": {
            "name": "patch_sheet_cells",
            "description": "Исправить ячейки без перезаписи листа. Для оценки БФ выбери status, в value передай основание с источником. Укажи address как в Excel, например F2, или row и column с 1. append_headers добавляет графы справа с прочерками. Для одного добавления граф передай cells=[].",
            "parameters": {
                "type": "object",
                "properties": {
                    "path": {"type": "string"},
                    "sheet": {"type": "string"},
                    "append_headers": {"type": "array", "items": {"type": "string"}},
                    "cells": {"type": "array", "items": {
                        "type": "object",
                        "properties": {
                            "address": {"type": "string"},
                            "row": {"type": "integer"},
                            "column": {"type": "integer"},
                            "status": {"type": "string", "enum": list(FACTOR_STATUSES)},
                            "replace": {"type": "string", "description": "Точный существующий фрагмент. value заменит только его; остальной текст сохранится."},
                            "value": {"type": ["string", "number", "boolean", "null"]},
                        },
                        "required": ["value"],
                    }},
                },
                "required": ["path", "sheet", "cells"],
                "additionalProperties": False,
            },
        },
    },
    {
        "type": "function",
        "function": {
            "name": "audit_svod",
            "description": (
                "Аудит уже записанного свода перед сдачей. Те же пункты, что нельзя нарушать: "
                "непрочитанные заявки при имеющихся ценах, блок-факторы без оценки по каждому участнику, "
                "реестр без ИНН, пропущенная квалификация, отсылка «см. лист», пустые ранг, демпинг и экономия, "
                "расценки-отговорки, НМЦ с хвостом от деления. Пока ready=false, файл пользователю не сдавай."
            ),
            "parameters": {
                "type": "object",
                "properties": {
                    "path": {"type": "string", "description": "Путь к Свод_<COM>.xlsx"},
                    "docs": {"type": "string", "description": "Папка закупочной документации, если известна"},
                    "bids": {"type": "string", "description": "Папка заявок, если известна"},
                },
                "required": ["path"],
                "additionalProperties": False,
            },
        },
    },
    {
        "type": "function",
        "function": {
            "name": "complete_svod_review",
            "description": (
                "Обязательный структурированный self-review финальной копии свода. Укажи статус, краткий вывод "
                "и проверяемые ссылки на исходные файлы/ячейки для каждой категории. Инструмент независимо "
                "запускает audit_svod; review считается завершённым только при ready=true и отсутствии проблем. "
                "Вызывай после copy_xlsx и после всех изменений книги. Можно передавать категории короткими группами. "
                "Для money_format приложи путь проверяемой книги, лист и денежные ячейки."
            ),
            "parameters": {
                "type": "object",
                "properties": {
                    "path": {"type": "string", "description": "Финальная копия книги после copy_xlsx"},
                    "checks": {
                        "type": "object",
                        "properties": {
                            "source_coverage": _REVIEW_CHECK_SCHEMA,
                            "subject_and_source_pairing": _REVIEW_CHECK_SCHEMA,
                            "participants_and_forms": _REVIEW_CHECK_SCHEMA,
                            "block_factors": _REVIEW_CHECK_SCHEMA,
                            "prices_and_vat": _REVIEW_CHECK_SCHEMA,
                            "ranking_and_savings": _REVIEW_CHECK_SCHEMA,
                            "lots_and_layout": _REVIEW_CHECK_SCHEMA,
                            "money_format": _REVIEW_CHECK_SCHEMA,
                        },
                        "additionalProperties": False,
                    },
                    "unresolved_issues": {"type": "array", "items": {"type": "string"}},
                },
                "required": ["path", "checks", "unresolved_issues"],
                "additionalProperties": False,
            },
        },
    },
    {
        "type": "function",
        "function": {
            "name": "audit_procedure_report",
            "description": "Аудит готового analysis.json: инварианты, предупреждения, чеклист сверки для оператора.",
            "parameters": {
                "type": "object",
                "properties": {
                    "procedure": {"type": "string"},
                },
                "required": ["procedure"],
                "additionalProperties": False,
            },
        },
    },
]


def _count_files(folder: Path) -> int:
    if not folder.is_dir():
        return 0
    return sum(1 for _ in folder.rglob("*") if _.is_file())


def _participant_dirs(bids: Path) -> list[str]:
    if not bids.is_dir():
        return []
    names: list[str] = []
    for child in sorted(bids.iterdir()):
        if child.is_dir() and "участник" in child.name.lower():
            names.append(child.name)
    return names


def _existing_zip(arguments: dict) -> Path:
    zip_path = Path((arguments.get("zip_path") or "").strip()).expanduser().resolve()
    if not zip_path.is_file():
        raise InputError(f"Архив не найден: {zip_path}")
    return zip_path


def _preflight(proc: str, docs: Path, bids: Path, confirmed: bool) -> None:
    """Жёсткие проверки перед разбором: агент не может обойти их просто «запустив»."""
    if _count_files(docs) == 0:
        raise InputError("Папка документации пуста — сначала unpack_docs_zip.")
    if not _participant_dirs(bids):
        raise InputError("В папке заявок нет папок «УчастникN_…» — сначала unpack_bids_zip.")
    stray = [p.name for p in bids.iterdir() if p.is_file()]
    if stray:
        raise InputError(
            "В папке заявок лежат файлы вне папок участников (похоже, документация): "
            f"{', '.join(stray[:6])}. Перераспакуйте архивы в правильные папки."
        )
    if INBOX_ROOT in docs.parents and docs.parent.name == proc:
        cross = inspect_inbox(proc).get("subject_cross_check")
        if cross and cross.get("mismatch_suspected") and not confirmed:
            raise InputError(
                "Предмет закупочной документации не совпадает с заявками "
                f"(overlap={cross.get('overlap')}). Сообщите оператору и спросите, те ли архивы; "
                "запускайте с confirm_subject_match=true только после его подтверждения."
            )


def _load_analysis(procedure: str) -> dict | None:
    path = procedure_dir(procedure) / "output" / "analysis.json"
    if not path.is_file():
        return None
    return json.loads(path.read_text(encoding="utf-8"))


def _output_artifacts(proc: str) -> dict[str, bool]:
    out = procedure_dir(proc) / "output"
    if not out.is_dir():
        return {"analysis_json": False, "html": False, "xlsx": False, "pptx": False}
    return {
        "analysis_json": (out / "analysis.json").is_file(),
        "html": any(out.glob("Свод_*.html")) or any(out.glob("*.html")),
        "xlsx": any(out.glob("*.xlsx")),
        "pptx": any(out.glob("*.pptx")),
    }


def _summarize_analysis(data: dict) -> dict:
    participants = data.get("participants") or []
    proc = str(data.get("procedure") or "")
    rows = []
    for p in participants:
        checks = p.get("checks") or []
        folder = p.get("folder") or ""
        rows.append(
            {
                "name": p.get("name"),
                "folder": folder,
                "price_vat": p.get("final_price") or p.get("price") or p.get("retorg_price"),
                "received_at": p.get("received_at"),
                "bf_ok": p.get("bf_ok"),
                "bf_failed": [
                    c.get("number")
                    for c in checks
                    if (c.get("complies") or "").upper() in {"НЕТ", "NO", "FALSE"}
                ],
                "dumping": p.get("dumping"),
                "rank": p.get("rank"),
                "missing_docs": p.get("missing_docs"),
                "line_items_count": len(p.get("line_items") or []),
            }
        )
    base = site_base_url()
    return {
        "procedure": data.get("procedure"),
        "template": data.get("template_label") or data.get("template"),
        "subject": (data.get("docs") or {}).get("subject"),
        "nmc": (data.get("docs") or {}).get("nmc"),
        "winner": data.get("winner"),
        "winner_price": data.get("winner_price"),
        "savings_note": data.get("savings_note"),
        "report_url": f"{base}/report/{data.get('procedure')}",
        "download_xlsx_url": f"{base}/download/{proc}/xlsx" if proc else None,
        "download_pptx_url": f"{base}/download/{proc}/pptx" if proc else None,
        "artifacts": _output_artifacts(proc),
        "participants": rows,
    }


def _with_audit(saved: dict, arguments: dict, context: dict | None) -> dict:
    docs = arguments.get("docs") or (context or {}).get("docs")
    bids = arguments.get("bids") or (context or {}).get("bids")
    try:
        saved["audit"] = audit_workbook(
            str(saved.get("path") or ""), docs=docs, bids=bids,
            require_assessment=bool((context or {}).get("require_assessment")),
        )
    except Exception as exc:
        saved["audit"] = {
            "ready": False,
            "blocker_count": 1,
            "blockers": [
                {
                    "rule": "аудит",
                    "sheet": "свод",
                    "what": f"Аудит не выполнился: {exc}",
                    "fix": "Повтори audit_svod по тому же пути.",
                }
            ],
            "instruction": "Пока ready=false, файл пользователю не сдавай.",
        }
    return saved


_SVOD_REVIEW_CATEGORIES = (
    "source_coverage",
    "subject_and_source_pairing",
    "participants_and_forms",
    "block_factors",
    "prices_and_vat",
    "ranking_and_savings",
    "lots_and_layout",
    "money_format",
)


def _resolved_path(raw: str) -> Path:
    return Path(raw).expanduser().resolve(strict=False)


def _same_path(left: str | Path, right: str | Path) -> bool:
    return str(_resolved_path(str(left))).casefold() == str(_resolved_path(str(right))).casefold()


def _under_any(path: Path, roots: list[Path]) -> bool:
    for root in roots:
        try:
            path.relative_to(root)
            return True
        except ValueError:
            continue
    return False


def _complete_svod_review(arguments: dict, context: dict | None) -> dict:
    """Проверяет форму self-review, доказательства, итоговый путь и детерминированный аудит."""
    ctx = context or {}
    docs = arguments.get("docs") or ctx.get("docs")
    bids = arguments.get("bids") or ctx.get("bids")
    final_path = ctx.get("final_path")
    path_raw = str(arguments.get("path") or "")
    blockers: list[str] = []

    if not docs or not bids:
        blockers.append("Для review нужны обе исходные папки docs и bids.")
    if not final_path or not path_raw or not _same_path(path_raw, final_path):
        blockers.append("Review нужно выполнять по последней копии, подтверждённой инструментом copy_xlsx.")
    output_path = _resolved_path(path_raw) if path_raw else Path(".").resolve()
    if not output_path.is_file():
        blockers.append("Финальный файл свода не найден.")

    source_roots = [
        _resolved_path(str(value))
        for value in (docs, bids)
        if value and Path(str(value)).exists()
    ]
    checks = arguments.get("checks") if isinstance(arguments.get("checks"), dict) else {}
    draft = ctx.get("self_review_draft")
    if isinstance(draft, dict) and not blockers:
        with output_path.open("rb") as stream:
            digest = hashlib.file_digest(stream, "sha256").hexdigest()
        identity = [str(output_path), digest]
        if draft.get("identity") != identity:
            draft.clear()
            draft["identity"] = identity
        accumulated = draft.setdefault("checks", {})
        accumulated.update(checks)
        checks = accumulated
    for category in _SVOD_REVIEW_CATEGORIES:
        item = checks.get(category)
        if not isinstance(item, dict):
            blockers.append(f"Не заполнена категория review: {category}.")
            continue
        status = str(item.get("status") or "").strip().casefold()
        note = str(item.get("note") or "").strip()
        evidence = item.get("evidence") if isinstance(item.get("evidence"), list) else []
        if status not in {"verified", "not_applicable", "issue"}:
            blockers.append(f"У категории {category} нет допустимого статуса.")
        if not note:
            blockers.append(f"В категории {category} нет краткого вывода.")
        if status == "issue":
            blockers.append(f"В review остаётся проблема в категории {category}.")
        if status == "verified" and not evidence:
            blockers.append(f"Для подтверждённой категории {category} не приведено доказательство.")
        for ref in evidence:
            if not isinstance(ref, dict):
                blockers.append(f"Некорректная ссылка на доказательство в категории {category}.")
                continue
            evidence_raw = str(ref.get("path") or "").strip()
            location = str(ref.get("location") or "").strip()
            finding = str(ref.get("finding") or "").strip()
            if not evidence_raw or not location or not finding:
                blockers.append(f"В категории {category} нужна ссылка: файл, лист/страница/строка и факт.")
                continue
            evidence_path = _resolved_path(evidence_raw)
            allowed = _same_path(evidence_path, output_path) or _under_any(evidence_path, source_roots)
            inventory_root = category == "source_coverage" and _under_any(evidence_path, source_roots) and evidence_path.is_dir()
            if not inventory_root and (not evidence_path.is_file() or not allowed):
                blockers.append(f"Источник доказательства недоступен или не относится к текущим docs/bids: {evidence_raw}.")

    unresolved = arguments.get("unresolved_issues")
    if not isinstance(unresolved, list):
        unresolved = []
        blockers.append("Список нерешённых проблем должен быть передан массивом.")
    elif unresolved:
        blockers.append(f"Остались нерешённые проблемы: {len(unresolved)}.")

    audit: dict = {"ready": False, "blockers": []}
    if output_path.is_file():
        try:
            audit = audit_workbook(
                str(output_path), docs=docs, bids=bids, require_assessment=bool((context or {}).get("require_assessment")),
            )
        except Exception as exc:
            audit = {"ready": False, "blockers": [{"what": f"Аудит не выполнился: {exc}"}]}
    if not audit.get("ready"):
        blockers.append("Детерминированный audit_svod не пройден.")
    result: dict = {
        "ready": not blockers,
        "path": str(output_path),
        "audit_ready": bool(audit.get("ready")),
        "review_categories": len(_SVOD_REVIEW_CATEGORIES),
        "categories_received": [category for category in _SVOD_REVIEW_CATEGORIES if category in checks],
        "unresolved_count": len(unresolved),
        "blockers": blockers[:30],
    }
    if blockers:
        result["example"] = {
            "path": "<путь копии с рабочего стола>",
            "unresolved_issues": [],
            "checks": {
                "prices_and_vat": {
                    "status": "verified",
                    "note": "Цены лотов равны line_with_vat.total из sheet_sums.",
                    "evidence": [
                        {
                            "path": "<xlsx КП в папке заявки>",
                            "location": "лист Форма КП, line_with_vat.total",
                            "finding": "цена с НДС участника",
                        }
                    ],
                }
            },
        }
    if not audit.get("ready"):
        result["audit_blockers"] = audit.get("blockers") or []
    return result


def execute_tool(name: str, arguments: dict, *, context: dict | None = None) -> str:
    try:
        if name == "list_procedures":
            procs = list_procedures()
            ready = []
            for p in procs:
                ready.append(
                    {
                        "procedure": p,
                        "has_report": (procedure_dir(p) / "output" / "analysis.json").is_file(),
                    }
                )
            return json.dumps({"procedures": ready}, ensure_ascii=False)

        if name == "check_inbox":
            proc = normalize_procedure(arguments["procedure"])
            base = INBOX_ROOT / proc
            docs = base / "docs"
            bids = base / "bids"
            return json.dumps(
                {
                    "procedure": proc,
                    "inbox_root": str(base),
                    "docs": {
                        "path": str(docs),
                        "exists": docs.is_dir(),
                        "files": _count_files(docs),
                    },
                    "bids": {
                        "path": str(bids),
                        "exists": bids.is_dir(),
                        "files": _count_files(bids),
                        "participant_folders": _participant_dirs(bids),
                    },
                },
                ensure_ascii=False,
            )

        if name == "inspect_archive":
            zip_path = _existing_zip(arguments)
            entries = list_zip(zip_path)
            info = classify_entries(entries)
            info.update(
                zip_path=str(zip_path),
                files_total=len(entries),
                files=entries[:MAX_LISTED_ENTRIES],
                hint={
                    "bids": "это заявки участников → unpack_bids_zip",
                    "docs": "это закупочная документация → unpack_docs_zip",
                    "mixed": "в архиве и участники, и документация — спросите оператора, как разделить",
                    "unknown": "тип неясен — спросите оператора, не распаковывайте наугад",
                }[info["kind"]],
            )
            return json.dumps(info, ensure_ascii=False)

        if name in {"unpack_bids_zip", "unpack_docs_zip"}:
            proc = normalize_procedure(arguments["procedure"])
            zip_path = _existing_zip(arguments)
            want = "bids" if name == "unpack_bids_zip" else "docs"
            kind = classify_entries(list_zip(zip_path))["kind"]
            if kind != want and kind != "unknown":
                other = "unpack_docs_zip" if want == "bids" else "unpack_bids_zip"
                raise InputError(
                    f"Архив {zip_path.name} определён как «{kind}», а не «{want}». "
                    f"Ничего не распаковано. Используйте {other} или спросите оператора."
                )
            dest = INBOX_ROOT / proc / want
            reset_dir(dest)
            count = extract_zip(zip_path, dest)
            payload: dict = {"procedure": proc, "archive_kind": kind, "extracted_files": count, "dest": str(dest)}
            if want == "bids":
                payload["participant_folders"] = _participant_dirs(dest)
                payload["nested_archives"] = extract_nested(dest)
            else:
                payload["nested_archives"] = extract_nested(dest)
                payload["top_level_files"] = sorted(p.name for p in dest.iterdir())
            payload["next_step"] = "inspect_inbox"
            return json.dumps(payload, ensure_ascii=False)

        if name == "inspect_inbox":
            proc = normalize_procedure(arguments["procedure"])
            return json.dumps(inspect_inbox(proc), ensure_ascii=False)

        if name == "start_procedure_analysis":
            if (context or {}).get("docs") and (context or {}).get("bids"):
                return json.dumps(
                    {
                        "error": (
                            "Папки документации и заявок уже переданы. start_procedure_analysis не вызывай: "
                            "он затирает свод черновиком. Обнови книгу через upsert_sheet, copy_offer_rates и audit_svod."
                        )
                    },
                    ensure_ascii=False,
                )
            proc = normalize_procedure(arguments["procedure"])
            docs = local_directory(arguments["docs"], "Папка закупочной документации")
            bids = local_directory(arguments["bids"], "Папка заявок участников")
            ensure_distinct(docs, bids)
            _preflight(proc, docs, bids, bool(arguments.get("confirm_subject_match")))
            template = (arguments.get("template") or "auto").strip() or "auto"
            if template not in {"auto", "svod1", "svod2"}:
                raise InputError("template должен быть auto, svod1 или svod2")
            job = start_job(
                procedure=proc,
                docs=docs,
                bids=bids,
                template_mode=template,
                executor=(arguments.get("executor") or "").strip(),
                initiator=(arguments.get("initiator") or "").strip(),
                event_date=(arguments.get("event_date") or "").strip(),
            )
            return json.dumps(
                {
                    "job_id": job.id,
                    "procedure": proc,
                    "status": job.status,
                    "job_page": f"{site_base_url()}/job/{job.id}",
                },
                ensure_ascii=False,
            )

        if name == "get_job_status":
            job_id = (arguments.get("job_id") or "").strip()
            job = get_job(job_id)
            if job is None:
                return json.dumps({"error": "Задача не найдена"}, ensure_ascii=False)
            snap = snapshot(job)
            tail = int(arguments.get("log_tail") or 40)
            messages = snap.get("messages") or []
            snap["log_tail"] = messages[-tail:] if tail > 0 else messages
            if snap.get("status") == "done":
                proc = snap.get("procedure")
                snap["report_url"] = f"{site_base_url()}/report/{proc}"
            return json.dumps(snap, ensure_ascii=False)

        if name == "get_procedure_summary":
            proc = normalize_procedure(arguments["procedure"])
            data = _load_analysis(proc)
            if data is None:
                return json.dumps(
                    {"error": "Отчёт ещё не готов или процедура не найдена", "procedure": proc},
                    ensure_ascii=False,
                )
            return json.dumps(_summarize_analysis(data), ensure_ascii=False)

        if name == "wait_for_job":
            job_id = (arguments.get("job_id") or "").strip()
            timeout = int(arguments.get("timeout_sec") or 300)
            deadline = time.time() + max(10, timeout)
            last: dict[str, object] = {}
            while time.time() < deadline:
                job = get_job(job_id)
                if job is None:
                    return json.dumps({"error": "Задача не найдена", "job_id": job_id}, ensure_ascii=False)
                snap = snapshot(job)
                last = snap
                status = snap.get("status")
                if status in {"done", "error"}:
                    if status == "done":
                        proc = snap.get("procedure")
                        snap["report_url"] = f"{site_base_url()}/report/{proc}"
                    return json.dumps(snap, ensure_ascii=False)
                time.sleep(2)
            last["status"] = "timeout"
            return json.dumps(last, ensure_ascii=False)

        if name == "list_folder":
            return tool_result(
                list_folder(
                    arguments["path"],
                    limit=int(arguments.get("limit") or 80),
                    offset=int(arguments.get("offset") or 0),
                    compact=arguments.get("compact") is True,
                )
            )

        if name == "read_text":
            return tool_result(
                read_text(
                    arguments["path"],
                    start=int(arguments.get("start_char") or 0),
                    max_chars=int(arguments.get("max_chars") or 6000),
                    find=str(arguments.get("find") or ""),
                )
            )

        if name == "read_xlsx":
            return tool_result(
                read_xlsx(
                    arguments["path"],
                    sheet=str(arguments.get("sheet") or ""),
                    start_row=int(arguments.get("start_row") or 1),
                    max_rows=int(arguments.get("max_rows") or 40),
                    max_cols=int(arguments.get("max_cols") or 12),
                    max_cell_chars=int(arguments.get("max_cell_chars") or 1200),
                )
            )

        if name == "read_offer_rows":
            return tool_result(
                read_offer_rows(
                    arguments["path"],
                    sheet=str(arguments.get("sheet") or ""),
                    start_row=int(arguments.get("start_row") or 1),
                    max_rows=int(arguments.get("max_rows") or 60),
                )
            )

        if name == "unpack_zip":
            return tool_result(unpack_zip(arguments["path"]))

        if name == "sheet_sums":
            return tool_result(sheet_sums(arguments["path"]))

        if name == "copy_offer_rates":
            passed = arguments.get("passed") or []
            if isinstance(passed, str):
                passed = [passed]
            saved = copy_offer_rates(
                arguments["path"],
                arguments["offer"],
                arguments["participant"],
                passed=list(passed),
            )
            return tool_result(_with_audit(saved, arguments, context))

        if name == "copy_xlsx":
            saved = copy_xlsx(arguments["source"], arguments["path"])
            return tool_result(_with_audit(saved, arguments, context))

        if name == "list_bid_forms":
            number = arguments.get("form_number")
            return tool_result(list_bid_forms(arguments["path"], form_number=int(number) if number is not None else None))

        if name == "drop_sheets":
            names = arguments.get("names") or []
            if isinstance(names, str):
                names = [names]
            saved = drop_sheets(arguments["path"], list(names))
            return tool_result(_with_audit(saved, arguments, context))

        if name == "read_embedded_xlsx":
            return tool_result(
                read_embedded_xlsx(
                    arguments["path"],
                    index=int(arguments.get("index") or 0),
                    sheet=str(arguments.get("sheet") or ""),
                    start_row=int(arguments.get("start_row") or 1),
                    max_rows=int(arguments.get("max_rows") or 40),
                    max_cols=int(arguments.get("max_cols") or 12),
                    max_cell_chars=int(arguments.get("max_cell_chars") or 1200),
                )
            )

        if name == "write_xlsx":
            saved = write_xlsx(arguments["path"], arguments.get("sheets") or [])
            return tool_result(_with_audit(saved, arguments, context))

        if name == "upsert_sheet":
            spec = arguments.get("sheet") or {}
            source = arguments.get("requirement_source")
            if source is not None:
                docs = (context or {}).get("docs")
                if not docs or not isinstance(source, dict) or not isinstance(spec, dict):
                    raise InputError("Перенос требований доступен из текущей папки документации.")
                title = str(spec.get("name") or "").casefold()
                if not any(token in title for token in ("блок-фактор", "бф_", "квалификац", "общие требования")):
                    raise InputError("Перенос требований разрешён на листах оценки соответствия.")
                source_path = _resolved_path(str(source.get("path") or ""))
                if not _under_any(source_path, [_resolved_path(docs)]) or not source_path.is_file():
                    raise InputError("Файл требований должен находиться в текущей папке документации.")
                spec = bind_requirement_rows(spec, source_path, str(source.get("sheet") or ""), int(source.get("column") or 0))
            saved = upsert_sheet(arguments["path"], spec, source_bound=source is not None)
            return tool_result(_with_audit(saved, arguments, context))

        if name == "patch_sheet_cells":
            saved = patch_sheet_cells(
                arguments["path"], arguments["sheet"], arguments["cells"], append_headers=arguments.get("append_headers"),
            )
            return tool_result(_with_audit(saved, arguments, context))

        if name == "audit_svod":
            docs = arguments.get("docs") or (context or {}).get("docs")
            bids = arguments.get("bids") or (context or {}).get("bids")
            return tool_result(audit_workbook(
                arguments["path"], docs=docs, bids=bids, require_assessment=bool((context or {}).get("require_assessment")),
            ))

        if name == "complete_svod_review":
            return tool_result(_complete_svod_review(arguments, context))

        if name == "audit_procedure_report":
            proc = normalize_procedure(arguments["procedure"])
            data = _load_analysis(proc)
            if data is None:
                return json.dumps(
                    {"error": "Отчёт ещё не готов", "procedure": proc},
                    ensure_ascii=False,
                )
            report = audit_analysis(data)
            report["report_url"] = f"{site_base_url()}/report/{proc}"
            return json.dumps(report, ensure_ascii=False)

        return json.dumps({"error": f"Неизвестный инструмент: {name}"}, ensure_ascii=False)
    except InputError as exc:
        return json.dumps({"error": str(exc)}, ensure_ascii=False)
    except Exception as exc:
        return json.dumps({"error": f"{type(exc).__name__}: {exc}"}, ensure_ascii=False)
