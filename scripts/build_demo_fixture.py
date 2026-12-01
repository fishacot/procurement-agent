"""Собирает демо-закупку COM99999999001 для теста сайта и оператора."""
from __future__ import annotations

import os
import zipfile
from pathlib import Path

from openpyxl import Workbook

ROOT = Path(__file__).resolve().parent.parent
import sys

if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

from app.env_loader import load_dotenv

if os.environ.get("PROCUREMENT_LOAD_DOTENV", "1") != "0":
    load_dotenv()

from app.config import DATA_ROOT

PROCEDURE = "COM99999999001"
FIXTURE = DATA_ROOT / "fixtures" / PROCEDURE
INBOX = DATA_ROOT / "inbox" / PROCEDURE
NMC = "1 500 000,00"

APPLICATION = """
{company}
Заявка на закупку (демо-набор для теста Procurement Agent).

Участник подтверждает согласие с формой договора, приложенной к документации.
Согласие на поставку товаров в полном соответствии с условиями технического задания.
Готовность работать на условиях 100% постоплаты.
Участник не является иностранным агентом и не привлекает иностранных агентов.
Сведения об участнике отсутствуют в реестре недобросовестных поставщиков по 44-ФЗ и 223-ФЗ.
Не проводится процедура ликвидации. Имущество участника не находится под арестом.
""".strip()

KP_CSV = "Наименование;Количество;Сумма без НДС;Сумма НДС;Цена с НДС\nДемо-позиция;1;{net};{tax};{gross}\n"

DOCS_TXT = f"""
Предмет закупки: демонстрационная закупка канцелярских наборов для теста агента.

Начальная (максимальная) цена договора: {NMC} руб. с НДС.

Состав заявки участника:
- Форма №1 «Заявка на закупку»
- Форма №13 «Декларация о соответствии»
- Коммерческое предложение (форма 3)
""".strip()


def _write_appendix2(path: Path) -> None:
    book = Workbook()
    general = book.active
    general.title = "Общие"
    headings = ["Наименование", "Блок-фактор", "Подтверждающие документы"]
    general.append(headings)
    general.append(["Общие требования", "Согласие на поставку по ТЗ", "Форма №1"])
    general.append(["Общие требования", "Отсутствие процедуры ликвидации", "Форма №13"])
    qualification = book.create_sheet("Квалификационные требования")
    qualification.append(headings)
    qualification.append(["Квалификация", "Готовность работать на условиях 100% постоплаты", "Форма №1"])
    path.parent.mkdir(parents=True, exist_ok=True)
    book.save(path)
    book.close()


def _participant_tree(bids_root: Path, slot: str, etp_folder: str, net: int, company: str, name: str) -> None:
    outer = bids_root / slot
    inner = outer / etp_folder / "Документы_заявки"
    inner.mkdir(parents=True, exist_ok=True)
    application = APPLICATION.format(company=company)
    (inner / "Форма_1_-_Заявка_на_закупку.txt").write_text(application, encoding="utf-8")
    (inner / "Форма_13_-_Декларация.txt").write_text(application, encoding="utf-8")
    tax = net // 5
    (inner / "Коммерческое_предложение.csv").write_text(
        KP_CSV.format(net=net, tax=tax, gross=net + tax),
        encoding="utf-8",
    )
    (inner / f"заявка_{name}.txt").write_text(application, encoding="utf-8")


def _copy_tree(src: Path, dest: Path) -> None:
    import shutil

    shutil.copytree(src, dest, dirs_exist_ok=True)


def build() -> dict[str, str]:
    docs = FIXTURE / "docs"
    bids = FIXTURE / "bids"
    docs.mkdir(parents=True, exist_ok=True)
    bids.mkdir(parents=True, exist_ok=True)

    (docs / "Закупочная_документация_демо.txt").write_text(DOCS_TXT, encoding="utf-8")
    _write_appendix2(docs / "Приложение_2_-_Блок-факторы_демо.xlsx")

    _participant_tree(
        bids,
        "Участник 1",
        "Участник1_ООО__ДЕМО_ПОСТАВЩИК__01012026_10-00",
        900_000,
        "ООО «Демо Поставщик»",
        "demo1",
    )
    _participant_tree(
        bids,
        "Участник 2",
        "Участник2_ООО__ДЕМО_КОНКУРЕНТ__01012026_11-30",
        1_000_000,
        "ООО «Демо Конкурент»",
        "demo2",
    )

    zip_path = FIXTURE / "bids_etp_demo.zip"
    with zipfile.ZipFile(zip_path, "w", zipfile.ZIP_DEFLATED) as zf:
        for path in bids.rglob("*"):
            if path.is_file():
                arc = path.relative_to(bids).as_posix()
                zf.write(path, arc)

    inbox_docs = INBOX / "docs"
    inbox_bids = INBOX / "bids"
    _copy_tree(docs, inbox_docs)
    _copy_tree(bids, inbox_bids)

    return {
        "procedure": PROCEDURE,
        "fixture_docs": str(docs.resolve()),
        "fixture_bids": str(bids.resolve()),
        "inbox_docs": str(inbox_docs.resolve()),
        "inbox_bids": str(inbox_bids.resolve()),
        "bids_zip": str(zip_path.resolve()),
    }


def main() -> None:
    info = build()
    print(f"Демо-закупка {info['procedure']} готова.")
    for key, value in info.items():
        if key != "procedure":
            print(f"  {key}: {value}")


if __name__ == "__main__":
    main()
