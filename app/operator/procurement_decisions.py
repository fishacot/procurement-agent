"""Questions that require a procurement officer's answer before release."""
from __future__ import annotations

import uuid

from openpyxl import load_workbook


QUESTION_FIELDS = ("participant", "lot", "question", "source")
DECISION_TOOL = {
    "type": "function",
    "function": {
        "name": "request_procurement_decisions",
        "description": "Сохрани существующий Excel-черновик и останови разбор для ответов закупщика.",
        "parameters": {
            "type": "object",
            "properties": {
                "questions": {
                    "type": "array", "minItems": 1, "maxItems": 10,
                    "items": {
                        "type": "object",
                        "properties": {key: {"type": "string"} for key in QUESTION_FIELDS},
                        "required": list(QUESTION_FIELDS),
                        "additionalProperties": False,
                    },
                },
            },
            "required": ["questions"],
            "additionalProperties": False,
        },
    },
}


def new_questions(raw, previous: list[dict]) -> list[dict]:
    if not isinstance(raw, list) or not 1 <= len(raw) <= 10 or len(previous) + len(raw) > 60:
        raise ValueError("Передай от 1 до 10 вопросов за раз, максимум 60 на закупку.")
    questions = []
    seen = {tuple(question[key].casefold() for key in QUESTION_FIELDS) for question in previous}
    for item in raw:
        if not isinstance(item, dict):
            raise ValueError("Вопрос должен быть объектом.")
        values = {key: item.get(key) for key in QUESTION_FIELDS}
        if any(not isinstance(value, str) or not value.strip() or len(value) > 400 for value in values.values()):
            raise ValueError("Заполни участника, лот, вопрос и источник. Для общего поля используй «—».")
        clean = {key: value.strip() for key, value in values.items()}
        key = tuple(clean[field].casefold() for field in QUESTION_FIELDS)
        if key in seen:
            raise ValueError("Этот вопрос уже был задан. Используй сохранённый ответ закупщика.")
        seen.add(key)
        questions.append({"id": uuid.uuid4().hex[:12], **clean})
    return questions


def accept_answers(questions: list[dict], raw) -> list[dict]:
    """Only explicit answers posted by the owner may close a batch."""
    expected = {item["id"] for item in questions}
    if not expected or not isinstance(raw, dict) or set(raw) != expected:
        raise ValueError("Ответьте на все вопросы текущего черновика одним сообщением.")
    if any(not isinstance(value, str) or not 1 <= len(value.strip()) <= 500 for value in raw.values()):
        raise ValueError("Каждый ответ должен содержать от 1 до 500 символов.")
    return [{**question, "answer": raw[question["id"]].strip()} for question in questions]


def unapplied_answers(path: str | None, answers: list[dict]) -> list[str]:
    if not answers or not path:
        return [item["id"] for item in answers]
    book = load_workbook(path, read_only=True, data_only=True)
    try:
        if "Вопросы закупщику" not in book.sheetnames:
            return [item["id"] for item in answers]
        rows = book["Вопросы закупщику"].iter_rows(max_col=3, values_only=True)
        if next(rows, ()) != ("ID", "Ответ закупщика", "Что изменено"):
            return [item["id"] for item in answers]
        recorded = {}
        duplicates = set()
        for key, answer, effect in rows:
            if not isinstance(key, str):
                continue
            if key in recorded:
                duplicates.add(key)
            recorded[key] = (answer, effect)
        return [
            item["id"] for item in answers
            if item["id"] in duplicates or recorded.get(item["id"], (None, None))[0] != item["answer"]
            or not str(recorded.get(item["id"], (None, None))[1] or "").strip()
        ]
    finally:
        book.close()
