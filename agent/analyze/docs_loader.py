from __future__ import annotations

from pathlib import Path

from agent.analyze.appendix2 import load_block_factors
from agent.analyze.documentation import parse_documentation
from agent.analyze.models import DocsInfo
from agent.extract.readers import read_tree
def _join_files(files: list) -> tuple[str, list, list[str]]:
    texts: list[str] = []
    tables: list = []
    warnings: list[str] = []
    for item in files:
        if item.text:
            texts.append(item.text)
        tables.extend(item.tables)
        warnings.extend(item.warnings)
    return "\n".join(texts), tables, warnings


def load_procedure_docs(docs_root: Path) -> tuple[DocsInfo, list[str], int, Path | None]:
    """Парсинг документации и блок-факторов только из Приложения 2."""
    doc_files = read_tree(docs_root)
    doc_text, doc_tables, doc_warnings = _join_files(doc_files)
    docs = parse_documentation(doc_text, doc_tables)
    docs.warnings.extend(doc_warnings)
    bf_path, bf_factors = load_block_factors(docs_root)
    if bf_factors:
        docs.factors = bf_factors
        docs.warnings.append(
            f"Блок-факторы загружены только из Приложения 2: {bf_path.name if bf_path else '—'}."
        )
    return docs, doc_warnings, len(doc_files), bf_path
