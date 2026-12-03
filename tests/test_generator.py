import io
import sys
from datetime import datetime
from pathlib import Path

import pytest
from docx import Document
from fastapi import HTTPException

# Ensure the repository root is importable in GitHub Actions and local pytest runs.
sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

import main


def sample_plan():
    blocks = []
    for day in main.DAYS:
        blocks.append(f"ДЕНЬ: {day} — 02.11.2026")
        for section in main.SECTIONS:
            blocks.append(section + ":")
            blocks.append("- Проверяемое содержание для этого раздела.")
    return "\n".join(blocks)


def test_extract_text_reads_docx_paragraphs_and_tables():
    doc = Document()
    doc.add_paragraph("Тема недели: Осень")
    table = doc.add_table(rows=1, cols=2)
    table.cell(0, 0).text = "Утро"
    table.cell(0, 1).text = "Наблюдение"
    buffer = io.BytesIO()
    doc.save(buffer)

    result = main.extract_text("template.docx", buffer.getvalue())

    assert "Тема недели: Осень" in result
    assert "Утро | Наблюдение" in result


def test_extract_text_reads_utf8_txt():
    assert main.extract_text("notes.txt", "Перспективный план".encode()) == "Перспективный план"


def test_extract_text_rejects_unsupported_extension():
    with pytest.raises(ValueError, match="Поддерживаются"):
        main.extract_text("template.pages", b"not a supported file")


def test_generated_word_contains_five_days_and_all_sections():
    output = main.build_word_document(
        "Старшая группа",
        "Осень",
        datetime(2026, 11, 2),
        sample_plan(),
    )
    doc = Document(output)
    text = "\n".join(p.text for p in doc.paragraphs)

    assert "КАЛЕНДАРНО-ТЕМАТИЧЕСКИЙ ПЛАН" in text
    for day in main.DAYS:
        assert day in text
    for section in main.SECTIONS:
        assert section in text
    assert "Проверяемое содержание" in text


def test_generated_word_rejects_response_without_any_day():
    with pytest.raises(HTTPException, match="Не удалось распознать структуру плана"):
        main.build_word_document(
            "Средняя группа",
            "Зима",
            datetime(2026, 11, 2),
            "Ответ без структуры дней.",
        )
