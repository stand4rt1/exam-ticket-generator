"""Business logic for loading exam tickets and recording generations."""

import logging
import os
import random
import re
import tempfile
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
from typing import Dict, List, Optional, Tuple

from docx import Document
from openpyxl import Workbook, load_workbook


LOGGER = logging.getLogger(__name__)
HEADERS = ("Группа", "Фамилия", "Имя", "Номер билета", "Дата и время", "Повтор")


@dataclass(frozen=True)
class Student:
    last_name: str
    first_name: str


def _cell_text(value: object) -> str:
    return "" if value is None else str(value).strip()


def load_students(path: Path) -> Dict[str, List[Student]]:
    """Load students from every worksheet; columns A and B hold their names."""
    workbook = load_workbook(path, read_only=True, data_only=True)
    try:
        groups: Dict[str, List[Student]] = {}
        for sheet in workbook.worksheets:
            students = []
            for row_number, row in enumerate(
                sheet.iter_rows(min_row=2, min_col=1, max_col=2, values_only=True),
                start=2,
            ):
                last_name, first_name = (_cell_text(value) for value in row)
                if not last_name and not first_name:
                    continue
                if not last_name or not first_name:
                    LOGGER.warning(
                        "Пропущена неполная запись студента: лист %r, строка %d",
                        sheet.title,
                        row_number,
                    )
                    continue
                students.append(Student(last_name, first_name))
            groups[sheet.title] = students
        return groups
    finally:
        workbook.close()


def load_tickets(path: Path) -> Dict[int, Tuple[str, str, str]]:
    """Load valid tickets and log malformed or incomplete ticket definitions."""
    document = Document(path)
    heading_pattern = re.compile(r"^Билет\s+(\d+)\s*$", re.IGNORECASE)
    question_pattern = re.compile(r"^\s*(\d+)[.)]\s*(.*?)\s*$")
    sections = []
    current_number: Optional[int] = None
    current_questions = []

    def finish_section() -> None:
        if current_number is not None:
            sections.append((current_number, list(current_questions)))

    for paragraph in document.paragraphs:
        text = paragraph.text.strip()
        match = heading_pattern.fullmatch(text)
        if match:
            finish_section()
            current_number = int(match.group(1))
            current_questions = []
            continue

        if text.lower().startswith("билет"):
            finish_section()
            current_number = None
            current_questions = []
            LOGGER.warning("Пропущен заголовок билета неправильного формата: %r", text)
            continue

        if current_number is not None:
            question = question_pattern.fullmatch(text)
            if question:
                current_questions.append((int(question.group(1)), question.group(2)))

    finish_section()

    ticket_counts = {}
    for number, _ in sections:
        ticket_counts[number] = ticket_counts.get(number, 0) + 1

    tickets: Dict[int, Tuple[str, str, str]] = {}
    for number, questions in sections:
        if ticket_counts[number] > 1:
            LOGGER.warning("Пропущен билет %d: номер встречается несколько раз", number)
            continue
        if (
            len(questions) != 3
            or {question_number for question_number, _ in questions} != {1, 2, 3}
            or any(not question_text for _, question_text in questions)
        ):
            LOGGER.warning(
                "Пропущен билет %d: требуется ровно три непустых вопроса с номерами 1, 2 и 3",
                number,
            )
            continue
        ordered = tuple(
            question_text
            for _, question_text in sorted(questions, key=lambda item: item[0])
        )
        tickets[number] = ordered
    return tickets


def initialize_journal(path: Path) -> None:
    """Create the journal with the required header if it does not exist."""
    if path.exists():
        return
    workbook = Workbook()
    worksheet = workbook.active
    worksheet.append(HEADERS)
    workbook.save(path)


def record_generation(
    path: Path,
    group: str,
    student: Student,
    tickets: Dict[int, Tuple[str, str, str]],
) -> Tuple[int, bool]:
    """Append one journal entry; return its ticket number and repeat status."""
    if not tickets:
        raise ValueError("Нет корректных билетов для генерации.")

    initialize_journal(path)
    workbook = load_workbook(path)
    try:
        worksheet = workbook.active
        if worksheet.max_row == 1 and all(
            worksheet.cell(row=1, column=column).value is None
            for column in range(1, len(HEADERS) + 1)
        ):
            for column, header in enumerate(HEADERS, start=1):
                worksheet.cell(row=1, column=column, value=header)
        elif tuple(
            worksheet.cell(row=1, column=column).value
            for column in range(1, len(HEADERS) + 1)
        ) != HEADERS:
            raise ValueError("В results.xlsx отсутствуют ожидаемые заголовки журнала.")

        first_ticket = None
        for row in worksheet.iter_rows(min_row=2, values_only=True):
            if (
                _cell_text(row[0]) == group
                and _cell_text(row[1]) == student.last_name
                and _cell_text(row[2]) == student.first_name
            ):
                first_ticket = row[3]
                break

        repeated = first_ticket is not None
        if repeated:
            try:
                ticket_number = int(first_ticket)
            except (TypeError, ValueError) as error:
                raise ValueError(
                    "В журнале указан некорректный номер билета для этого студента."
                ) from error
            if ticket_number not in tickets:
                raise ValueError(
                    "Билет из первой записи студента отсутствует среди корректных билетов."
                )
        else:
            ticket_number = random.choice(list(tickets))

        worksheet.append(
            [
                group,
                student.last_name,
                student.first_name,
                ticket_number,
                datetime.now(),
                "да" if repeated else "нет",
            ]
        )
        worksheet.cell(row=worksheet.max_row, column=5).number_format = "yyyy-mm-dd hh:mm:ss"

        file_descriptor, temporary_name = tempfile.mkstemp(
            prefix=path.stem + "_",
            suffix=path.suffix,
            dir=str(path.parent),
        )
        os.close(file_descriptor)
        try:
            workbook.save(temporary_name)
            os.replace(temporary_name, path)
        finally:
            if os.path.exists(temporary_name):
                os.remove(temporary_name)
        return ticket_number, repeated
    finally:
        workbook.close()
