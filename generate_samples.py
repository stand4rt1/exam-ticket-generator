"""Generate sample Excel students and Word ticket files for the application."""

from pathlib import Path

from docx import Document
from openpyxl import Workbook


BASE_DIR = Path(__file__).resolve().parent

SAMPLE_GROUPS = {
    "ТИ-235": [
        ("Иванов", "Иван"),
        ("Петрова", "Анна"),
        ("Сидоров", "Максим"),
        ("Кузнецова", "Мария"),
        ("Смирнов", "Дмитрий"),
    ],
    "ТИ-236": [
        ("Васильев", "Алексей"),
        ("Попова", "Елена"),
        ("Морозов", "Артём"),
        ("Волкова", "Ольга"),
        ("Фёдоров", "Никита"),
    ],
    "Пустая группа": [],
}


def generate_students(path: Path = BASE_DIR / "students.xlsx") -> None:
    workbook = Workbook()
    first_sheet = workbook.active
    first_sheet.title = "ТИ-235"
    for group_name, students in SAMPLE_GROUPS.items():
        worksheet = first_sheet if group_name == "ТИ-235" else workbook.create_sheet(group_name)
        worksheet.append(("Фамилия", "Имя"))
        for last_name, first_name in students:
            worksheet.append((last_name, first_name))
    workbook.save(path)


def generate_tickets(path: Path = BASE_DIR / "tickets.docx") -> None:
    document = Document()
    for ticket_number in range(1, 11):
        if ticket_number > 1:
            document.add_paragraph()
        document.add_heading(f"Билет {ticket_number}", level=2)
        for question_number in range(1, 4):
            document.add_paragraph(
                f"{question_number}. Вопрос {question_number} по теме "
                f"«Раздел {ticket_number}»."
            )
    document.save(path)


if __name__ == "__main__":
    generate_students()
    generate_tickets()
    print("Созданы students.xlsx и tickets.docx.")
