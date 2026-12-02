import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

from docx import Document
from openpyxl import Workbook, load_workbook

from generate_samples import generate_students, generate_tickets
from ticket_logic import HEADERS, Student, load_students, load_tickets, record_generation


class TicketLogicTests(unittest.TestCase):
    def setUp(self):
        self.temp_dir = tempfile.TemporaryDirectory()
        self.directory = Path(self.temp_dir.name)

    def tearDown(self):
        self.temp_dir.cleanup()

    def test_load_students_includes_empty_groups_and_skips_header(self):
        path = self.directory / "students.xlsx"
        workbook = Workbook()
        sheet = workbook.active
        sheet.title = "ТИ-235"
        sheet.append(("Фамилия", "Имя"))
        sheet.append(("Иванов", "Иван"))
        workbook.create_sheet("Пустая")
        workbook.save(path)

        groups = load_students(path)

        self.assertEqual(groups["ТИ-235"], [Student("Иванов", "Иван")])
        self.assertEqual(groups["Пустая"], [])

    def test_load_tickets_skips_invalid_sections(self):
        path = self.directory / "tickets.docx"
        document = Document()
        document.add_paragraph("Билет 1")
        document.add_paragraph("1. Первый вопрос")
        document.add_paragraph("2. Второй вопрос")
        document.add_paragraph("3. Третий вопрос")
        document.add_paragraph("Билет 2")
        document.add_paragraph("1. Только один вопрос")
        document.save(path)

        self.assertEqual(
            load_tickets(path),
            {1: ("Первый вопрос", "Второй вопрос", "Третий вопрос")},
        )

    def test_sample_generator_creates_requested_groups_and_tickets(self):
        students_path = self.directory / "students.xlsx"
        tickets_path = self.directory / "tickets.docx"

        generate_students(students_path)
        generate_tickets(tickets_path)

        groups = load_students(students_path)
        tickets = load_tickets(tickets_path)
        self.assertEqual(set(groups), {"ТИ-235", "ТИ-236", "Пустая группа"})
        self.assertEqual([len(groups[group]) for group in ("ТИ-235", "ТИ-236")], [5, 5])
        self.assertEqual(groups["Пустая группа"], [])
        self.assertEqual(len(tickets), 10)
        self.assertTrue(all(len(questions) == 3 for questions in tickets.values()))

    def test_new_student_gets_random_ticket_and_repeat_reuses_first(self):
        path = self.directory / "results.xlsx"
        tickets = {1: ("A", "B", "C"), 5: ("D", "E", "F")}
        student = Student("Иванов", "Иван")

        ticket, repeated = record_generation(path, "ТИ-235", student, tickets)
        self.assertIn(ticket, tickets)
        self.assertFalse(repeated)
        second_ticket, repeated = record_generation(path, "ТИ-235", student, tickets)

        self.assertEqual(second_ticket, ticket)
        self.assertTrue(repeated)
        _, repeated_in_other_group = record_generation(
            path, "ТИ-236", student, tickets
        )
        self.assertFalse(repeated_in_other_group)
        workbook = load_workbook(path, data_only=True)
        rows = list(workbook.active.iter_rows(values_only=True))
        workbook.close()
        self.assertEqual(rows[0], HEADERS)
        self.assertEqual(len(rows), 4)
        self.assertEqual([row[5] for row in rows[1:]], ["нет", "да", "нет"])
        self.assertEqual(rows[3][0], "ТИ-236")

    def test_locked_journal_save_does_not_add_a_partial_record(self):
        path = self.directory / "results.xlsx"
        tickets = {1: ("A", "B", "C")}
        student = Student("Иванов", "Иван")
        record_generation(path, "ТИ-235", student, tickets)

        with patch("ticket_logic.os.replace", side_effect=PermissionError("locked")):
            with self.assertRaises(PermissionError):
                record_generation(path, "ТИ-235", student, tickets)

        workbook = load_workbook(path, data_only=True)
        rows = list(workbook.active.iter_rows(values_only=True))
        workbook.close()
        self.assertEqual(len(rows), 2)


if __name__ == "__main__":
    unittest.main()
