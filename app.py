"""Tkinter desktop application for generating exam tickets."""

import logging
from pathlib import Path
import tkinter as tk
from tkinter import messagebox, ttk
from zipfile import BadZipFile

from docx.opc.exceptions import PackageNotFoundError
from openpyxl.utils.exceptions import InvalidFileException
from ticket_logic import (
    Student,
    initialize_journal,
    load_students,
    load_tickets,
    record_generation,
)


BASE_DIR = Path(__file__).resolve().parent
STUDENTS_FILE = BASE_DIR / "students.xlsx"
TICKETS_FILE = BASE_DIR / "tickets.docx"
RESULTS_FILE = BASE_DIR / "results.xlsx"


class TicketGeneratorApp:
    def __init__(self, root: tk.Tk) -> None:
        self.root = root
        self.root.title("Генератор экзаменационных билетов")
        self.root.resizable(False, False)
        self.groups = {}
        self.tickets = {}

        try:
            initialize_journal(RESULTS_FILE)
            self.groups = load_students(STUDENTS_FILE)
            self.tickets = load_tickets(TICKETS_FILE)
        except (
            OSError,
            ValueError,
            BadZipFile,
            InvalidFileException,
            PackageNotFoundError,
        ) as error:
            messagebox.showerror(
                "Ошибка запуска",
                "Не удалось загрузить необходимые файлы или создать журнал:\n"
                f"{error}",
                parent=root,
            )
            root.destroy()
            return

        self._create_widgets()
        if not self.tickets:
            self.status.configure(text="Нет корректных билетов. Проверьте tickets.docx.")
            messagebox.showwarning(
                "Нет билетов",
                "В tickets.docx не найдено ни одного корректного билета.",
                parent=root,
            )

    def _create_widgets(self) -> None:
        frame = ttk.Frame(self.root, padding=16)
        frame.grid(row=0, column=0, sticky="nsew")

        ttk.Label(frame, text="Группа:").grid(row=0, column=0, sticky="w", pady=5)
        self.group_box = ttk.Combobox(
            frame,
            state="readonly",
            values=list(self.groups),
            width=30,
        )
        self.group_box.grid(row=0, column=1, padx=(12, 0), pady=5)
        self.group_box.bind("<<ComboboxSelected>>", self._on_group_selected)

        ttk.Label(frame, text="Студент:").grid(row=1, column=0, sticky="w", pady=5)
        self.student_box = ttk.Combobox(frame, state="readonly", values=(), width=30)
        self.student_box.grid(row=1, column=1, padx=(12, 0), pady=5)
        self.student_box.bind("<<ComboboxSelected>>", self._update_generate_state)

        self.generate_button = ttk.Button(
            frame,
            text="Сгенерировать билет",
            command=self._generate_ticket,
            state="disabled",
        )
        self.generate_button.grid(row=2, column=0, columnspan=2, pady=(12, 6))

        self.status = ttk.Label(frame, text="", wraplength=320)
        self.status.grid(row=3, column=0, columnspan=2, sticky="w")

    def _on_group_selected(self, _event=None) -> None:
        group = self.group_box.get()
        students = self.groups.get(group, [])
        self.student_box.set("")
        self.student_box["values"] = [
            f"{student.last_name} {student.first_name}" for student in students
        ]
        self.status.configure(
            text="В выбранной группе нет студентов." if not students else ""
        )
        self._update_generate_state()

    def _selected_student(self) -> Student:
        group = self.group_box.get()
        selected = self.student_box.get()
        for student in self.groups.get(group, []):
            if f"{student.last_name} {student.first_name}" == selected:
                return student
        raise ValueError("Выберите группу и студента из списка.")

    def _update_generate_state(self, _event=None) -> None:
        valid_group = self.group_box.get() in self.groups
        valid_student = False
        if valid_group and self.student_box.get():
            try:
                self._selected_student()
                valid_student = True
            except ValueError:
                pass
        enabled = valid_group and valid_student and bool(self.tickets)
        self.generate_button.configure(state="normal" if enabled else "disabled")

    def _generate_ticket(self) -> None:
        try:
            student = self._selected_student()
        except ValueError as error:
            messagebox.showwarning("Выбор студента", str(error), parent=self.root)
            return

        while True:
            try:
                ticket_number, repeated = record_generation(
                    RESULTS_FILE,
                    self.group_box.get(),
                    student,
                    self.tickets,
                )
                break
            except PermissionError:
                retry = messagebox.askretrycancel(
                    "Файл занят",
                    "Не удалось сохранить results.xlsx. Закройте файл в Excel "
                    "и нажмите «Повторить».",
                    parent=self.root,
                )
                if not retry:
                    return
            except (OSError, ValueError) as error:
                messagebox.showerror(
                    "Ошибка генерации",
                    f"Не удалось сохранить запись:\n{error}",
                    parent=self.root,
                )
                return

        self._show_result(ticket_number, repeated)

    def _show_result(self, ticket_number: int, repeated: bool) -> None:
        result = tk.Toplevel(self.root)
        result.title(f"Билет {ticket_number}")
        result.resizable(False, False)
        result.bind("<Escape>", lambda _event: result.destroy())

        frame = ttk.Frame(result, padding=16)
        frame.pack(fill="both", expand=True)
        ttk.Label(
            frame,
            text=f"Билет № {ticket_number}",
            font=("", 14, "bold"),
        ).pack(anchor="w", pady=(0, 10))
        for index, question in enumerate(self.tickets[ticket_number], start=1):
            ttk.Label(
                frame,
                text=f"{index}. {question}",
                wraplength=460,
                justify="left",
            ).pack(anchor="w", pady=4)
        if repeated:
            ttk.Label(frame, text="Для студента используется его первый билет.").pack(
                anchor="w", pady=(8, 0)
            )


def main() -> None:
    logging.basicConfig(level=logging.WARNING, format="%(levelname)s: %(message)s")
    root = tk.Tk()
    TicketGeneratorApp(root)
    if root.winfo_exists():
        root.mainloop()


if __name__ == "__main__":
    main()
