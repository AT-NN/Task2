import os
import tkinter as tk
from tkinter import ttk, messagebox

try:
    from openpyxl import load_workbook
except ImportError:
    raise ImportError("Please install openpyxl: python -m pip install openpyxl")


def get_workbook_path():
    base_dir = os.path.dirname(os.path.abspath(__file__))
    return os.path.join(base_dir, "students.xlsx")


def load_sheet_names(path):
    if not os.path.exists(path):
        raise FileNotFoundError(f"Excel file not found: {path}")
    wb = load_workbook(filename=path, read_only=True, data_only=True)
    sheet_names = wb.sheetnames
    wb.close()
    return sheet_names


def load_students(path, sheet_name):
    wb = load_workbook(filename=path, read_only=True, data_only=True)
    if sheet_name not in wb.sheetnames:
        wb.close()
        return []
    ws = wb[sheet_name]
    students = []
    for row in ws.iter_rows(min_row=2, values_only=True):
        last_name = row[0] if row and len(row) > 0 else None
        first_name = row[1] if row and len(row) > 1 else None
        if last_name and first_name:
            students.append(f"{last_name} {first_name}")
    wb.close()
    return students


class StudentSelectorApp(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Student Selector")
        self.geometry("400x180")
        self.resizable(False, False)

        self.excel_path = get_workbook_path()
        self.sheet_names = []

        self.create_widgets()
        self.load_grupa_options()

    def create_widgets(self):
        frame = ttk.Frame(self, padding=16)
        frame.pack(fill=tk.BOTH, expand=True)

        ttk.Label(frame, text="Grupa:").grid(row=0, column=0, sticky=tk.W, pady=(0, 8))
        self.grupa_combo = ttk.Combobox(frame, state="readonly", width=32)
        self.grupa_combo.grid(row=0, column=1, sticky=tk.W, pady=(0, 8))
        self.grupa_combo.bind("<<ComboboxSelected>>", self.on_grupa_selected)

        ttk.Label(frame, text="Students:").grid(row=1, column=0, sticky=tk.W, pady=(8, 8))
        self.students_combo = ttk.Combobox(frame, state="readonly", width=32)
        self.students_combo.grid(row=1, column=1, sticky=tk.W, pady=(8, 8))

        self.status_label = ttk.Label(frame, text="", foreground="gray")
        self.status_label.grid(row=2, column=0, columnspan=2, sticky=tk.W, pady=(8, 0))

    def load_grupa_options(self):
        try:
            self.sheet_names = load_sheet_names(self.excel_path)
        except Exception as exc:
            messagebox.showerror("Error", str(exc))
            self.destroy()
            return

        self.grupa_combo["values"] = self.sheet_names
        if self.sheet_names:
            self.grupa_combo.current(0)
            self.on_grupa_selected()

    def on_grupa_selected(self, event=None):
        sheet_name = self.grupa_combo.get()
        if not sheet_name:
            return

        students = load_students(self.excel_path, sheet_name)
        self.students_combo["values"] = students
        self.students_combo.set("")
        self.status_label.config(text=f"Loaded {len(students)} students from '{sheet_name}'")


if __name__ == "__main__":
    app = StudentSelectorApp()
    app.mainloop()
