import tkinter as tk
from tkinter import ttk, messagebox, filedialog
import calendar
from datetime import date
import json
import os
import uuid
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side

DATA_FILE = "timesheet_data.json"
DEFAULT_HOURS = 8

WORK_CODES = {
    "Я": "Явка (рабочий день)",
    "В": "Выходной",
    "О": "Отпуск",
    "Б": "Больничный",
    "К": "Командировка",
    "У": "Учебный отпуск",
    "П": "Прогул",
    "Р": "Отпуск по беременности",
    "Д": "Отпуск по уходу за ребёнком",
}

# ============ ТЕМЫ ОФОРМЛЕНИЯ ============
THEMES = {
    "Классическая": {
        "bg": "#f0f0f0", "header_bg": "#d9e2f3", "weekend_bg": "#fce4d6",
        "weekend_entry": "#fdf2e9", "org_bg": "#e2efda", "chief_bg": "#fce4d6",
        "object_bg": "#fff2cc", "title_bg": "#d9e2f3", "legend_bg": "#ffffff",
        "text": "#000000", "accent": "#2f5597", "tab_bg": "#ffffff",
    },
    "Светлая": {
        "bg": "#ffffff", "header_bg": "#e8eaf6", "weekend_bg": "#ffe0e0",
        "weekend_entry": "#fff5f5", "org_bg": "#e8f5e9", "chief_bg": "#fce4ec",
        "object_bg": "#fffde7", "title_bg": "#e3f2fd", "legend_bg": "#fafafa",
        "text": "#212121", "accent": "#1976d2", "tab_bg": "#ffffff",
    },
    "Тёмная": {
        "bg": "#2b2b2b", "header_bg": "#3c3f41", "weekend_bg": "#4a3535",
        "weekend_entry": "#5a4040", "org_bg": "#2f4f3f", "chief_bg": "#4a3540",
        "object_bg": "#4a4428", "title_bg": "#37474f", "legend_bg": "#2b2b2b",
        "text": "#ffffff", "accent": "#64b5f6", "tab_bg": "#3c3f41",
    },
    "Синяя": {
        "bg": "#eaf2fb", "header_bg": "#bbdefb", "weekend_bg": "#ffccbc",
        "weekend_entry": "#ffe0d6", "org_bg": "#c8e6c9", "chief_bg": "#ffcdd2",
        "object_bg": "#fff9c4", "title_bg": "#90caf9", "legend_bg": "#f5f9ff",
        "text": "#0d47a1", "accent": "#1565c0", "tab_bg": "#e3f2fd",
    },
    "Зелёная": {
        "bg": "#eef7ee", "header_bg": "#c8e6c9", "weekend_bg": "#ffe0b2",
        "weekend_entry": "#fff3e0", "org_bg": "#a5d6a7", "chief_bg": "#ffccbc",
        "object_bg": "#f0f4c3", "title_bg": "#a5d6a7", "legend_bg": "#f1f8e9",
        "text": "#1b5e20", "accent": "#2e7d32", "tab_bg": "#e8f5e9",
    },
    "Тёплая (беж)": {
        "bg": "#faf5ef", "header_bg": "#e8dcc8", "weekend_bg": "#f5d6c6",
        "weekend_entry": "#fce8dc", "org_bg": "#dcedc8", "chief_bg": "#ffe0b2",
        "object_bg": "#fff8e1", "title_bg": "#e8dcc8", "legend_bg": "#fdf8f0",
        "text": "#4e342e", "accent": "#8d6e63", "tab_bg": "#faf5ef",
    },
}


class TimesheetApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Табель учёта рабочего времени (основной + вредные условия)")
        self.root.geometry("1360x860")

        self.year = date.today().year
        self.month = date.today().month
        self.object_name = ""
        self.org_name = ""
        self.chief_engineer = ""
        self.theme_name = "Классическая"

        # Справочник сотрудников: [{"id":..., "name":..., "grade":..., "profession":...}]
        self.staff_directory = []
        # Табель: [{"staff_id":..., "days":{}, "harm_days":{}}]
        self.employees = []

        self.load_data()
        self.build_menu()
        self.build_ui()
        self.apply_theme()
        self.refresh_table()
        self.refresh_directory_view()

        self.root.protocol("WM_DELETE_WINDOW", self.on_close)

    def on_close(self):
        self.save_data(silent=True)
        self.root.destroy()

    # ---------- Загрузка / сохранение ----------
    def load_data(self):
        if not os.path.exists(DATA_FILE):
            return
        try:
            with open(DATA_FILE, "r", encoding="utf-8") as f:
                data = json.load(f)
            self.year = data.get("year", self.year)
            self.month = data.get("month", self.month)
            self.object_name = data.get("object_name", "")
            self.org_name = data.get("org_name", "")
            self.chief_engineer = data.get("chief_engineer", "")
            self.theme_name = data.get("theme_name", "Классическая")
            if self.theme_name not in THEMES:
                self.theme_name = "Классическая"
            self.staff_directory = data.get("staff_directory", [])

            raw_employees = data.get("employees", [])
            self.employees = []
            for e in raw_employees:
                # Совместимость со старой версией (когда в записи были name/position)
                if "staff_id" not in e:
                    sid = str(uuid.uuid4())
                    self.staff_directory.append({
                        "id": sid,
                        "name": e.get("name", ""),
                        "grade": "",
                        "profession": e.get("position", ""),
                    })
                    e = {"staff_id": sid, "days": e.get("days", {}), "harm_days": e.get("harm_days", {})}
                e.setdefault("days", {})
                e.setdefault("harm_days", {})
                self.employees.append(e)
        except Exception:
            pass

    def save_data(self, silent=False):
        data = {
            "employees": self.employees,
            "staff_directory": self.staff_directory,
            "year": self.year,
            "month": self.month,
            "object_name": self.object_name,
            "org_name": self.org_name,
            "chief_engineer": self.chief_engineer,
            "theme_name": self.theme_name,
        }
        with open(DATA_FILE, "w", encoding="utf-8") as f:
            json.dump(data, f, ensure_ascii=False, indent=2)
        if not silent:
            messagebox.showinfo("Сохранение", "Данные сохранены.")

    # ---------- Поиск по справочнику ----------
    def get_staff_by_id(self, sid):
        for s in self.staff_directory:
            if s["id"] == sid:
                return s
        return None

    def employee_label(self, emp):
        s = self.get_staff_by_id(emp.get("staff_id"))
        if not s:
            return "— (удалён из справочника)"
        parts = [s.get("name", "")]
        if s.get("grade"):
            parts.append(f"разряд {s['grade']}")
        if s.get("profession"):
            parts.append(s["profession"])
        return ", ".join(parts)

    # ---------- Меню ----------
    def build_menu(self):
        menubar = tk.Menu(self.root)
        settings_menu = tk.Menu(menubar, tearoff=0)
        theme_menu = tk.Menu(settings_menu, tearoff=0)
        self.theme_var = tk.StringVar(value=self.theme_name)
        for theme_name in THEMES.keys():
            theme_menu.add_radiobutton(
                label=theme_name, value=theme_name, variable=self.theme_var,
                command=lambda tn=theme_name: self.set_theme(tn),
            )
        settings_menu.add_cascade(label="Тема оформления", menu=theme_menu)
        settings_menu.add_separator()
        settings_menu.add_command(label="Сохранить настройки", command=lambda: self.save_data(False))
        settings_menu.add_command(label="Сбросить тему на классическую",
                                  command=lambda: self.set_theme("Классическая"))
        menubar.add_cascade(label="Настройки", menu=settings_menu)
        menubar.add_command(label="Справка", command=self.show_help)
        self.root.config(menu=menubar)

    def show_help(self):
        messagebox.showinfo(
            "Справка",
            "Табель учёта рабочего времени\n\n"
            "• Вкладка «Справочник сотрудников» — вносите ФИО, разряд, профессию один раз\n"
            "• Кнопка «Добавить в табель» — выбор сотрудника из справочника\n"
            "• Две вкладки табеля: основной и вредные условия\n"
            "• Автоматическая простановка выходных (код «В»)\n"
            "• Формат ячейки: код + часы (например, Я8, Я7.5)\n"
            "• Экспорт в Excel — два листа\n"
        )

    # ---------- Тема ----------
    def set_theme(self, theme_name):
        if theme_name not in THEMES:
            return
        self.theme_name = theme_name
        self.theme_var.set(theme_name)
        self.apply_theme()
        self.refresh_table()
        self.refresh_directory_view()

    def theme(self):
        return THEMES.get(self.theme_name, THEMES["Классическая"])

    def apply_theme(self):
        t = self.theme()
        self.root.configure(bg=t["bg"])
        style = ttk.Style()
        try:
            style.theme_use("clam")
        except tk.TclError:
            pass
        style.configure(".", background=t["bg"], foreground=t["text"])
        style.configure("TFrame", background=t["bg"])
        style.configure("TLabelframe", background=t["bg"], foreground=t["text"])
        style.configure("TLabelframe.Label", background=t["bg"], foreground=t["text"])
        style.configure("TLabel", background=t["bg"], foreground=t["text"])
        style.configure("TCheckbutton", background=t["bg"], foreground=t["text"])
        style.configure("TRadiobutton", background=t["bg"], foreground=t["text"])
        style.configure("TButton", foreground=t["text"])
        style.configure("TNotebook", background=t["bg"])
        style.configure("TNotebook.Tab", background=t["tab_bg"], foreground=t["text"], padding=[10, 3])
        style.map("TNotebook.Tab",
                  background=[("selected", t["header_bg"])],
                  foreground=[("selected", t["text"])])
        style.configure("TEntry", fieldbackground="#ffffff", foreground="#000000")
        style.configure("TCombobox", fieldbackground="#ffffff", foreground="#000000")
        style.configure("TSpinbox", fieldbackground="#ffffff", foreground="#000000")
        style.configure("Treeview", background="#ffffff", fieldbackground="#ffffff", foreground="#000000")
        style.configure("Treeview.Heading", background=t["header_bg"], foreground=t["text"],
                        font=("Arial", 9, "bold"))

    # ---------- Интерфейс ----------
    def build_ui(self):
        # ===== Шапка документа =====
        org_frame = ttk.LabelFrame(self.root, text="Шапка документа", padding=5)
        org_frame.pack(fill=tk.X, padx=5, pady=(5, 0))

        row1 = ttk.Frame(org_frame)
        row1.pack(fill=tk.X)
        ttk.Label(row1, text="Организация:").pack(side=tk.LEFT)
        self.org_var = tk.StringVar(value=self.org_name)
        ttk.Entry(row1, textvariable=self.org_var, width=50).pack(side=tk.LEFT, padx=5)
        self.org_var.trace_add("write", lambda *a: self._on_org_change())

        row2 = ttk.Frame(org_frame)
        row2.pack(fill=tk.X, pady=(3, 0))
        ttk.Label(row2, text="УТВЕРЖДАЮ. Главный инженер:").pack(side=tk.LEFT)
        self.chief_var = tk.StringVar(value=self.chief_engineer)
        ttk.Entry(row2, textvariable=self.chief_var, width=50).pack(side=tk.LEFT, padx=5)
        self.chief_var.trace_add("write", lambda *a: self._on_chief_change())

        # ===== Объект + период =====
        top = ttk.Frame(self.root, padding=5)
        top.pack(fill=tk.X)

        ttk.Label(top, text="Объект:").pack(side=tk.LEFT)
        self.object_var = tk.StringVar(value=self.object_name)
        ttk.Entry(top, textvariable=self.object_var, width=32).pack(side=tk.LEFT, padx=5)
        self.object_var.trace_add("write", lambda *a: self._on_object_change())

        ttk.Label(top, text="  Месяц:").pack(side=tk.LEFT)
        ru_months = ["Январь","Февраль","Март","Апрель","Май","Июнь",
                     "Июль","Август","Сентябрь","Октябрь","Ноябрь","Декабрь"]
        self.month_cb = ttk.Combobox(top, values=[f"{i} - {ru_months[i-1]}" for i in range(1,13)],
                                     state="readonly", width=15)
        self.month_cb.current(self.month - 1)
        self.month_cb.pack(side=tk.LEFT, padx=5)
        self.month_cb.bind("<<ComboboxSelected>>", self.on_period_change)

        ttk.Label(top, text="Год:").pack(side=tk.LEFT, padx=(10, 0))
        self.year_var = tk.StringVar(value=str(self.year))
        self.year_spin = ttk.Spinbox(top, from_=2000, to=2100, width=6,
                                     textvariable=self.year_var, command=self.on_period_change)
        self.year_spin.pack(side=tk.LEFT, padx=5)
        self.year_spin.bind("<FocusOut>", lambda e: self.on_period_change())
        self.year_spin.bind("<Return>", lambda e: self.on_period_change())

        # ===== Кнопки =====
        btns = ttk.Frame(self.root, padding=5)
        btns.pack(fill=tk.X)
        ttk.Button(btns, text="Добавить в табель (из справочника)", command=self.add_employee_from_directory).pack(side=tk.LEFT, padx=2)
        ttk.Button(btns, text="Удалить из табеля", command=self.remove_employee).pack(side=tk.LEFT, padx=2)
        ttk.Button(btns, text="Пересчитать выходные", command=self.recalc_weekends).pack(side=tk.LEFT, padx=2)
        ttk.Button(btns, text="Заполнить рабочие дни (оба табеля)", command=self.fill_both_workdays).pack(side=tk.LEFT, padx=2)
        ttk.Button(btns, text="Экспорт в Excel (2 листа)", command=self.export_excel).pack(side=tk.RIGHT, padx=5)
        ttk.Button(btns, text="Печать табелей", command=self.print_timesheets).pack(side=tk.RIGHT, padx=5)
        ttk.Button(btns, text="Сохранить", command=lambda: self.save_data(False)).pack(side=tk.RIGHT, padx=5)

        # ===== Быстрый ввод =====
        quick = ttk.Frame(self.root, padding=5)
        quick.pack(fill=tk.X)
        ttk.Label(quick, text="Код:").pack(side=tk.LEFT)
        self.quick_code = tk.StringVar(value="Я")
        for code in WORK_CODES.keys():
            ttk.Radiobutton(quick, text=code, value=code, variable=self.quick_code,
                            width=3).pack(side=tk.LEFT, padx=1)

        ttk.Label(quick, text="  Часы:").pack(side=tk.LEFT, padx=(10, 0))
        self.quick_hours = tk.StringVar(value=str(DEFAULT_HOURS))
        ttk.Spinbox(quick, from_=0, to=24, width=4,
                    textvariable=self.quick_hours).pack(side=tk.LEFT, padx=2)

        ttk.Button(quick, text="Применить к активной ячейке",
                   command=self.apply_quick_code).pack(side=tk.LEFT, padx=8)

        # ===== Легенда =====
        self.legend_frame = ttk.Frame(self.root, padding=5)
        self.legend_frame.pack(fill=tk.X)
        for code, desc in WORK_CODES.items():
            ttk.Label(self.legend_frame, text=f"{code} — {desc}",
                      font=("Arial", 8)).pack(side=tk.LEFT, padx=6)

        # ===== Основной notebook =====
        self.notebook = ttk.Notebook(self.root)
        self.notebook.pack(fill=tk.BOTH, expand=True, padx=5, pady=5)

        # Вкладка справочника
        self.tab_directory = ttk.Frame(self.notebook)
        self.notebook.add(self.tab_directory, text="📋 Справочник сотрудников")
        self.build_directory_tab()

        # Вкладка основного табеля
        self.tab_main = ttk.Frame(self.notebook)
        self.notebook.add(self.tab_main, text="Основной табель")
        self._build_tab(self.tab_main, mode="main")

        # Вкладка вредных условий
        self.tab_harm = ttk.Frame(self.notebook)
        self.notebook.add(self.tab_harm, text="Табель по вредным условиям")
        self._build_tab(self.tab_harm, mode="harm")

    # ================================================================
    # ============ СПРАВОЧНИК СОТРУДНИКОВ ===========================
    # ================================================================
    def build_directory_tab(self):
        frame = ttk.Frame(self.tab_directory, padding=10)
        frame.pack(fill=tk.BOTH, expand=True)

        ttk.Label(frame, text="Справочник сотрудников",
                  font=("Arial", 12, "bold")).pack(anchor="w")
        ttk.Label(frame, text="Внесите ФИО, разряд и профессию. Потом добавляйте сотрудников в табель через выбор.",
                  font=("Arial", 9, "italic")).pack(anchor="w", pady=(0, 8))

        # Кнопки
        btn_row = ttk.Frame(frame)
        btn_row.pack(fill=tk.X, pady=(0, 8))
        ttk.Button(btn_row, text="➕ Добавить сотрудника", command=self.directory_add).pack(side=tk.LEFT, padx=2)
        ttk.Button(btn_row, text="✏️ Редактировать", command=self.directory_edit).pack(side=tk.LEFT, padx=2)
        ttk.Button(btn_row, text="🗑 Удалить", command=self.directory_delete).pack(side=tk.LEFT, padx=2)
        ttk.Button(btn_row, text="➡️ Добавить в табель", command=self.add_employee_from_directory).pack(side=tk.LEFT, padx=15)

        # Дерево
        cols = ("num", "name", "grade", "profession", "in_timesheet")
        self.dir_tree = ttk.Treeview(frame, columns=cols, show="headings", height=18)
        headers = {
            "num": ("№", 50),
            "name": ("ФИО", 300),
            "grade": ("Разряд", 100),
            "profession": ("Профессия", 250),
            "in_timesheet": ("В табеле", 100),
        }
        for key, (title, width) in headers.items():
            self.dir_tree.heading(key, text=title)
            self.dir_tree.column(key, width=width, anchor="w" if key in ("name", "profession") else "center")

        vsb = ttk.Scrollbar(frame, orient="vertical", command=self.dir_tree.yview)
        self.dir_tree.configure(yscrollcommand=vsb.set)
        self.dir_tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        vsb.pack(side=tk.RIGHT, fill=tk.Y)

        self.dir_tree.bind("<Double-1>", lambda e: self.directory_edit())

    def refresh_directory_view(self):
        if not hasattr(self, "dir_tree"):
            return
        for row in self.dir_tree.get_children():
            self.dir_tree.delete(row)
        used_ids = {e.get("staff_id") for e in self.employees}
        for i, s in enumerate(self.staff_directory, start=1):
            in_ts = "✓" if s["id"] in used_ids else ""
            self.dir_tree.insert("", "end", iid=s["id"], values=(
                i, s.get("name", ""), s.get("grade", ""), s.get("profession", ""), in_ts
            ))

    def directory_add(self):
        self._directory_dialog(mode="add")

    def directory_edit(self):
        sel = self.dir_tree.selection()
        if not sel:
            messagebox.showinfo("Редактирование", "Выберите сотрудника в списке.")
            return
        self._directory_dialog(mode="edit", staff_id=sel[0])

    def directory_delete(self):
        sel = self.dir_tree.selection()
        if not sel:
            messagebox.showinfo("Удаление", "Выберите сотрудника в списке.")
            return
        sid = sel[0]
        s = self.get_staff_by_id(sid)
        if not s:
            return
        # Проверим, есть ли в табеле
        if any(e.get("staff_id") == sid for e in self.employees):
            if not messagebox.askyesno(
                "Удаление",
                f"Сотрудник «{s['name']}» присутствует в табеле.\n"
                "Удалить его из справочника И из табеля?"
            ):
                return
            self.employees = [e for e in self.employees if e.get("staff_id") != sid]
        else:
            if not messagebox.askyesno("Удаление", f"Удалить «{s['name']}» из справочника?"):
                return
        self.staff_directory = [x for x in self.staff_directory if x["id"] != sid]
        self.refresh_directory_view()
        self.refresh_table()

    def _directory_dialog(self, mode="add", staff_id=None):
        dlg = tk.Toplevel(self.root)
        dlg.title("Добавить сотрудника" if mode == "add" else "Редактировать сотрудника")
        dlg.geometry("420x230")
        dlg.transient(self.root)
        dlg.grab_set()

        s = self.get_staff_by_id(staff_id) if mode == "edit" else None

        ttk.Label(dlg, text="ФИО:").pack(pady=(12, 0), anchor="w", padx=15)
        name_var = tk.StringVar(value=s.get("name", "") if s else "")
        ttk.Entry(dlg, textvariable=name_var, width=45).pack(padx=15)

        ttk.Label(dlg, text="Разряд:").pack(pady=(10, 0), anchor="w", padx=15)
        grade_var = tk.StringVar(value=s.get("grade", "") if s else "")
        ttk.Entry(dlg, textvariable=grade_var, width=20).pack(anchor="w", padx=15)

        ttk.Label(dlg, text="Профессия:").pack(pady=(10, 0), anchor="w", padx=15)
        prof_var = tk.StringVar(value=s.get("profession", "") if s else "")
        ttk.Entry(dlg, textvariable=prof_var, width=45).pack(padx=15)

        def confirm():
            name = name_var.get().strip()
            if not name:
                messagebox.showwarning("Ошибка", "Введите ФИО.")
                return
            if mode == "add":
                self.staff_directory.append({
                    "id": str(uuid.uuid4()),
                    "name": name,
                    "grade": grade_var.get().strip(),
                    "profession": prof_var.get().strip(),
                })
            else:
                if s:
                    s["name"] = name
                    s["grade"] = grade_var.get().strip()
                    s["profession"] = prof_var.get().strip()
            dlg.destroy()
            self.refresh_directory_view()
            self.refresh_table()

        ttk.Button(dlg, text="Сохранить", command=confirm).pack(pady=15)

    # ================================================================
    # ============ ДОБАВЛЕНИЕ В ТАБЕЛЬ ==============================
    # ================================================================
    def add_employee_from_directory(self):
        if not self.staff_directory:
            messagebox.showinfo(
                "Справочник пуст",
                "Сначала добавьте сотрудников во вкладке «Справочник сотрудников»."
            )
            self.notebook.select(self.tab_directory)
            return

        # Только те, кого ещё нет в табеле
        used = {e.get("staff_id") for e in self.employees}
        available = [s for s in self.staff_directory if s["id"] not in used]
        if not available:
            messagebox.showinfo("Добавление", "Все сотрудники из справочника уже в табеле.")
            return

        dlg = tk.Toplevel(self.root)
        dlg.title("Добавить в табель")
        dlg.geometry("460x180")
        dlg.transient(self.root)
        dlg.grab_set()

        ttk.Label(dlg, text="Выберите сотрудника из справочника:").pack(pady=(15, 5), anchor="w", padx=15)

        labels = [
            f"{s.get('name','')}  |  разряд {s.get('grade','—')}  |  {s.get('profession','—')}"
            for s in available
        ]
        cb_var = tk.StringVar()
        cb = ttk.Combobox(dlg, values=labels, textvariable=cb_var, state="readonly", width=60)
        cb.current(0)
        cb.pack(padx=15)

        def confirm():
            idx = cb.current()
            if idx < 0:
                return
            chosen = available[idx]
            self.employees.append({
                "staff_id": chosen["id"],
                "days": {},
                "harm_days": {},
            })
            dlg.destroy()
            self.refresh_table()
            self.refresh_directory_view()
            self.recalc_weekends(silent=True)
            self.notebook.select(self.tab_main)

        btn_row = ttk.Frame(dlg)
        btn_row.pack(pady=15)
        ttk.Button(btn_row, text="Добавить", command=confirm).pack(side=tk.LEFT, padx=5)
        ttk.Button(btn_row, text="Отмена", command=dlg.destroy).pack(side=tk.LEFT, padx=5)

    # ---------- Обработчики шапки ----------
    def _on_org_change(self):
        self.org_name = self.org_var.get().strip()
        self.refresh_table()

    def _on_chief_change(self):
        self.chief_engineer = self.chief_var.get().strip()
        self.refresh_table()

    def _on_object_change(self):
        self.object_name = self.object_var.get().strip()
        self.refresh_table()

    # ---------- Построение вкладки табеля ----------
    def _build_tab(self, parent, mode):
        frame = ttk.Frame(parent)
        frame.pack(fill=tk.BOTH, expand=True)

        canvas = tk.Canvas(frame, borderwidth=0, background=self.theme()["bg"])
        h_scroll = ttk.Scrollbar(frame, orient="horizontal", command=canvas.xview)
        v_scroll = ttk.Scrollbar(frame, orient="vertical", command=canvas.yview)
        inner = tk.Frame(canvas, bg=self.theme()["bg"])

        inner.bind("<Configure>", lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
        canvas.create_window((0, 0), window=inner, anchor="nw")
        canvas.configure(xscrollcommand=h_scroll.set, yscrollcommand=v_scroll.set)

        canvas.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        v_scroll.pack(side=tk.RIGHT, fill=tk.Y)
        h_scroll.pack(side=tk.BOTTOM, fill=tk.X)

        if mode == "main":
            self.inner_main = inner
            self.canvas_main = canvas
            self.cells_main = {}
            self.sum_days_main = {}
            self.sum_hours_main = {}
        else:
            self.inner_harm = inner
            self.canvas_harm = canvas
            self.cells_harm = {}
            self.sum_days_harm = {}
            self.sum_hours_harm = {}

    # ---------- Период ----------
    def on_period_change(self, event=None):
        try:
            new_month = int(self.month_cb.get().split(" ")[0])
            new_year = int(self.year_var.get())
        except ValueError:
            return
        if new_month == self.month and new_year == self.year:
            return
        self.month = new_month
        self.year = new_year
        self.refresh_table()
        self.recalc_weekends(silent=True)

    def days_in_month(self):
        return calendar.monthrange(self.year, self.month)[1]

    def is_weekend(self, day):
        return date(self.year, self.month, day).weekday() >= 5

    # ---------- Разбор ячейки ----------
    @staticmethod
    def parse_cell(value):
        value = (value or "").strip().upper()
        if not value:
            return "", 0.0
        code = value[0]
        rest = value[1:].replace(",", ".")
        hours = None
        if rest:
            try:
                hours = float(rest)
            except ValueError:
                hours = None
        if code == "Я" and hours is None:
            hours = float(DEFAULT_HOURS)
        elif hours is None:
            hours = 0.0
        return code, hours

    # ---------- Выходные ----------
    def recalc_weekends(self, silent=False):
        n_days = self.days_in_month()
        for emp in self.employees:
            for key in ("days", "harm_days"):
                dct = emp.setdefault(key, {})
                for d in range(1, n_days + 1):
                    if self.is_weekend(d):
                        cur = dct.get(str(d), "").strip().upper()
                        if cur == "" or cur.startswith("Я"):
                            dct[str(d)] = "В"
        self.refresh_table()
        if not silent:
            messagebox.showinfo("Выходные", "Выходные проставлены в обоих табелях (код 'В').")

    # ---------- Таблица ----------
    def refresh_table(self):
        self._refresh_tab("main")
        self._refresh_tab("harm")

    def _refresh_tab(self, mode):
        t = self.theme()
        if mode == "main":
            inner = self.inner_main
            canvas = self.canvas_main
            cells = self.cells_main
            sum_days = self.sum_days_main
            sum_hours = self.sum_hours_main
            data_key = "days"
            title_prefix = "ТАБЕЛЬ УЧЁТА РАБОЧЕГО ВРЕМЕНИ"
        else:
            inner = self.inner_harm
            canvas = self.canvas_harm
            cells = self.cells_harm
            sum_days = self.sum_days_harm
            sum_hours = self.sum_hours_harm
            data_key = "harm_days"
            title_prefix = "ТАБЕЛЬ УЧЁТА РАБОЧЕГО ВРЕМЕНИ (вредные условия труда)"

        inner.configure(bg=t["bg"])
        canvas.configure(bg=t["bg"])
        for widget in inner.winfo_children():
            widget.destroy()
        cells.clear()
        sum_days.clear()
        sum_hours.clear()

        n_days = self.d
       