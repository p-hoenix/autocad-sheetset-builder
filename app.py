# -*- coding: utf-8 -*-
"""
Графический интерфейс (tkinter/ttk) для автоматического создания папок проекта,
DWG-листов с рамками/штампами (A4/A3/A2 В/Г) и подшивки AutoCAD (.dst).
"""

from __future__ import annotations

import json
import os
import queue
import threading
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox, ttk
from typing import Dict, List, Optional, Tuple

from autocad_builder import build_project
from models import (
    DEFAULT_PAPER_FORMAT,
    PAPER_FORMATS,
    ProjectConfig,
    SheetConfig,
    SignatoriesConfig,
    SubsetConfig,
    build_sample_project,
    load_table_from_file,
    parse_pasted_text,
)


class PasteTableDialog(tk.Toplevel):
    """Окно для быстрой вставки таблицы состава проекта из письма / Word / Excel."""

    def __init__(self, parent: tk.Misc, default_format: str):
        super().__init__(parent)
        self.title("Вставка таблиці складу проєкту (з листа / Excel / Word)")
        self.geometry("760x500")
        self.transient(parent)
        self.grab_set()
        self.default_format = default_format
        self.result: Optional[Tuple[List[SubsetConfig], Optional[str], bool]] = None

        info = (
            "Скопіюйте таблицю з листа (Gmail/Outlook), Word або Excel і вставте нижче (Ctrl+V).\n"
            "Приклад рядків:\n"
            "  44672976-30/10-2026-ГП [Tab] Генеральний план\n"
            "  1 [Tab] Загальні дані. Відомості загальних даних [Tab] стор.8\n"
            "  2 [Tab] Оглядова карта району [Tab] стор.9"
        )
        ttk.Label(self, text=info, justify="left").pack(anchor="w", padx=12, pady=(10, 6))

        text_frame = ttk.Frame(self)
        text_frame.pack(fill="both", expand=True, padx=12, pady=4)

        self.text = tk.Text(text_frame, wrap="none", font=("Consolas", 10))
        yscroll = ttk.Scrollbar(text_frame, orient="vertical", command=self.text.yview)
        xscroll = ttk.Scrollbar(text_frame, orient="horizontal", command=self.text.xview)
        self.text.configure(yscrollcommand=yscroll.set, xscrollcommand=xscroll.set)

        self.text.grid(row=0, column=0, sticky="nsew")
        yscroll.grid(row=0, column=1, sticky="ns")
        xscroll.grid(row=1, column=0, sticky="ew")
        text_frame.rowconfigure(0, weight=1)
        text_frame.columnconfigure(0, weight=1)

        opts = ttk.Frame(self)
        opts.pack(fill="x", padx=12, pady=6)
        self.replace_var = tk.BooleanVar(value=True)
        ttk.Checkbutton(
            opts,
            text="Замінити поточний список розділів (якщо зняти — додасть у кінець)",
            variable=self.replace_var,
        ).pack(side="left")

        btns = ttk.Frame(self)
        btns.pack(fill="x", padx=12, pady=(4, 12))
        ttk.Button(btns, text="Вставити з буфера", command=self._paste_clipboard).pack(side="left")
        ttk.Button(btns, text="Скасувати", command=self.destroy).pack(side="right", padx=(6, 0))
        ttk.Button(btns, text="Розпізнати та застосувати", command=self._on_ok).pack(side="right")

        self.text.focus_set()

    def _paste_clipboard(self):
        try:
            clip = self.clipboard_get()
            self.text.delete("1.0", "end")
            self.text.insert("1.0", clip)
        except Exception:
            pass

    def _on_ok(self):
        raw = self.text.get("1.0", "end").strip()
        if not raw:
            messagebox.showwarning("Порожньо", "Вставте текст таблиці перед розпізнаванням.", parent=self)
            return
        subsets, detected_proj = parse_pasted_text(raw, default_paper_format=self.default_format)
        if not subsets:
            messagebox.showwarning(
                "Не розпізнано",
                "Не вдалося розпізнати жодного розділу або аркуша. Перевірте розділювачі (Tab або ';').",
                parent=self,
            )
            return
        self.result = (subsets, detected_proj, self.replace_var.get())
        self.destroy()


class SubsetEditDialog(tk.Toplevel):
    """Окно добавления/редактирования раздела (группы листов)."""

    def __init__(self, parent: tk.Misc, code: str = "", name: str = ""):
        super().__init__(parent)
        self.title("Розділ (група аркушів)")
        self.resizable(False, False)
        self.transient(parent)
        self.grab_set()
        self.result: Optional[Tuple[str, str]] = None

        frm = ttk.Frame(self, padding=12)
        frm.pack(fill="both", expand=True)

        ttk.Label(frm, text="Код розділу (напр. ГП, ВС, ГЧ):").grid(row=0, column=0, sticky="w", pady=4)
        self.code_var = tk.StringVar(value=code)
        ttk.Entry(frm, textvariable=self.code_var, width=20).grid(row=0, column=1, sticky="w", padx=(8, 0), pady=4)

        ttk.Label(frm, text="Назва розділу:").grid(row=1, column=0, sticky="w", pady=4)
        self.name_var = tk.StringVar(value=name)
        ttk.Entry(frm, textvariable=self.name_var, width=42).grid(row=1, column=1, sticky="ew", padx=(8, 0), pady=4)

        btns = ttk.Frame(frm)
        btns.grid(row=2, column=0, columnspan=2, sticky="e", pady=(12, 0))
        ttk.Button(btns, text="Скасувати", command=self.destroy).pack(side="right", padx=(6, 0))
        ttk.Button(btns, text="OK", command=self._on_ok).pack(side="right")

        self.bind("<Return>", lambda _e: self._on_ok())

    def _on_ok(self):
        code = self.code_var.get().strip()
        name = self.name_var.get().strip()
        if not code and not name:
            messagebox.showwarning("Помилка", "Вкажіть хоча б код або назву розділу.", parent=self)
            return
        self.result = (code, name)
        self.destroy()


class SheetEditDialog(tk.Toplevel):
    """Окно добавления/редактирования листа."""

    def __init__(self, parent: tk.Misc, sheet: Optional[SheetConfig] = None, default_format: str = DEFAULT_PAPER_FORMAT):
        super().__init__(parent)
        self.title("Властивості аркуша")
        self.resizable(False, False)
        self.transient(parent)
        self.grab_set()
        self.result: Optional[SheetConfig] = None

        sh = sheet or SheetConfig(number="1", description="", revision_number="", paper_format=default_format)
        frm = ttk.Frame(self, padding=12)
        frm.pack(fill="both", expand=True)

        ttk.Label(frm, text="Номер аркуша (у розділі):").grid(row=0, column=0, sticky="w", pady=4)
        self.num_var = tk.StringVar(value=sh.number)
        ttk.Entry(frm, textvariable=self.num_var, width=16).grid(row=0, column=1, sticky="w", padx=(8, 0), pady=4)

        ttk.Label(frm, text="Найменування (Опис аркуша):").grid(row=1, column=0, sticky="w", pady=4)
        self.desc_var = tk.StringVar(value=sh.description)
        ttk.Entry(frm, textvariable=self.desc_var, width=52).grid(row=1, column=1, sticky="ew", padx=(8, 0), pady=4)

        ttk.Label(frm, text="Сквозна сторінка (Номер редакції):").grid(row=2, column=0, sticky="w", pady=4)
        self.rev_var = tk.StringVar(value=sh.revision_number)
        ttk.Entry(frm, textvariable=self.rev_var, width=16).grid(row=2, column=1, sticky="w", padx=(8, 0), pady=4)

        ttk.Label(frm, text="Формат паперу:").grid(row=3, column=0, sticky="w", pady=4)
        self.fmt_var = tk.StringVar(value=sh.paper_format if sh.paper_format in PAPER_FORMATS else default_format)
        ttk.Combobox(
            frm,
            textvariable=self.fmt_var,
            values=list(PAPER_FORMATS.keys()),
            state="readonly",
            width=32,
        ).grid(row=3, column=1, sticky="w", padx=(8, 0), pady=4)

        ttk.Label(frm, text="Ім'я Layout (опціонально):").grid(row=4, column=0, sticky="w", pady=4)
        self.lyt_var = tk.StringVar(value=sh.layout_name)
        ttk.Entry(frm, textvariable=self.lyt_var, width=24).grid(row=4, column=1, sticky="w", padx=(8, 0), pady=4)

        btns = ttk.Frame(frm)
        btns.grid(row=5, column=0, columnspan=2, sticky="e", pady=(12, 0))
        ttk.Button(btns, text="Скасувати", command=self.destroy).pack(side="right", padx=(6, 0))
        ttk.Button(btns, text="OK", command=self._on_ok).pack(side="right")

        self.bind("<Return>", lambda _e: self._on_ok())

    def _on_ok(self):
        desc = self.desc_var.get().strip()
        if not desc:
            messagebox.showwarning("Помилка", "Вкажіть найменування (опис) аркуша.", parent=self)
            return
        self.result = SheetConfig(
            number=self.num_var.get().strip() or "1",
            description=desc,
            revision_number=self.rev_var.get().strip(),
            paper_format=self.fmt_var.get(),
            layout_name=self.lyt_var.get().strip(),
        )
        self.destroy()


class SheetSetBuilderApp(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("AutoCAD Sheet Set Builder — Генератор підшивки, папок і штампів")
        self.geometry("1040x720")
        self.minsize(900, 620)

        self.subsets: List[SubsetConfig] = []
        self._item_map: Dict[str, Tuple[str, int, int]] = {}  # iid -> ("subset", s_idx, -1) | ("sheet", s_idx, sh_idx)
        self._msg_queue: queue.Queue = queue.Queue()
        self._is_running = False

        self._install_clipboard_support()
        self._build_toolbar()
        self._build_notebook()
        self._load_config_into_ui(build_sample_project())
        self.after(100, self._poll_queue)

    # ------------------------------------------------------------------
    # Поддержка Ctrl+C / Ctrl+V / Ctrl+X / Ctrl+A на RU/UA/EN раскладках
    # и контекстное меню по правой кнопке мыши во всех полях ввода
    # ------------------------------------------------------------------
    def _install_clipboard_support(self):
        self._ctx_menu = tk.Menu(self, tearoff=0)
        self._ctx_menu.add_command(label="Вирізати (Ctrl+X)", command=lambda: self._clip_action("cut"))
        self._ctx_menu.add_command(label="Копіювати (Ctrl+C)", command=lambda: self._clip_action("copy"))
        self._ctx_menu.add_command(label="Вставити (Ctrl+V)", command=lambda: self._clip_action("paste"))
        self._ctx_menu.add_separator()
        self._ctx_menu.add_command(label="Виділити все (Ctrl+A)", command=lambda: self._clip_action("select_all"))
        self._ctx_widget = None

        self.bind_all("<Control-KeyPress>", self._on_ctrl_keypress, add="+")
        self.bind_all("<Button-3>", self._on_right_click, add="+")

    @staticmethod
    def _is_editable_widget(w) -> bool:
        return isinstance(w, (tk.Entry, ttk.Entry, tk.Text))

    def _clip_action(self, action: str, widget=None):
        w = widget or self._ctx_widget or self.focus_get()
        if not self._is_editable_widget(w):
            return
        if action == "paste":
            try:
                clip = self.clipboard_get()
            except Exception:
                return
            if isinstance(w, tk.Text):
                if str(w.cget("state")) == "disabled":
                    return
                try:
                    w.delete("sel.first", "sel.last")
                except tk.TclError:
                    pass
                w.insert("insert", clip)
            else:
                if str(w.cget("state")) in ("disabled", "readonly"):
                    return
                try:
                    w.delete("sel.first", "sel.last")
                except tk.TclError:
                    pass
                # В однострочном Entry убираем переносы строк
                w.insert("insert", " ".join(clip.splitlines()))
        elif action == "copy":
            w.event_generate("<<Copy>>")
        elif action == "cut":
            w.event_generate("<<Cut>>")
        elif action == "select_all":
            if isinstance(w, tk.Text):
                w.tag_add("sel", "1.0", "end-1c")
                w.mark_set("insert", "end-1c")
            else:
                w.select_range(0, "end")
                w.icursor("end")

    def _on_ctrl_keypress(self, event):
        w = event.widget
        if not self._is_editable_widget(w):
            return None
        # Аппаратные keycode в Windows не зависят от раскладки (EN/RU/UA):
        # 65 = A, 67 = C, 86 = V, 88 = X
        kc = event.keycode
        ks = (event.keysym or "").lower()
        if kc == 86 or ks in ("v", "cyrillic_em"):
            self._clip_action("paste", w)
            return "break"
        if kc == 67 or ks in ("c", "cyrillic_es"):
            self._clip_action("copy", w)
            return "break"
        if kc == 88 or ks in ("x", "cyrillic_che"):
            self._clip_action("cut", w)
            return "break"
        if kc == 65 or ks in ("a", "cyrillic_ef"):
            self._clip_action("select_all", w)
            return "break"
        return None

    def _on_right_click(self, event):
        w = event.widget
        if not self._is_editable_widget(w):
            return
        self._ctx_widget = w
        w.focus_set()
        try:
            self._ctx_menu.tk_popup(event.x_root, event.y_root)
        finally:
            self._ctx_menu.grab_release()

    # ------------------------------------------------------------------
    # Построение интерфейса
    # ------------------------------------------------------------------
    def _build_toolbar(self):
        bar = ttk.Frame(self, padding=(10, 6))
        bar.pack(fill="x")

        ttk.Button(bar, text="Завантажити приклад (Гнідин)", command=self._on_load_sample).pack(side="left")
        ttk.Button(bar, text="Відкрити JSON...", command=self._on_open_json).pack(side="left", padx=(6, 0))
        ttk.Button(bar, text="Зберегти JSON...", command=self._on_save_json).pack(side="left", padx=(6, 0))

        ttk.Label(
            bar,
            text="AutoCAD 2026 COM | Формати A4 / A3 / A2 (В/Г) | ДСТУ штамп з полями",
            foreground="#555555",
        ).pack(side="right")

    def _build_notebook(self):
        self.nb = ttk.Notebook(self)
        self.nb.pack(fill="both", expand=True, padx=10, pady=(0, 10))

        self.tab_proj = ttk.Frame(self.nb, padding=10)
        self.tab_sheets = ttk.Frame(self.nb, padding=10)
        self.tab_run = ttk.Frame(self.nb, padding=10)

        self.nb.add(self.tab_proj, text=" 1. Проєкт і властивості підшивки ")
        self.nb.add(self.tab_sheets, text=" 2. Склад проєкту (Розділи та аркуші) ")
        self.nb.add(self.tab_run, text=" 3. Запуск і журнал ")

        self._build_tab_project()
        self._build_tab_sheets()
        self._build_tab_run()

        self.nb.bind("<<NotebookTabChanged>>", self._on_tab_changed)

    def _build_tab_project(self):
        left = ttk.LabelFrame(self.tab_proj, text="Властивості підшивки та проєкту", padding=10)
        right = ttk.Frame(self.tab_proj)

        left.grid(row=0, column=0, sticky="nsew", padx=(0, 8))
        right.grid(row=0, column=1, sticky="nsew")
        self.tab_proj.columnconfigure(0, weight=3)
        self.tab_proj.columnconfigure(1, weight=2)
        self.tab_proj.rowconfigure(0, weight=1)

        # Поля левой колонки
        self.v_proj_num = tk.StringVar()
        self.v_short_name = tk.StringVar()
        self.v_customer = tk.StringVar()
        self.v_executor = tk.StringVar()
        self.v_addr1 = tk.StringVar()
        self.v_addr2 = tk.StringVar()
        self.v_phase = tk.StringVar()
        self.v_milestone = tk.StringVar()

        fields = [
            ("Номер проєкту (Шифр):", self.v_proj_num),
            ("Коротка назва (Нас. пункт):", self.v_short_name),
            ("Замовник (Заказчик):", self.v_customer),
            ("Виконано (Організація):", self.v_executor),
            ("Проект - адрес 1:", self.v_addr1),
            ("Проект - адрес 2:", self.v_addr2),
            ("Фаза проєкту:", self.v_phase),
            ("Етап проєкту:", self.v_milestone),
        ]
        for row_i, (label, var) in enumerate(fields):
            ttk.Label(left, text=label).grid(row=row_i, column=0, sticky="w", pady=4)
            ttk.Entry(left, textvariable=var).grid(row=row_i, column=1, sticky="ew", padx=(8, 0), pady=4)

        ttk.Label(left, text="Повне найменування проєкту\n(Ім'я проєкту в штампі):").grid(
            row=len(fields), column=0, sticky="nw", pady=(8, 4)
        )
        self.t_proj_name = tk.Text(left, height=5, wrap="word", font=("Segoe UI", 9))
        self.t_proj_name.grid(row=len(fields), column=1, sticky="nsew", padx=(8, 0), pady=(8, 4))

        left.columnconfigure(1, weight=1)
        left.rowconfigure(len(fields), weight=1)

        # Правая колонка — 1) Подписи штампа
        sig_box = ttk.LabelFrame(right, text="Підписи в штампі", padding=10)
        sig_box.pack(fill="x", pady=(0, 8))

        self.v_gip = tk.StringVar()
        self.v_checked = tk.StringVar()
        self.v_dev = tk.StringVar()
        self.v_norm = tk.StringVar()
        self.v_date = tk.StringVar()
        self.v_stage = tk.StringVar()

        sig_fields = [
            ("ГІП:", self.v_gip),
            ("Перевірив:", self.v_checked),
            ("Розробив:", self.v_dev),
            ("Н.контроль:", self.v_norm),
            ("Дата (напр. 09.26):", self.v_date),
            ("Стадія (напр. РП):", self.v_stage),
        ]
        for i, (lbl, var) in enumerate(sig_fields):
            r, c = divmod(i, 2)
            ttk.Label(sig_box, text=lbl).grid(row=r, column=c * 2, sticky="w", pady=3, padx=(0 if c == 0 else 10, 4))
            ttk.Entry(sig_box, textvariable=var, width=16).grid(row=r, column=c * 2 + 1, sticky="ew", pady=3)
        sig_box.columnconfigure(1, weight=1)
        sig_box.columnconfigure(3, weight=1)

        # Правая колонка — 2) Папки, шаблон и формат
        opt_box = ttk.LabelFrame(right, text="Папки, шаблон і параметри генерації", padding=10)
        opt_box.pack(fill="both", expand=True)

        self.v_base_dir = tk.StringVar()
        ttk.Label(opt_box, text="Базова папка для збереження:").grid(row=0, column=0, columnspan=2, sticky="w")
        ttk.Entry(opt_box, textvariable=self.v_base_dir).grid(row=1, column=0, sticky="ew", pady=(2, 6))
        ttk.Button(opt_box, text="Огляд...", command=self._browse_base_dir).grid(row=1, column=1, padx=(6, 0), pady=(2, 6))

        self.v_def_fmt = tk.StringVar(value=DEFAULT_PAPER_FORMAT)
        ttk.Label(opt_box, text="Формат аркуша за замовчуванням:").grid(row=2, column=0, columnspan=2, sticky="w")
        ttk.Combobox(
            opt_box,
            textvariable=self.v_def_fmt,
            values=list(PAPER_FORMATS.keys()),
            state="readonly",
        ).grid(row=3, column=0, columnspan=2, sticky="ew", pady=(2, 6))

        self.v_template = tk.StringVar()
        ttk.Label(opt_box, text="Свій шаблон .dwt / .dwg (необов'язково):").grid(row=4, column=0, columnspan=2, sticky="w")
        ttk.Entry(opt_box, textvariable=self.v_template).grid(row=5, column=0, sticky="ew", pady=(2, 6))
        ttk.Button(opt_box, text="Вибрати...", command=self._browse_template).grid(row=5, column=1, padx=(6, 0), pady=(2, 6))

        self.v_tpl_layout = tk.StringVar()
        ttk.Label(opt_box, text="Ім'я Layout у шаблоні (якщо порожньо — перший):").grid(row=6, column=0, columnspan=2, sticky="w")
        ttk.Entry(opt_box, textvariable=self.v_tpl_layout).grid(row=7, column=0, columnspan=2, sticky="ew", pady=(2, 8))

        self.v_create_proj_sub = tk.BooleanVar(value=True)
        self.v_create_res = tk.BooleanVar(value=True)
        self.v_full_sub_names = tk.BooleanVar(value=True)
        self.v_one_dwg_per_subset = tk.BooleanVar(value=True)
        self.v_close_dwg = tk.BooleanVar(value=False)
        self.v_gen_stamp = tk.BooleanVar(value=True)
        self.v_show_total = tk.BooleanVar(value=False)
        self.v_open_dst = tk.BooleanVar(value=True)

        checks = [
            ("Створити підпапку проєкту (Шифр + Назва)", self.v_create_proj_sub),
            ("Створити папку 'res' у корені проєкту", self.v_create_res),
            ("Повні назви папок розділів ('ГП - Генеральний план')", self.v_full_sub_names),
            ("Один DWG на розділ (сторінки як вкладки Layout)", self.v_one_dwg_per_subset),
            ("Закривати DWG після збереження (якщо зняти — залишаться відкритими)", self.v_close_dwg),
            ("Генерувати рамку та штамп (185x55 мм) скриптом", self.v_gen_stamp),
            ("Заповнювати графу 'Аркушів' у штампі", self.v_show_total),
            ("Відкрити підшивку (.dst) в AutoCAD після створення", self.v_open_dst),
        ]
        for idx, (txt, var) in enumerate(checks, start=8):
            ttk.Checkbutton(opt_box, text=txt, variable=var).grid(row=idx, column=0, columnspan=2, sticky="w", pady=1)

        opt_box.columnconfigure(0, weight=1)

    def _build_tab_sheets(self):
        top = ttk.Frame(self.tab_sheets)
        top.pack(fill="x", pady=(0, 8))

        ttk.Button(top, text="Вставити таблицю з листа / Excel", command=self._on_paste_table).pack(side="left")
        ttk.Button(top, text="Імпорт Excel / CSV...", command=self._on_import_file).pack(side="left", padx=(6, 0))
        ttk.Separator(top, orient="vertical").pack(side="left", fill="y", padx=8)
        ttk.Button(top, text="+ Розділ", command=self._on_add_subset).pack(side="left")
        ttk.Button(top, text="+ Аркуш", command=self._on_add_sheet).pack(side="left", padx=(4, 0))
        ttk.Button(top, text="Редагувати", command=self._on_edit_selected).pack(side="left", padx=(4, 0))
        ttk.Button(top, text="Видалити", command=self._on_delete_selected).pack(side="left", padx=(4, 0))

        # Массовая смена формата бумаги
        fmt_bar = ttk.Frame(self.tab_sheets)
        fmt_bar.pack(fill="x", pady=(0, 6))
        ttk.Label(fmt_bar, text="Задати формат для вибраних аркушів / розділу:").pack(side="left")
        self.v_bulk_fmt = tk.StringVar(value=DEFAULT_PAPER_FORMAT)
        ttk.Combobox(
            fmt_bar,
            textvariable=self.v_bulk_fmt,
            values=list(PAPER_FORMATS.keys()),
            state="readonly",
            width=28,
        ).pack(side="left", padx=6)
        ttk.Button(fmt_bar, text="Застосувати", command=self._on_apply_bulk_format).pack(side="left")
        ttk.Button(fmt_bar, text="Застосувати до ВСІХ", command=self._on_apply_all_format).pack(side="left", padx=(6, 0))

        # Дерево разделов и листов
        tree_frame = ttk.Frame(self.tab_sheets)
        tree_frame.pack(fill="both", expand=True)

        cols = ("num", "desc", "rev", "fmt")
        self.tree = ttk.Treeview(tree_frame, columns=cols, show="tree headings", selectmode="extended")
        self.tree.heading("#0", text="Розділ / Код")
        self.tree.heading("num", text="№ арк.")
        self.tree.heading("desc", text="Найменування (Опис аркуша)")
        self.tree.heading("rev", text="Стор. (Ред.)")
        self.tree.heading("fmt", text="Формат паперу")

        self.tree.column("#0", width=210, minwidth=150)
        self.tree.column("num", width=65, anchor="center")
        self.tree.column("desc", width=410, minwidth=200)
        self.tree.column("rev", width=85, anchor="center")
        self.tree.column("fmt", width=200, anchor="w")

        ysb = ttk.Scrollbar(tree_frame, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=ysb.set)
        self.tree.pack(side="left", fill="both", expand=True)
        ysb.pack(side="right", fill="y")

        self.tree.bind("<Double-1>", lambda _e: self._on_edit_selected())

    def _build_tab_run(self):
        # Выбор папки сохранения прямо на вкладке запуска (синхронизирован с вкладкой 1)
        path_box = ttk.LabelFrame(self.tab_run, text="Папка збереження проєкту", padding=10)
        path_box.pack(fill="x", pady=(0, 8))

        ttk.Entry(path_box, textvariable=self.v_base_dir).pack(side="left", fill="x", expand=True)
        ttk.Button(path_box, text="Вибрати папку...", command=self._browse_base_dir).pack(side="left", padx=(6, 0))
        ttk.Button(path_box, text="Відкрити в провіднику", command=self._open_project_folder).pack(side="left", padx=(6, 0))

        self.v_base_dir.trace_add("write", lambda *_: self._update_summary())

        self.summary_var = tk.StringVar(value="")
        sum_box = ttk.LabelFrame(self.tab_run, text="Зведення перед запуском", padding=10)
        sum_box.pack(fill="x", pady=(0, 8))
        ttk.Label(sum_box, textvariable=self.summary_var, justify="left").pack(anchor="w")

        btn_row = ttk.Frame(self.tab_run)
        btn_row.pack(fill="x", pady=(0, 8))

        self.btn_run_all = ttk.Button(
            btn_row,
            text="Створити проєкт і підшивку в AutoCAD",
            command=lambda: self._start_build(folders_only=False),
        )
        self.btn_run_all.pack(side="left", ipadx=10, ipady=4)

        self.btn_run_folders = ttk.Button(
            btn_row,
            text="Створити тільки папки + JSON (без AutoCAD)",
            command=lambda: self._start_build(folders_only=True),
        )
        self.btn_run_folders.pack(side="left", padx=(10, 0), ipady=4)

        self.progress = ttk.Progressbar(self.tab_run, mode="determinate")
        self.progress.pack(fill="x", pady=(0, 4))

        self.status_var = tk.StringVar(value="Готовий до роботи.")
        ttk.Label(self.tab_run, textvariable=self.status_var).pack(anchor="w", pady=(0, 6))

        log_frame = ttk.LabelFrame(self.tab_run, text="Журнал виконання", padding=6)
        log_frame.pack(fill="both", expand=True)

        self.log_text = tk.Text(log_frame, state="disabled", font=("Consolas", 9), wrap="word")
        ysb = ttk.Scrollbar(log_frame, orient="vertical", command=self.log_text.yview)
        self.log_text.configure(yscrollcommand=ysb.set)
        self.log_text.pack(side="left", fill="both", expand=True)
        ysb.pack(side="right", fill="y")

    # ------------------------------------------------------------------
    # Сохранение/загрузка последней выбранной папки (settings.json)
    # ------------------------------------------------------------------
    @staticmethod
    def _settings_path() -> Path:
        return Path(__file__).resolve().parent / "settings.json"

    def _load_last_base_dir(self) -> str:
        try:
            p = self._settings_path()
            if p.is_file():
                data = json.loads(p.read_text(encoding="utf-8"))
                return str(data.get("last_base_dir") or "").strip()
        except Exception:
            pass
        return ""

    def _save_last_base_dir(self, folder: str) -> None:
        try:
            self._settings_path().write_text(
                json.dumps({"last_base_dir": folder}, ensure_ascii=False, indent=2),
                encoding="utf-8",
            )
        except Exception:
            pass

    def _open_project_folder(self):
        cfg = self._collect_config_from_ui()
        target = cfg.resolve_project_root()
        if not target.exists():
            target = Path(cfg.base_dir or ".")
        if not target.exists():
            messagebox.showinfo("Папка не існує", f"Папка ще не створена:\n{target}")
            return
        try:
            os.startfile(str(target))  # Windows Explorer
        except Exception as exc:
            messagebox.showinfo("Шлях до папки", f"{target}\n({exc})")

    # ------------------------------------------------------------------
    # Синхронизация UI <-> ProjectConfig
    # ------------------------------------------------------------------
    def _load_config_into_ui(self, cfg: ProjectConfig):
        self.v_proj_num.set(cfg.project_number)
        self.v_short_name.set(cfg.short_name)
        self.v_customer.set(cfg.customer)
        self.v_executor.set(cfg.executor)
        self.v_addr1.set(cfg.address1)
        self.v_addr2.set(cfg.address2)
        self.v_phase.set(cfg.phase)
        self.v_milestone.set(cfg.milestone)

        self.t_proj_name.delete("1.0", "end")
        self.t_proj_name.insert("1.0", cfg.project_name)

        self.v_gip.set(cfg.signatories.gip)
        self.v_checked.set(cfg.signatories.checked_by)
        self.v_dev.set(cfg.signatories.developed_by)
        self.v_norm.set(cfg.signatories.norm_control)
        self.v_date.set(cfg.signatories.date_str)
        self.v_stage.set(cfg.signatories.stage)

        saved_dir = self._load_last_base_dir()
        self.v_base_dir.set(saved_dir or cfg.base_dir)
        self.v_def_fmt.set(cfg.default_paper_format if cfg.default_paper_format in PAPER_FORMATS else DEFAULT_PAPER_FORMAT)
        self.v_template.set(cfg.template_dwt)
        self.v_tpl_layout.set(cfg.template_layout_name)
        self.v_create_proj_sub.set(cfg.create_project_subfolder)
        self.v_create_res.set(cfg.create_res_folder)
        self.v_full_sub_names.set(cfg.full_subset_folder_names)
        self.v_one_dwg_per_subset.set(cfg.one_dwg_per_subset)
        self.v_close_dwg.set(cfg.close_dwg_after_save)
        self.v_gen_stamp.set(cfg.generate_stamp)
        self.v_show_total.set(cfg.show_total_sheets_in_stamp)
        self.v_open_dst.set(cfg.open_dst_in_autocad)

        self.subsets = cfg.subsets
        self._refresh_tree()
        self._update_summary()

    def _collect_config_from_ui(self) -> ProjectConfig:
        return ProjectConfig(
            project_number=self.v_proj_num.get().strip(),
            short_name=self.v_short_name.get().strip(),
            project_name=self.t_proj_name.get("1.0", "end").strip(),
            customer=self.v_customer.get().strip(),
            executor=self.v_executor.get().strip(),
            address1=self.v_addr1.get().strip(),
            address2=self.v_addr2.get().strip(),
            phase=self.v_phase.get().strip(),
            milestone=self.v_milestone.get().strip(),
            base_dir=self.v_base_dir.get().strip(),
            create_project_subfolder=self.v_create_proj_sub.get(),
            create_res_folder=self.v_create_res.get(),
            full_subset_folder_names=self.v_full_sub_names.get(),
            one_dwg_per_subset=self.v_one_dwg_per_subset.get(),
            close_dwg_after_save=self.v_close_dwg.get(),
            template_dwt=self.v_template.get().strip(),
            template_layout_name=self.v_tpl_layout.get().strip(),
            generate_stamp=self.v_gen_stamp.get(),
            default_paper_format=self.v_def_fmt.get(),
            show_total_sheets_in_stamp=self.v_show_total.get(),
            open_dst_in_autocad=self.v_open_dst.get(),
            signatories=SignatoriesConfig(
                gip=self.v_gip.get().strip(),
                checked_by=self.v_checked.get().strip(),
                developed_by=self.v_dev.get().strip(),
                norm_control=self.v_norm.get().strip(),
                date_str=self.v_date.get().strip(),
                stage=self.v_stage.get().strip(),
            ),
            subsets=self.subsets,
        )

    def _refresh_tree(self):
        self.tree.delete(*self.tree.get_children())
        self._item_map.clear()

        for s_idx, sub in enumerate(self.subsets):
            sub_iid = self.tree.insert(
                "",
                "end",
                text=sub.display_name,
                values=("", f"Аркушів: {len(sub.sheets)}", "", ""),
                open=True,
            )
            self._item_map[sub_iid] = ("subset", s_idx, -1)
            for sh_idx, sh in enumerate(sub.sheets):
                sh_iid = self.tree.insert(
                    sub_iid,
                    "end",
                    text=sh.get_layout_name(sub.code),
                    values=(sh.number, sh.description, sh.revision_number, sh.paper_format),
                )
                self._item_map[sh_iid] = ("sheet", s_idx, sh_idx)

    def _update_summary(self):
        cfg = self._collect_config_from_ui()
        root = cfg.resolve_project_root()
        total_sheets = sum(len(s.sheets) for s in cfg.subsets)
        mode_txt = "Генерація рамки та штампа скриптом" if cfg.generate_stamp else "Тільки копіювання шаблону"
        self.summary_var.set(
            f"Назва підшивки: {cfg.sheetset_name}\n"
            f"Папка проєкту:  {root}\n"
            f"Файл підшивки:  {root / cfg.dst_filename}\n"
            f"Розділів: {len(cfg.subsets)}   |   Всього аркушів: {total_sheets}   |   Режим штампа: {mode_txt}"
        )

    # ------------------------------------------------------------------
    # Обработчики событий
    # ------------------------------------------------------------------
    def _on_tab_changed(self, _event=None):
        self._update_summary()

    def _browse_base_dir(self):
        cur = self.v_base_dir.get().strip()
        initial = cur if cur and os.path.isdir(cur) else None
        path = filedialog.askdirectory(title="Виберіть базову папку для проєкту", initialdir=initial)
        if path:
            norm = os.path.normpath(path)
            self.v_base_dir.set(norm)
            self._save_last_base_dir(norm)
            self._update_summary()

    def _browse_template(self):
        path = filedialog.askopenfilename(
            title="Виберіть шаблон AutoCAD (.dwt або .dwg)",
            filetypes=[("AutoCAD Template / Drawing", "*.dwt *.dwg"), ("Усі файли", "*.*")],
        )
        if path:
            self.v_template.set(path)

    def _on_load_sample(self):
        self._load_config_into_ui(build_sample_project())

    def _on_open_json(self):
        path = filedialog.askopenfilename(
            title="Відкрити конфігурацію проєкту",
            filetypes=[("JSON", "*.json"), ("Усі файли", "*.*")],
        )
        if not path:
            return
        try:
            cfg = ProjectConfig.load_json(path)
            self._load_config_into_ui(cfg)
        except Exception as exc:
            messagebox.showerror("Помилка", f"Не вдалося завантажити JSON:\n{exc}")

    def _on_save_json(self):
        path = filedialog.asksaveasfilename(
            title="Зберегти конфігурацію проєкту",
            defaultextension=".json",
            filetypes=[("JSON", "*.json")],
        )
        if not path:
            return
        try:
            self._collect_config_from_ui().save_json(path)
            messagebox.showinfo("Збережено", f"Конфігурацію збережено у:\n{path}")
        except Exception as exc:
            messagebox.showerror("Помилка", f"Не вдалося зберегти JSON:\n{exc}")

    def _on_paste_table(self):
        dlg = PasteTableDialog(self, default_format=self.v_def_fmt.get())
        self.wait_window(dlg)
        if not dlg.result:
            return
        new_subsets, detected_proj, replace = dlg.result
        if replace:
            self.subsets = new_subsets
        else:
            self.subsets.extend(new_subsets)
        if detected_proj and not self.v_proj_num.get().strip():
            self.v_proj_num.set(detected_proj)
        self._refresh_tree()
        self._update_summary()

    def _on_import_file(self):
        path = filedialog.askopenfilename(
            title="Імпорт таблиці складу проєкту",
            filetypes=[("Excel / CSV", "*.xlsx *.xlsm *.csv"), ("Усі файли", "*.*")],
        )
        if not path:
            return
        try:
            new_subsets, detected_proj = load_table_from_file(path, default_paper_format=self.v_def_fmt.get())
            if not new_subsets:
                messagebox.showwarning("Порожньо", "У файлі не знайдено розділів або аркушів.")
                return
            self.subsets = new_subsets
            if detected_proj and not self.v_proj_num.get().strip():
                self.v_proj_num.set(detected_proj)
            self._refresh_tree()
            self._update_summary()
        except Exception as exc:
            messagebox.showerror("Помилка імпорту", str(exc))

    def _on_add_subset(self):
        dlg = SubsetEditDialog(self)
        self.wait_window(dlg)
        if dlg.result:
            code, name = dlg.result
            self.subsets.append(SubsetConfig(code=code, name=name))
            self._refresh_tree()

    def _on_add_sheet(self):
        if not self.subsets:
            messagebox.showinfo("Немає розділів", "Спочатку додайте хоча б один розділ.")
            return
        sel = self.tree.selection()
        target_s_idx = len(self.subsets) - 1
        if sel and sel[0] in self._item_map:
            _, target_s_idx, _ = self._item_map[sel[0]]

        sub = self.subsets[target_s_idx]
        next_num = str(len(sub.sheets) + 1)
        next_rev = ""
        if sub.sheets and sub.sheets[-1].revision_number.isdigit():
            next_rev = str(int(sub.sheets[-1].revision_number) + 1)

        draft = SheetConfig(
            number=next_num,
            description="",
            revision_number=next_rev,
            paper_format=self.v_def_fmt.get(),
        )
        dlg = SheetEditDialog(self, sheet=draft, default_format=self.v_def_fmt.get())
        self.wait_window(dlg)
        if dlg.result:
            sub.sheets.append(dlg.result)
            self._refresh_tree()

    def _on_edit_selected(self):
        sel = self.tree.selection()
        if not sel or sel[0] not in self._item_map:
            return
        kind, s_idx, sh_idx = self._item_map[sel[0]]
        if kind == "subset":
            sub = self.subsets[s_idx]
            dlg = SubsetEditDialog(self, code=sub.code, name=sub.name)
            self.wait_window(dlg)
            if dlg.result:
                sub.code, sub.name = dlg.result
                self._refresh_tree()
        else:
            sh = self.subsets[s_idx].sheets[sh_idx]
            dlg = SheetEditDialog(self, sheet=sh, default_format=self.v_def_fmt.get())
            self.wait_window(dlg)
            if dlg.result:
                self.subsets[s_idx].sheets[sh_idx] = dlg.result
                self._refresh_tree()

    def _on_delete_selected(self):
        sel = self.tree.selection()
        if not sel:
            return
        # Удаляем с конца, чтобы не сбить индексы
        items = [self._item_map[iid] for iid in sel if iid in self._item_map]
        sheets_to_del = sorted([(s, sh) for k, s, sh in items if k == "sheet"], reverse=True)
        subsets_to_del = sorted({s for k, s, _ in items if k == "subset"}, reverse=True)

        for s_idx, sh_idx in sheets_to_del:
            if s_idx not in subsets_to_del and 0 <= s_idx < len(self.subsets):
                if 0 <= sh_idx < len(self.subsets[s_idx].sheets):
                    del self.subsets[s_idx].sheets[sh_idx]

        for s_idx in subsets_to_del:
            if 0 <= s_idx < len(self.subsets):
                del self.subsets[s_idx]

        self._refresh_tree()

    def _on_apply_bulk_format(self):
        fmt = self.v_bulk_fmt.get()
        sel = self.tree.selection()
        if not sel:
            messagebox.showinfo("Не вибрано", "Виберіть один або кілька аркушів чи розділ у списку.")
            return
        for iid in sel:
            if iid not in self._item_map:
                continue
            kind, s_idx, sh_idx = self._item_map[iid]
            if kind == "subset":
                for sh in self.subsets[s_idx].sheets:
                    sh.paper_format = fmt
            else:
                self.subsets[s_idx].sheets[sh_idx].paper_format = fmt
        self._refresh_tree()

    def _on_apply_all_format(self):
        fmt = self.v_bulk_fmt.get()
        for sub in self.subsets:
            for sh in sub.sheets:
                sh.paper_format = fmt
        self._refresh_tree()

    # ------------------------------------------------------------------
    # Запуск генерации в отдельном потоке
    # ------------------------------------------------------------------
    def _append_log(self, msg: str):
        self.log_text.configure(state="normal")
        self.log_text.insert("end", msg + "\n")
        self.log_text.see("end")
        self.log_text.configure(state="disabled")

    def _start_build(self, folders_only: bool):
        if self._is_running:
            return
        cfg = self._collect_config_from_ui()
        if not cfg.base_dir:
            messagebox.showwarning("Вкажіть папку", "На вкладці 1 вкажіть базову папку для збереження проєкту.")
            return
        if not cfg.subsets:
            messagebox.showwarning("Немає розділів", "На вкладці 2 додайте хоча б один розділ з аркушами.")
            return

        self._is_running = True
        self.btn_run_all.configure(state="disabled")
        self.btn_run_folders.configure(state="disabled")
        self.progress["value"] = 0
        self.log_text.configure(state="normal")
        self.log_text.delete("1.0", "end")
        self.log_text.configure(state="disabled")

        def worker():
            try:
                result_path = build_project(
                    cfg,
                    folders_only=folders_only,
                    log=lambda m: self._msg_queue.put(("log", m)),
                    progress=lambda c, t, s: self._msg_queue.put(("prog", (c, t, s))),
                )
                self._msg_queue.put(("done", str(result_path)))
            except Exception as exc:
                self._msg_queue.put(("error", str(exc)))

        threading.Thread(target=worker, daemon=True).start()

    def _poll_queue(self):
        try:
            while True:
                kind, payload = self._msg_queue.get_nowait()
                if kind == "log":
                    self._append_log(payload)
                elif kind == "prog":
                    cur, tot, status = payload
                    self.progress["maximum"] = max(tot, 1)
                    self.progress["value"] = cur
                    self.status_var.set(status)
                elif kind == "done":
                    self._is_running = False
                    self.btn_run_all.configure(state="normal")
                    self.btn_run_folders.configure(state="normal")
                    self._append_log(f"\n=== УСПІШНО ЗАВЕРШЕНО ===\nРезультат: {payload}")
                    messagebox.showinfo("Готово", f"Проєкт успішно створено!\n\n{payload}")
                elif kind == "error":
                    self._is_running = False
                    self.btn_run_all.configure(state="normal")
                    self.btn_run_folders.configure(state="normal")
                    self.status_var.set("Помилка виконання.")
                    self._append_log(f"\n[ПОМИЛКА] {payload}")
                    messagebox.showerror("Помилка", payload)
        except queue.Empty:
            pass
        self.after(100, self._poll_queue)


def main():
    app = SheetSetBuilderApp()
    app.mainloop()


if __name__ == "__main__":
    main()
