# -*- coding: utf-8 -*-
"""
Модели данных, форматы листов (А4, А3, А2), сохранение/загрузка JSON
и умный парсер таблиц состава проекта (из письма, Word, Excel, CSV).
"""

from __future__ import annotations

import csv
import json
import re
from dataclasses import dataclass, field, asdict
from pathlib import Path
from typing import Dict, List, Optional, Tuple


# Популярные форматы листов (ширина x высота в мм)
PAPER_FORMATS: Dict[str, Tuple[float, float, str]] = {
    "A4 Вертикальний (210x297)": (210.0, 297.0, "A4"),
    "A4 Горизонтальний (297x210)": (297.0, 210.0, "A4"),
    "A3 Горизонтальний (420x297)": (420.0, 297.0, "A3"),
    "A3 Вертикальний (297x420)": (297.0, 420.0, "A3"),
    "A2 Горизонтальний (594x420)": (594.0, 420.0, "A2"),
    "A2 Вертикальний (420x594)": (420.0, 594.0, "A2"),
}

DEFAULT_PAPER_FORMAT = "A3 Горизонтальний (420x297)"

# Транслитерация кодов разделов для имён листов (Layout), например ГП -> GP
CYR_TO_LAT = {
    "А": "A", "Б": "B", "В": "V", "Г": "G", "Ґ": "G", "Д": "D",
    "Е": "E", "Є": "YE", "Ж": "ZH", "З": "Z", "И": "Y", "І": "I",
    "Ї": "YI", "Й": "Y", "К": "K", "Л": "L", "М": "M", "Н": "N",
    "О": "O", "П": "P", "Р": "R", "С": "S", "Т": "T", "У": "U",
    "Ф": "F", "Х": "KH", "Ц": "TS", "Ч": "CH", "Ш": "SH", "Щ": "SHCH",
    "Ю": "YU", "Я": "YA", "Ь": "", "Ъ": "", "Ы": "Y", "Э": "E",
}


def sanitize_filename(name: str, replace_slash: str = "") -> str:
    """Очищает строку для безопасного использования в именах файлов и папок Windows."""
    s = name.replace("/", replace_slash).replace("\\", replace_slash)
    s = re.sub(r'[<>:"|?*]', "", s)
    s = re.sub(r"\s+", " ", s).strip()
    return s.rstrip(".")


def transliterate_code(code: str) -> str:
    """Преобразует код раздела (например, 'ГП' -> 'GP') для имени Layout в DWG."""
    out = []
    for ch in code.upper():
        if ch in CYR_TO_LAT:
            out.append(CYR_TO_LAT[ch])
        elif ch.isascii() and (ch.isalnum() or ch in "-_"):
            out.append(ch)
    return "".join(out) or "SH"


@dataclass
class SheetConfig:
    number: str
    description: str
    revision_number: str = ""  # Сквозная нумерация страниц (стор.8 -> "8")
    paper_format: str = DEFAULT_PAPER_FORMAT
    dwg_filename: str = ""     # Если пусто — генерируется автоматически
    layout_name: str = ""      # Если пусто — генерируется автоматически (напр. GP-1)

    def get_title(self, subset_code: str) -> str:
        """Название листа в подшивке, напр.: 'ГП - Загальні дані. Відомості загальних даних'."""
        if subset_code:
            return f"{subset_code} - {self.description}"
        return self.description

    def get_layout_name(self, subset_code: str) -> str:
        if self.layout_name.strip():
            return sanitize_filename(self.layout_name.strip(), "-")
        prefix = transliterate_code(subset_code) if subset_code else "SH"
        num_clean = sanitize_filename(self.number or "1", "-")
        return f"{prefix}-{num_clean}"

    def get_dwg_filename(self, subset_code: str) -> str:
        if self.dwg_filename.strip():
            fname = sanitize_filename(self.dwg_filename.strip(), "-")
            return fname if fname.lower().endswith(".dwg") else f"{fname}.dwg"
        num_clean = sanitize_filename(self.number or "1", "-")
        code_clean = sanitize_filename(subset_code, "-")
        desc_short = sanitize_filename(self.description, "-")[:60].strip()
        if code_clean:
            base = f"{num_clean} - {code_clean} - {desc_short}"
        else:
            base = f"{num_clean} - {desc_short}"
        return f"{base}.dwg"


@dataclass
class SubsetConfig:
    code: str   # Напр. "ГП"
    name: str   # Напр. "Генеральний план"
    sheets: List[SheetConfig] = field(default_factory=list)

    @property
    def display_name(self) -> str:
        if self.code and self.name:
            return f"{self.code} - {self.name}"
        return self.name or self.code

    def folder_name(self, use_full_name: bool = True) -> str:
        raw = self.display_name if use_full_name else (self.code or self.name)
        return sanitize_filename(raw, "-")


@dataclass
class SignatoriesConfig:
    gip: str = "Зенченко"
    checked_by: str = "Зенченко"
    developed_by: str = "Семеренко"
    norm_control: str = "Скороход"
    date_str: str = "09.26"
    stage: str = "РП"


@dataclass
class ProjectConfig:
    # Основные данные проекта
    project_number: str = ""            # Напр. "44672976-09/07-2026"
    short_name: str = ""                # Напр. "Гнідин"
    project_name: str = ""              # Полное наименование объекта
    customer: str = ""                  # Заказчик
    executor: str = 'ТОВ "КБМ"'         # Виконано
    address1: str = ""                  # Проект - адрес 1
    address2: str = ""                  # Проект - адрес 2
    phase: str = ""                     # Фаза проекта
    milestone: str = ""                 # Этап проекта

    # Пути и настройки генерации
    base_dir: str = ""                  # Родительская папка (куда создастся папка проекта)
    create_project_subfolder: bool = True
    create_res_folder: bool = True
    full_subset_folder_names: bool = True  # True: "ГП - Генеральний план", False: "ГП"
    one_dwg_per_subset: bool = True        # True: 1 DWG = 1 розділ (аркуші як вкладки Layout)
    close_dwg_after_save: bool = False     # False: залишати створені креслення відкритими в AutoCAD
    template_dwt: str = ""              # Опциональный .dwt/.dwg шаблон
    template_layout_name: str = ""      # Имя листа в шаблоне (если пусто — первый Paper Space)
    generate_stamp: bool = True         # Рисовать рамку и штамп скриптом
    default_paper_format: str = DEFAULT_PAPER_FORMAT
    show_total_sheets_in_stamp: bool = False  # Заполнять ли графу "Аркушів"
    open_dst_in_autocad: bool = True    # Открыть созданную подшивку в AutoCAD

    # Подписи штампа
    signatories: SignatoriesConfig = field(default_factory=SignatoriesConfig)

    # Разделы и листы
    subsets: List[SubsetConfig] = field(default_factory=list)

    @property
    def sheetset_name(self) -> str:
        parts = [p for p in [self.project_number.strip(), self.short_name.strip()] if p]
        return " - ".join(parts) if parts else "Нова підшивка"

    @property
    def project_number_clean(self) -> str:
        """Номер проекта без слешей (для имени файла .dst и папки)."""
        return sanitize_filename(self.project_number, "")

    @property
    def dst_filename(self) -> str:
        num = self.project_number_clean
        short = sanitize_filename(self.short_name, "-")
        if num and short:
            return f"{num} ({short}).dst"
        if num:
            return f"{num}.dst"
        if short:
            return f"{short}.dst"
        return "Project.dst"

    def resolve_project_root(self) -> Path:
        base = Path(self.base_dir.strip() or ".")
        if not self.create_project_subfolder:
            return base
        num = self.project_number_clean
        short = sanitize_filename(self.short_name, "-")
        folder = " ".join(p for p in [num, short] if p) or "NewProject"
        return base / folder

    def custom_properties(self) -> Dict[str, str]:
        """Дополнительные свойства подшивки (как на скриншоте Свойства подшивки)."""
        return {
            "Виконано": self.executor,
            "Заказчик": self.customer,
            "Имя проекта": self.short_name,
            "Номер проекта": self.project_number_clean,
            "Проект - адрес 1": self.address1,
            "Проект - адрес 2": self.address2,
        }

    def to_dict(self) -> dict:
        return asdict(self)

    def save_json(self, path: str | Path) -> None:
        Path(path).write_text(
            json.dumps(self.to_dict(), ensure_ascii=False, indent=2),
            encoding="utf-8",
        )

    @classmethod
    def from_dict(cls, data: dict) -> "ProjectConfig":
        sig_data = data.get("signatories") or {}
        sig = SignatoriesConfig(**{
            k: v for k, v in sig_data.items()
            if k in SignatoriesConfig.__dataclass_fields__
        })
        subsets: List[SubsetConfig] = []
        for s in data.get("subsets") or []:
            sheets = [
                SheetConfig(**{
                    k: v for k, v in sh.items()
                    if k in SheetConfig.__dataclass_fields__
                })
                for sh in (s.get("sheets") or [])
            ]
            subsets.append(SubsetConfig(
                code=s.get("code", ""),
                name=s.get("name", ""),
                sheets=sheets,
            ))
        kwargs = {
            k: v for k, v in data.items()
            if k in cls.__dataclass_fields__ and k not in ("signatories", "subsets")
        }
        return cls(**kwargs, signatories=sig, subsets=subsets)

    @classmethod
    def load_json(cls, path: str | Path) -> "ProjectConfig":
        data = json.loads(Path(path).read_text(encoding="utf-8"))
        return cls.from_dict(data)


# ---------------------------------------------------------------------------
# Умный парсер таблиц состава проекта (из письма / Word / Excel / CSV)
# ---------------------------------------------------------------------------

_SECTION_CODE_RE = re.compile(
    r"^(?:(?P<proj>[\w/.\-]+?)-)?(?P<code>[А-ЯЁІЇЄҐA-Z]{2,6})$"
)
_PAGE_NUM_RE = re.compile(r"(?:стор\.?|стр\.?|арк\.?|p\.?|page)?\s*(\d+)", re.IGNORECASE)
_HEADER_WORDS = {"позначення", "обозначение", "найменування", "наименование", "аркуш", "лист", "примітки"}


def _extract_page_number(cell: str) -> str:
    m = _PAGE_NUM_RE.search(cell.strip())
    return m.group(1) if m else ""


def _parse_section_marker(col1: str) -> Tuple[Optional[str], Optional[str]]:
    """
    Пытается распознать в первой колонке строку раздела:
      '44672976-30/10-2026-ГП' -> ('44672976-30/10-2026', 'ГП')
      'ГП'                     -> (None, 'ГП')
    Возвращает (detected_project_number, section_code) или (None, None).
    """
    s = col1.strip().replace("–", "-").replace("—", "-")
    if not s or s.isdigit():
        return None, None
    m = _SECTION_CODE_RE.match(s)
    if not m:
        return None, None
    proj = m.group("proj")
    code = m.group("code")
    # Отсеиваем случайные слова вроде "Лист" или "Стор"
    if code.lower() in _HEADER_WORDS:
        return None, None
    return proj, code


def parse_table_rows(
    rows: List[List[str]],
    default_paper_format: str = DEFAULT_PAPER_FORMAT,
) -> Tuple[List[SubsetConfig], Optional[str]]:
    """
    Преобразует список строк (из буфера обмена, CSV или Excel) в список SubsetConfig.
    Также возвращает распознанный номер проекта (если встретился в кодах разделов).
    """
    subsets: List[SubsetConfig] = []
    current_subset: Optional[SubsetConfig] = None
    detected_proj_num: Optional[str] = None

    for raw_row in rows:
        cells = [str(c).strip() if c is not None else "" for c in raw_row]
        if not any(cells):
            continue

        # Пропускаем шапку таблицы
        low_cells = {c.lower() for c in cells if c}
        if low_cells and low_cells.issubset(_HEADER_WORDS):
            continue
        if len(cells) >= 2 and cells[0].lower() in _HEADER_WORDS and cells[1].lower() in _HEADER_WORDS:
            continue

        col1 = cells[0] if len(cells) > 0 else ""
        col2 = cells[1] if len(cells) > 1 else ""
        col3 = cells[2] if len(cells) > 2 else ""
        col4 = cells[3] if len(cells) > 3 else ""

        # Проверяем, не заголовок ли это раздела
        proj, sec_code = _parse_section_marker(col1)
        if sec_code and col2 and not col3:
            if proj and not detected_proj_num:
                detected_proj_num = proj
            current_subset = SubsetConfig(code=sec_code, name=col2)
            subsets.append(current_subset)
            continue

        # Вариант строки вида "ГП - Генеральний план" в одной ячейке
        if col1 and not col2 and not col3 and " - " in col1:
            left, right = col1.split(" - ", 1)
            proj2, sec_code2 = _parse_section_marker(left)
            if sec_code2:
                if proj2 and not detected_proj_num:
                    detected_proj_num = proj2
                current_subset = SubsetConfig(code=sec_code2, name=right.strip())
                subsets.append(current_subset)
                continue

        # Иначе это строка листа
        if current_subset is None:
            current_subset = SubsetConfig(code="ГП", name="Загальний розділ")
            subsets.append(current_subset)

        sheet_num = col1
        sheet_desc = col2
        rev_num = _extract_page_number(col3)
        paper_fmt = default_paper_format

        # Если 4-я колонка содержит формат (напр. "A4В", "A3Г", "A2")
        if col4:
            paper_fmt = match_paper_format(col4, default_paper_format)

        # Если в строке только 1-2 колонки и номер пуст — автоинкремент номера листа
        if not sheet_num:
            if current_subset.sheets:
                prev = current_subset.sheets[-1].number
                sheet_num = str(int(prev) + 1) if prev.isdigit() else str(len(current_subset.sheets) + 1)
            else:
                sheet_num = "1"

        if not sheet_desc:
            # Бывает, что описание попало в первую колонку, если таб потерялся
            continue

        current_subset.sheets.append(SheetConfig(
            number=sheet_num,
            description=sheet_desc,
            revision_number=rev_num,
            paper_format=paper_fmt,
        ))

    return subsets, detected_proj_num


def match_paper_format(text: str, default: str = DEFAULT_PAPER_FORMAT) -> str:
    """Сопоставляет короткую запись формата ('A4В', 'А3Г', 'A2 portrait') с ключом PAPER_FORMATS."""
    t = text.strip().upper().replace("А", "A")
    if text in PAPER_FORMATS:
        return text
    size = None
    for s in ("A4", "A3", "A2"):
        if s in t:
            size = s
            break
    if not size:
        return default
    is_vert = any(k in t for k in ("В", "V", "VERT", "PORTRAIT", "ВЕРТ", "КНИЖ"))
    is_horiz = any(k in t for k in ("Г", "H", "HORIZ", "LAND", "ГОРИЗ", "АЛЬБ"))
    if is_vert and not is_horiz:
        orient = "Вертикальний"
    elif is_horiz and not is_vert:
        orient = "Горизонтальний"
    else:
        orient = "Вертикальний" if size == "A4" else "Горизонтальний"
    for key in PAPER_FORMATS:
        if key.startswith(f"{size} {orient}"):
            return key
    return default


def parse_pasted_text(
    text: str,
    default_paper_format: str = DEFAULT_PAPER_FORMAT,
) -> Tuple[List[SubsetConfig], Optional[str]]:
    """
    Парсит текст, скопированный из письма, Word или Excel (разделитель — Tab или ';').
    """
    rows: List[List[str]] = []
    for line in text.splitlines():
        if not line.strip():
            continue
        if "\t" in line:
            rows.append(line.split("\t"))
        elif ";" in line:
            rows.append(line.split(";"))
        else:
            # Пробуем разделить по 2+ пробелам
            parts = re.split(r"\s{2,}", line.strip())
            rows.append(parts)
    return parse_table_rows(rows, default_paper_format=default_paper_format)


def load_table_from_file(
    file_path: str | Path,
    default_paper_format: str = DEFAULT_PAPER_FORMAT,
) -> Tuple[List[SubsetConfig], Optional[str]]:
    """Импорт состава проекта из .xlsx или .csv файла."""
    p = Path(file_path)
    ext = p.suffix.lower()
    rows: List[List[str]] = []

    if ext == ".csv":
        with p.open("r", encoding="utf-8-sig", newline="") as f:
            sample = f.read(2048)
            f.seek(0)
            delim = ";" if sample.count(";") > sample.count(",") else ","
            for row in csv.reader(f, delimiter=delim):
                rows.append(row)
    elif ext in (".xlsx", ".xlsm"):
        import openpyxl  # type: ignore

        wb = openpyxl.load_workbook(p, data_only=True, read_only=True)
        ws = wb.active
        for row in ws.iter_rows(values_only=True):
            rows.append(["" if v is None else str(v) for v in row])
        wb.close()
    else:
        raise ValueError(f"Непідтримуваний формат файлу: {ext}")

    return parse_table_rows(rows, default_paper_format=default_paper_format)


def build_sample_project() -> ProjectConfig:
    """Возвращает готовый пример проекта (на основе скриншотов КБМ)."""
    return ProjectConfig(
        project_number="44672976-09/07-2026",
        short_name="Гнідин",
        project_name=(
            "Нове будівництво двох водозабірних свердловин по вул. Паркова "
            "масив «Млиново» Гнідинської сільської ради Бориспільського району Київської області"
        ),
        customer="ТОВАРИСТВО З ОБМЕЖЕНОЮ ВІДПОВІДАЛЬНІСТЮ «РЕАЛЕНЕРГО»",
        executor='ТОВ "КБМ"',
        address1="вул. Паркова масив «Млиново» Гнідинської сільської ради Бориспільського району Київської області",
        address2="",
        base_dir=r"C:\Projects\2026",
        signatories=SignatoriesConfig(
            gip="Зенченко",
            checked_by="Зенченко",
            developed_by="Семеренко",
            norm_control="Скороход",
            date_str="09.26",
            stage="РП",
        ),
        subsets=[
            SubsetConfig(
                code="ГП",
                name="Генеральний план",
                sheets=[
                    SheetConfig("1", "Загальні дані. Відомості загальних даних", "75", "A3 Горизонтальний (420x297)"),
                    SheetConfig("2", "Оглядова карта району", "76", "A3 Горизонтальний (420x297)"),
                    SheetConfig("3", "Фрагмент генерального плану М1:500", "77", "A3 Горизонтальний (420x297)"),
                    SheetConfig("4", "Зони санітарної охорони св. №1", "78", "A3 Горизонтальний (420x297)"),
                    SheetConfig("5", "Зони санітарної охорони св. №2", "79", "A3 Горизонтальний (420x297)"),
                ],
            ),
            SubsetConfig(
                code="ВС",
                name="Водозабірна свердловина",
                sheets=[
                    SheetConfig("1", "Загальні дані. Відомості загальних даних", "80", "A3 Горизонтальний (420x297)"),
                    SheetConfig("2", "Карта опорних свердловин", "81", "A3 Горизонтальний (420x297)"),
                    SheetConfig("3", "Геологічний розріз по лінії А-Б", "82", "A3 Горизонтальний (420x297)"),
                    SheetConfig("4", "Характеристика опорних свердловин", "83", "A4 Вертикальний (210x297)"),
                    SheetConfig("5", "Геологічний розріз та конструкція свердловини №1 та №2", "84", "A2 Горизонтальний (594x420)"),
                ],
            ),
            SubsetConfig(
                code="ГЧ",
                name="Гідротехнічна частина",
                sheets=[
                    SheetConfig("1", "Загальні дані. Відомості загальних даних", "85", "A3 Горизонтальний (420x297)"),
                    SheetConfig("2", "Схема кріплення насосного агрегату св. №1 та св. №2", "86", "A3 Горизонтальний (420x297)"),
                ],
            ),
            SubsetConfig(
                code="ТХ",
                name="Технологічна частина",
                sheets=[
                    SheetConfig("1", "Загальні дані. Відомості загальних даних", "87", "A3 Горизонтальний (420x297)"),
                    SheetConfig("2", "Трубопроводи підземної насосної станції св. №1 та св. №2", "88", "A3 Горизонтальний (420x297)"),
                ],
            ),
            SubsetConfig(
                code="АБ",
                name="Архітектурно-будівельна частина",
                sheets=[
                    SheetConfig("1", "Загальні дані. Відомості загальних даних", "89", "A3 Горизонтальний (420x297)"),
                    SheetConfig("2", "Підземна насосна станція. Розріз 1-1. Специфікація", "90", "A3 Горизонтальний (420x297)"),
                ],
            ),
            SubsetConfig(
                code="ЕТР",
                name="Електротехнічні рішення",
                sheets=[
                    SheetConfig("1", "Загальні дані. Відомості загальних даних", "91", "A3 Горизонтальний (420x297)"),
                    SheetConfig("2", "Схема електрична принципова", "92", "A3 Горизонтальний (420x297)"),
                ],
            ),
        ],
    )
