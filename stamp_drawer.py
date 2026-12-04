# -*- coding: utf-8 -*-
"""
Генерация рамки, бокового штампа, номера страницы и основного напису (штампа)
185x55 мм (ДСТУ Б А.2.4-4:2009 / Форма 3) в пространстве листа AutoCAD (Paper Space)
с динамическими полями подшивки (%<\\AcSm ...>%).

Поддерживаются форматы A4, A3, A2 (вертикальные и горизонтальные).
"""

from __future__ import annotations

import time
from typing import Callable, Optional

from models import PAPER_FORMATS, ProjectConfig, SheetConfig, SubsetConfig

try:
    import pythoncom
    import win32com.client
except ImportError:  # Позволяет импортировать модуль для тестов без Windows/pywin32
    pythoncom = None
    win32com = None


def _com_retry(fn, retries: int = 12, delay: float = 0.25):
    """Повторяет COM-вызов при временной занятости AutoCAD (MDI переключение / синхронизация)."""
    last_exc = None
    for _ in range(retries):
        try:
            return fn()
        except Exception as exc:
            hresult = getattr(exc, "hresult", None)
            msg = str(exc)
            if (
                hresult in (-2147418111, -2147417846)
                or "Call was rejected by callee" in msg
                or isinstance(exc, AttributeError)
            ):
                last_exc = exc
                time.sleep(delay)
                continue
            raise
    raise last_exc


# Константы AutoCAD COM
AC_MILLIMETERS = 1
AC_PLOT_LAYOUT = 5
AC_SCALE_1_1 = 16  # В AutoCAD AcPlotScale: ac1_1 = 16 (а 1 — это 1/128"=1'!)
AC_ROT_0 = 0
AC_ROT_90 = 1

AC_ATTACH_MIDDLE_LEFT = 4
AC_ATTACH_MIDDLE_CENTER = 5
AC_ATTACH_MIDDLE_RIGHT = 6

LNWT_THICK = 50   # 0.50 мм (основная линия рамки и штампа)
LNWT_THIN = 25    # 0.25 мм (тонкая линия)
LNWT_CUT = 13     # 0.13 мм (внешняя рамка формата)

LAYER_THICK = "KBM_Frame_Thick"
LAYER_THIN = "KBM_Frame_Thin"
LAYER_TEXT = "KBM_Stamp_Text"
TEXT_STYLE_NAME = "KBM_ISOCPEUR"


def _pt(x: float, y: float, z: float = 0.0):
    """Возвращает 3D-точку в формате COM VARIANT array of double."""
    return win32com.client.VARIANT(
        pythoncom.VT_ARRAY | pythoncom.VT_R8,
        (float(x), float(y), float(z)),
    )


def _pt2d(x: float, y: float):
    """Возвращает 2D-точку в формате COM VARIANT array of double."""
    return win32com.client.VARIANT(
        pythoncom.VT_ARRAY | pythoncom.VT_R8,
        (float(x), float(y)),
    )


def _ensure_layer(doc, name: str, lineweight: int, color: int = 7) -> None:
    layers = _com_retry(lambda: doc.Layers)
    try:
        layer = layers.Item(name)
    except Exception:
        layer = _com_retry(lambda: layers.Add(name))
    try:
        layer.Lineweight = lineweight
        layer.color = color
    except Exception:
        pass


def _ensure_text_style(doc) -> str:
    """Создаёт/настраивает стиль текста ISOCPEUR (с поддержкой української кирилиці)."""
    styles = _com_retry(lambda: doc.TextStyles)
    try:
        style = styles.Item(TEXT_STYLE_NAME)
    except Exception:
        style = _com_retry(lambda: styles.Add(TEXT_STYLE_NAME))
    try:
        style.SetFont("ISOCPEUR", False, False, 204, 0)
    except Exception:
        try:
            style.SetFont("Arial", False, False, 204, 0)
        except Exception:
            pass
    return TEXT_STYLE_NAME


def _add_line(pspace, x1: float, y1: float, x2: float, y2: float, layer: str):
    line = _com_retry(lambda: pspace.AddLine(_pt(x1, y1), _pt(x2, y2)))
    line.Layer = layer
    return line


def _add_rect(pspace, x1: float, y1: float, x2: float, y2: float, layer: str):
    _add_line(pspace, x1, y1, x2, y1, layer)
    _add_line(pspace, x2, y1, x2, y2, layer)
    _add_line(pspace, x2, y2, x1, y2, layer)
    _add_line(pspace, x1, y2, x1, y1, layer)


def _add_mtext(
    pspace,
    x: float,
    y: float,
    width: float,
    height: float,
    text: str,
    align: int = AC_ATTACH_MIDDLE_CENTER,
    layer: str = LAYER_TEXT,
    style_name: str = TEXT_STYLE_NAME,
    rotation: float = 0.0,
):
    """Создаёт MText с корректной привязкой (AttachmentPoint + повторная установка InsertionPoint)."""
    if not text:
        return None
    mt = _com_retry(lambda: pspace.AddMText(_pt(x, y), float(width), str(text)))
    mt.Layer = layer
    mt.StyleName = style_name
    mt.Height = float(height)
    mt.AttachmentPoint = align
    mt.InsertionPoint = _pt(x, y)
    if rotation:
        mt.Rotation = float(rotation)
    try:
        mt.LineSpacingFactor = 0.95
    except Exception:
        pass
    return mt


def _find_canonical_media(layout, width_mm: float, height_mm: float, size_code: str):
    """
    Ищет наиболее подходящий размер бумаги ISO в списке доступных медиа плоттера.
    Возвращает (media_name, plot_rotation).
    """
    try:
        media_list = list(layout.GetCanonicalMediaNames())
    except Exception:
        return None, AC_ROT_0

    w_str = f"{int(round(width_mm))}"
    h_str = f"{int(round(height_mm))}"

    # Приоритет 1: ISO_full_bleed точно (W x H) -> rotation 0
    for prefix in ("ISO_full_bleed_", "ISO_expand_", "ISO_"):
        for m in media_list:
            if m.startswith(prefix) and f"{size_code}_" in m:
                if f"({w_str}." in m and f"x_{h_str}." in m:
                    return m, AC_ROT_0

    # Приоритет 2: ISO_full_bleed повернутый (H x W) -> rotation 90
    for prefix in ("ISO_full_bleed_", "ISO_expand_", "ISO_"):
        for m in media_list:
            if m.startswith(prefix) and f"{size_code}_" in m:
                if f"({h_str}." in m and f"x_{w_str}." in m:
                    return m, AC_ROT_90

    # Приоритет 3: любой ISO подходящего формата A4/A3/A2
    for m in media_list:
        if f"ISO_full_bleed_{size_code}" in m or f"ISO_{size_code}" in m:
            rot = AC_ROT_90 if width_mm > height_mm else AC_ROT_0
            return m, rot

    return None, AC_ROT_0


def configure_layout_page_setup(
    doc,
    layout,
    paper_format: str,
    log: Optional[Callable[[str], None]] = None,
) -> tuple[float, float]:
    """
    Настраивает параметры листа (DWG To PDF.pc3, миллиметры, строго 1:1, нужный формат A4/A3/A2).
    Возвращает (width_mm, height_mm).
    """
    width_mm, height_mm, size_code = PAPER_FORMATS.get(
        paper_format, (420.0, 297.0, "A3")
    )

    try:
        doc.SetVariable("MEASUREMENT", 1)  # Метрическая система
        doc.SetVariable("INSUNITS", 4)     # Миллиметры
    except Exception:
        pass

    try:
        _com_retry(lambda: setattr(layout, "ConfigName", "DWG To PDF.pc3"))
        _com_retry(lambda: layout.RefreshPlotDeviceInfo())
    except Exception as exc:
        if log:
            log(f"  [!] Не вдалося встановити плотер 'DWG To PDF.pc3': {exc}")

    media, rot = _find_canonical_media(layout, width_mm, height_mm, size_code)
    if media:
        try:
            _com_retry(lambda: setattr(layout, "CanonicalMediaName", media))
            _com_retry(lambda: setattr(layout, "PaperUnits", AC_MILLIMETERS))
            _com_retry(lambda: setattr(layout, "PlotRotation", rot))
            _com_retry(lambda: setattr(layout, "PlotType", AC_PLOT_LAYOUT))
            _com_retry(lambda: setattr(layout, "UseStandardScale", False))
            _com_retry(lambda: layout.SetCustomScale(1.0, 1.0))  # Строго 1 мм паперу = 1 одиниця креслення
            _com_retry(lambda: setattr(layout, "PlotOrigin", _pt2d(0.0, 0.0)))
        except Exception as exc:
            if log:
                log(f"  [!] Попередження налаштування паперу ({media}): {exc}")

    return width_mm, height_mm


def clear_default_viewports(pspace) -> None:
    """Удаляет стандартный видовой экран на новом листе (кроме системного Paper Space viewport)."""
    try:
        count = pspace.Count
        # Первый PViewport (индекс 0) — это сам лист, его удалять нельзя.
        seen_pvp = 0
        to_delete = []
        for i in range(count):
            ent = pspace.Item(i)
            if ent.ObjectName == "AcDbViewport":
                seen_pvp += 1
                if seen_pvp > 1:
                    to_delete.append(ent)
        for ent in to_delete:
            try:
                ent.Delete()
            except Exception:
                pass
    except Exception:
        pass


def draw_frame_and_stamp(
    doc,
    layout,
    project: ProjectConfig,
    subset: SubsetConfig,
    sheet: SheetConfig,
    log: Optional[Callable[[str], None]] = None,
) -> None:
    """
    Отрисовывает в пространстве указанного листа:
      1. Настройку формата бумаги (A4/A3/A2, вертикальный или горизонтальный).
      2. Внешнюю рамку формата и внутреннюю рамку (20 мм слева, по 5 мм сверху/справа/снизу).
      3. Боковой штамп (Інв. № оригін. / Підпис і дата / Взам. інв. №).
      4. Верхний правый блок сквозной нумерации страниц (%<\\AcSm Sheet.RevisionNumber>%).
      5. Основной напис (штамп 185x55 мм, Форма 3 ДСТУ Б А.2.4-4:2009) с полями подшивки.
    """
    width_mm, height_mm = configure_layout_page_setup(doc, layout, sheet.paper_format, log=log)

    _ensure_layer(doc, LAYER_THICK, LNWT_THICK, color=7)
    _ensure_layer(doc, LAYER_THIN, LNWT_THIN, color=7)
    _ensure_layer(doc, LAYER_TEXT, LNWT_THIN, color=7)
    style = _ensure_text_style(doc)

    pspace = layout.Block
    clear_default_viewports(pspace)

    # 1. Внешняя рамка формата (0,0)-(W,H) и внутренняя рабочая рамка (20,5)-(W-5,H-5)
    _add_rect(pspace, 0.0, 0.0, width_mm, height_mm, LAYER_THIN)
    x_left, y_bot = 20.0, 5.0
    x_right, y_top = width_mm - 5.0, height_mm - 5.0
    _add_rect(pspace, x_left, y_bot, x_right, y_top, LAYER_THICK)

    # 2. Боковой штамп слева (x=8..20, y=5..150) — как на 6-м скриншоте
    if height_mm >= 160.0:
        bx1, bx2 = 8.0, 20.0
        bx_mid = 13.0
        _add_rect(pspace, bx1, 5.0, bx2, 150.0, LAYER_THICK)
        _add_line(pspace, bx_mid, 5.0, bx_mid, 150.0, LAYER_THIN)
        for by in (30.0, 65.0, 90.0):
            _add_line(pspace, bx1, by, bx2, by, LAYER_THIN)
        half_pi = 1.57079632679
        _add_mtext(pspace, 10.5, 17.5, 24.0, 1.9, "Інв. № оригін.", AC_ATTACH_MIDDLE_CENTER, LAYER_TEXT, style, half_pi)
        _add_mtext(pspace, 10.5, 47.5, 34.0, 1.9, "Підпис і дата", AC_ATTACH_MIDDLE_CENTER, LAYER_TEXT, style, half_pi)
        _add_mtext(pspace, 10.5, 77.5, 24.0, 1.9, "Взам. інв. №", AC_ATTACH_MIDDLE_CENTER, LAYER_TEXT, style, half_pi)

    # 3. Верхний правый блок сквозной нумерации страниц (как [75] на 6-м скриншоте)
    if sheet.revision_number.strip():
        px1, py1 = x_right - 12.0, y_top - 6.0
        _add_rect(pspace, px1, py1, x_right, y_top, LAYER_THIN)
        _add_mtext(
            pspace,
            (px1 + x_right) / 2.0,
            (py1 + y_top) / 2.0,
            11.0,
            2.5,
            "%<\\AcSm Sheet.RevisionNumber>%",
            AC_ATTACH_MIDDLE_CENTER,
            LAYER_TEXT,
            style,
        )

    # 4. Основной напис (штамп 185 x 55 мм) в правом нижнем углу внутренней рамки
    sx = x_right - 185.0
    sy = y_bot

    # Внешний контур штампа
    _add_rect(pspace, sx, sy, sx + 185.0, sy + 55.0, LAYER_THICK)

    # Главный вертикальный разделитель (левая таблица 65 мм | правая часть 120 мм)
    _add_line(pspace, sx + 65.0, sy, sx + 65.0, sy + 55.0, LAYER_THICK)

    # --- Левая часть штампа (ширина 65 мм, 11 строк по 5 мм) ---
    # Вертикальные линии верхней части (строки изменений: y=30..55)
    # Колонки: 7 | 10 | 10 | 10 | 15 | 13  (сумма = 65 мм)
    for dx in (7.0, 17.0, 27.0, 37.0, 52.0):
        _add_line(pspace, sx + dx, sy + 30.0, sx + dx, sy + 55.0, LAYER_THICK)

    # Вертикальные линии нижней части (подписи: y=0..30)
    # Колонки: Роль (0..17) | Фамилия (17..37) | Подпись (37..52) | Дата (52..65)
    for dx in (17.0, 37.0, 52.0):
        _add_line(pspace, sx + dx, sy, sx + dx, sy + 30.0, LAYER_THICK)

    # Горизонтальные линии левой части (шаг 5 мм)
    for row_i in range(1, 11):
        ry = sy + row_i * 5.0
        # Линии над и под шапкой таблицы изменений (y=30 и y=35) — толстые
        lyr = LAYER_THICK if row_i in (6, 7) else LAYER_THIN
        _add_line(pspace, sx, ry, sx + 65.0, ry, lyr)

    # Шапка таблицы изменений (строка y=30..35)
    headers = [
        (3.5, 6.5, "Зм."),
        (12.0, 9.5, "Кільк."),
        (22.0, 9.5, "Аркуш"),
        (32.0, 9.5, "№док."),
        (44.5, 14.5, "Підпис"),
        (58.5, 12.5, "Дата"),
    ]
    for cx, cw, label in headers:
        _add_mtext(pspace, sx + cx, sy + 32.5, cw, 2.0, label, AC_ATTACH_MIDDLE_CENTER, LAYER_TEXT, style)

    # Подписи (4 нижние строки: y=15..20 ГІП, y=10..15 Перевірив, y=5..10 Розробив, y=0..5 Н.контроль)
    sig = project.signatories
    sig_rows = [
        (17.5, "ГІП", sig.gip),
        (12.5, "Перевірив", sig.checked_by),
        (7.5, "Розробив", sig.developed_by),
        (2.5, "Н.контроль", sig.norm_control),
    ]
    for cy, role_lbl, person in sig_rows:
        _add_mtext(pspace, sx + 0.8, sy + cy, 15.8, 2.1, role_lbl, AC_ATTACH_MIDDLE_LEFT, LAYER_TEXT, style)
        if person.strip():
            _add_mtext(pspace, sx + 18.0, sy + cy, 18.5, 2.2, person.strip(), AC_ATTACH_MIDDLE_LEFT, LAYER_TEXT, style)
        if sig.date_str.strip():
            _add_mtext(pspace, sx + 58.5, sy + cy, 12.0, 2.2, sig.date_str.strip(), AC_ATTACH_MIDDLE_CENTER, LAYER_TEXT, style)

    # --- Правая часть штампа (x=65..185, ширина 120 мм) ---
    # Горизонтальные линии: y=15, y=30, y=45
    _add_line(pspace, sx + 65.0, sy + 15.0, sx + 185.0, sy + 15.0, LAYER_THICK)
    _add_line(pspace, sx + 65.0, sy + 30.0, sx + 185.0, sy + 30.0, LAYER_THICK)
    _add_line(pspace, sx + 65.0, sy + 45.0, sx + 185.0, sy + 45.0, LAYER_THICK)

    # Вертикальный разделитель граф Стадія / Аркуш / Аркушів и организации (x=135, y=0..30)
    _add_line(pspace, sx + 135.0, sy, sx + 135.0, sy + 30.0, LAYER_THICK)
    # Горизонтальная линия под заголовками Стадія/Аркуш/Аркушів (y=25, x=135..185)
    _add_line(pspace, sx + 135.0, sy + 25.0, sx + 185.0, sy + 25.0, LAYER_THICK)
    # Вертикальные линии между Стадія (135..150), Аркуш (150..165), Аркушів (165..185)
    _add_line(pspace, sx + 150.0, sy + 15.0, sx + 150.0, sy + 30.0, LAYER_THICK)
    _add_line(pspace, sx + 165.0, sy + 15.0, sx + 165.0, sy + 30.0, LAYER_THICK)

    # Заголовки граф Стадія / Аркуш / Аркушів
    _add_mtext(pspace, sx + 142.5, sy + 27.5, 14.0, 2.1, "Стадія", AC_ATTACH_MIDDLE_CENTER, LAYER_TEXT, style)
    _add_mtext(pspace, sx + 157.5, sy + 27.5, 14.0, 2.1, "Аркуш", AC_ATTACH_MIDDLE_CENTER, LAYER_TEXT, style)
    _add_mtext(pspace, sx + 175.0, sy + 27.5, 19.0, 2.1, "Аркушів", AC_ATTACH_MIDDLE_CENTER, LAYER_TEXT, style)

    # Значения граф Стадія / Аркуш / Аркушів
    if sig.stage.strip():
        _add_mtext(pspace, sx + 142.5, sy + 20.0, 14.0, 3.5, sig.stage.strip(), AC_ATTACH_MIDDLE_CENTER, LAYER_TEXT, style)

    # Поле AutoCAD: Номер листа
    _add_mtext(
        pspace,
        sx + 157.5,
        sy + 20.0,
        14.0,
        3.5,
        "%<\\AcSm Sheet.Number>%",
        AC_ATTACH_MIDDLE_CENTER,
        LAYER_TEXT,
        style,
    )

    if project.show_total_sheets_in_stamp and subset.sheets:
        _add_mtext(
            pspace,
            sx + 175.0,
            sy + 20.0,
            19.0,
            3.5,
            str(len(subset.sheets)),
            AC_ATTACH_MIDDLE_CENTER,
            LAYER_TEXT,
            style,
        )

    # 1) Верхняя графа (y=45..55): Шифр проекта + код раздела (поле ProjectNumber + '-ГП')
    code_suffix = f"-{subset.code.strip()}" if subset.code.strip() else ""
    cipher_field = f"%<\\AcSm SheetSet.ProjectNumber>%{code_suffix}"
    cipher_len = len(project.project_number.strip()) + len(code_suffix)
    cipher_h = 4.8 if cipher_len <= 26 else (4.0 if cipher_len <= 34 else 3.2)
    _add_mtext(pspace, sx + 125.0, sy + 50.0, 116.0, cipher_h, cipher_field, AC_ATTACH_MIDDLE_CENTER, LAYER_TEXT, style)

    # 2) Вторая графа (y=30..45, 120x15 мм): Наименование объекта (автоподбор высоты под длину текста)
    proj_len = len(project.project_name.strip())
    if proj_len <= 85:
        proj_h, proj_ls = 2.4, 0.90
    elif proj_len <= 135:
        proj_h, proj_ls = 2.1, 0.86
    elif proj_len <= 200:
        proj_h, proj_ls = 1.85, 0.84
    else:
        proj_h, proj_ls = 1.6, 0.82
    proj_name_field = '%<\\AcSm SheetSet.ProjectName \\f "%tc1">%'
    mt_proj = _add_mtext(pspace, sx + 125.0, sy + 37.5, 116.0, proj_h, proj_name_field, AC_ATTACH_MIDDLE_CENTER, LAYER_TEXT, style)
    if mt_proj is not None:
        try:
            mt_proj.LineSpacingFactor = proj_ls
        except Exception:
            pass

    # 3) Третья графа слева (y=15..30, x=65..135, 70x15 мм): Название раздела
    sub_name = subset.name.strip().upper()
    sub_h = 3.0 if len(sub_name) <= 28 else (2.4 if len(sub_name) <= 55 else 2.0)
    _add_mtext(
        pspace,
        sx + 100.0,
        sy + 22.5,
        66.0,
        sub_h,
        sub_name,
        AC_ATTACH_MIDDLE_CENTER,
        LAYER_TEXT,
        style,
    )

    # 4) Нижняя графа слева (y=0..15, x=65..135, 70x15 мм): Описание листа (автоподбор высоты)
    desc_len = len(sheet.description.strip())
    desc_h = 2.6 if desc_len <= 45 else (2.15 if desc_len <= 85 else 1.8)
    sheet_desc_field = '%<\\AcSm Sheet.Description \\f "%tc1">%'
    mt_desc = _add_mtext(pspace, sx + 100.0, sy + 7.5, 66.0, desc_h, sheet_desc_field, AC_ATTACH_MIDDLE_CENTER, LAYER_TEXT, style)
    if mt_desc is not None:
        try:
            mt_desc.LineSpacingFactor = 0.88
        except Exception:
            pass

    # 5) Нижняя графа справа (y=0..15, x=135..185): Организация (поле Виконано, напр. ТОВ "КБМ")
    org_field = "%<\\AcSm SheetSet.Виконано>%"
    org_h = 3.5 if len(project.executor.strip()) <= 16 else 2.6
    _add_mtext(pspace, sx + 160.0, sy + 7.5, 48.0, org_h, org_field, AC_ATTACH_MIDDLE_CENTER, LAYER_TEXT, style)
