# -*- coding: utf-8 -*-
"""
Движок автоматизации AutoCAD:
  - создание структуры папок проекта и разделов;
  - генерация DWG-файлов с нужными форматами листов и штампами (через AutoCAD COM);
  - создание подшивки (.dst), заполнение стандартных и дополнительных свойств подшивки,
    создание групп листов (Subsets), привязка листов и заполнение свойств каждого листа
    через AcSmComponents.AcSmSheetSetMgr.
"""

from __future__ import annotations

import os
import shutil
import time
from pathlib import Path
from typing import Callable, Dict, List, Optional, Tuple

from models import ProjectConfig, SheetConfig, SubsetConfig
from stamp_drawer import draw_frame_and_stamp

try:
    import pythoncom
    import win32com.client
except ImportError:
    pythoncom = None
    win32com = None


LogFn = Callable[[str], None]
ProgressFn = Callable[[int, int, str], None]

# Версии COM ProgID (AutoCAD 2025/2026 = .25, 2021-2024 = .24, 2019-2020 = .23)
ACSM_VERSION_SUFFIXES = (".25", "", ".24", ".23", ".22")
ACAD_PROGIDS = ("AutoCAD.Application.25", "AutoCAD.Application", "AutoCAD.Application.24")

CUSTOM_SHEETSET_PROP = 1


def _com_retry(fn, retries: int = 15, delay: float = 0.35):
    """Повторяет COM-вызов при временной занятости AutoCAD (RPC_E_CALL_REJECTED / инициализация)."""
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


def _wait_acad_quiescent(acad, log: LogFn, timeout: float = 10.0) -> None:
    """Ждёт, пока AutoCAD выйдет из занятого состояния (например, закрытие диалога или команды)."""
    deadline = time.time() + timeout
    warned = False
    while time.time() < deadline:
        try:
            if acad.GetAcadState().IsQuiescent:
                return
        except Exception:
            pass
        if not warned:
            log("  AutoCAD зайнятий (можливо, відкрите діалогове вікно або активна команда) — чекаємо...")
            warned = True
        time.sleep(0.4)


def _wait_doc_ready(acad, doc, retries: int = 20, delay: float = 0.3):
    """Дожидается полной готовности нового документа AutoCAD и возвращает рабочий COM-объект."""
    last_exc = None
    for _ in range(retries):
        for candidate in (doc, None):
            try:
                d = candidate if candidate is not None else acad.ActiveDocument
                if d is not None and d.Layouts.Count > 0:
                    return d
            except Exception as exc:
                last_exc = exc
        time.sleep(delay)
    raise RuntimeError(
        "AutoCAD не встиг ініціалізувати новий кресленик (Add.Layouts). "
        "Переконайтеся, що в AutoCAD закриті всі діалогові вікна і натисніть Esc у командному рядку. "
        f"Деталі: {last_exc}"
    )


def _create_sm_object(base_name: str, detected_suffix: Optional[str] = None):
    """Создаёт COM-объект из библиотеки AcSmComponents с автоподбором версии."""
    suffixes = (detected_suffix,) if detected_suffix is not None else ACSM_VERSION_SUFFIXES
    last_exc = None
    for suf in suffixes:
        prog_id = f"AcSmComponents.{base_name}{suf}"
        try:
            obj = win32com.client.Dispatch(prog_id)
            return obj, suf
        except Exception as exc:
            last_exc = exc
    raise RuntimeError(
        f"Не вдалося створити COM-об'єкт AcSmComponents.{base_name}. "
        f"Переконайтеся, що AutoCAD встановлено. Деталі: {last_exc}"
    )


def _connect_autocad(log: LogFn):
    """Подключается к запущенному AutoCAD или запускает новый экземпляр."""
    for prog_id in ACAD_PROGIDS:
        try:
            acad = win32com.client.GetActiveObject(prog_id)
            log(f"Підключено до відкритого AutoCAD ({prog_id}).")
            return acad
        except Exception:
            pass

    log("Запущений AutoCAD не знайдено — запускаємо новий екземпляр...")
    last_exc = None
    for prog_id in ACAD_PROGIDS:
        try:
            acad = win32com.client.Dispatch(prog_id)
            acad.Visible = True
            time.sleep(3.0)
            log(f"AutoCAD запущено ({prog_id}).")
            return acad
        except Exception as exc:
            last_exc = exc
    raise RuntimeError(f"Не вдалося запустити AutoCAD через COM: {last_exc}")


def create_project_folders(project: ProjectConfig, log: LogFn) -> Tuple[Path, Dict[int, Path]]:
    """
    Создаёт корневую папку проекта, папку 'res' (если включено) и папки всех разделов.
    Возвращает (root_path, {subset_index: subset_folder_path}).
    """
    root = project.resolve_project_root()
    root.mkdir(parents=True, exist_ok=True)
    log(f"Папка проєкту: {root}")

    if project.create_res_folder:
        res_dir = root / "res"
        res_dir.mkdir(exist_ok=True)
        log(f"  + Створено папку: {res_dir.name}")

    subset_dirs: Dict[int, Path] = {}
    for idx, subset in enumerate(project.subsets):
        sub_name = subset.folder_name(use_full_name=project.full_subset_folder_names)
        sub_dir = root / sub_name
        sub_dir.mkdir(parents=True, exist_ok=True)
        subset_dirs[idx] = sub_dir
        log(f"  + Папка розділу: {sub_dir.name}")

    return root, subset_dirs


def _pick_paper_layout(doc, preferred_name: str = ""):
    """Находит нужный лист Paper Space в документе или первый не-Model лист."""
    layouts = doc.Layouts
    if preferred_name.strip():
        for i in range(layouts.Count):
            lyt = layouts.Item(i)
            if lyt.Name.lower() == preferred_name.strip().lower() and lyt.Name.lower() != "model":
                return lyt
    for i in range(layouts.Count):
        lyt = layouts.Item(i)
        if lyt.Name.lower() != "model":
            return lyt
    return layouts.Add("Sheet1")


def _create_sheet_dwg(
    acad,
    project: ProjectConfig,
    subset: SubsetConfig,
    sheet: SheetConfig,
    dwg_path: Path,
    log: LogFn,
) -> str:
    """
    Создаёт DWG-файл листа в AutoCAD, настраивает имя Layout, при необходимости рисует
    рамку и штамп с полями подшивки, сохраняет и закрывает DWG.
    Возвращает фактическое имя Layout.
    """
    target_layout_name = sheet.get_layout_name(subset.code)
    template_path = project.template_dwt.strip()
    is_dwg_template = bool(template_path and template_path.lower().endswith(".dwg") and Path(template_path).is_file())
    is_dwt_template = bool(template_path and template_path.lower().endswith(".dwt") and Path(template_path).is_file())

    _wait_acad_quiescent(acad, log, timeout=6.0)

    if is_dwg_template:
        # Копируем шаблонный DWG и открываем его
        shutil.copy2(template_path, dwg_path)
        doc = _com_retry(lambda: acad.Documents.Open(str(dwg_path)))
    elif is_dwt_template:
        doc = _com_retry(lambda: acad.Documents.Add(template_path))
    else:
        # Метрический шаблон по умолчанию (acadiso.dwt)
        try:
            doc = _com_retry(lambda: acad.Documents.Add("acadiso.dwt"))
        except Exception:
            doc = _com_retry(lambda: acad.Documents.Add())

    time.sleep(0.2)
    doc = _wait_doc_ready(acad, doc)

    try:
        # Выбираем Paper Space Layout
        layout = _com_retry(lambda: _pick_paper_layout(doc, project.template_layout_name))
        if layout.Name != target_layout_name:
            try:
                _com_retry(lambda: setattr(layout, "Name", target_layout_name))
            except Exception:
                # Если такое имя уже есть или недопустимо — оставляем существующее
                target_layout_name = layout.Name

        _com_retry(lambda: setattr(doc, "ActiveLayout", layout))

        # Удаляем лишние пустые листы (например, Layout2), если создавали с нуля
        if not is_dwg_template and not is_dwt_template:
            to_remove = []
            for i in range(doc.Layouts.Count):
                lyt = doc.Layouts.Item(i)
                if lyt.Name.lower() != "model" and lyt.Name != target_layout_name:
                    to_remove.append(lyt)
            for lyt in to_remove:
                try:
                    lyt.Delete()
                except Exception:
                    pass

        # Генерируем рамку и штамп
        if project.generate_stamp:
            draw_frame_and_stamp(doc, layout, project, subset, sheet, log=log)

        try:
            _com_retry(lambda: doc.Regen(1))
            _com_retry(lambda: acad.ZoomExtents())
        except Exception:
            pass

        if is_dwg_template:
            _com_retry(lambda: doc.Save())
        else:
            _com_retry(lambda: doc.SaveAs(str(dwg_path)))
    finally:
        try:
            _com_retry(lambda: doc.Close(False))
        except Exception:
            pass

    return target_layout_name


def _unique_layout_name(base_name: str, used_lower: set[str]) -> str:
    """Гарантирует уникальное имя вкладки Layout внутри одного DWG."""
    cand = base_name
    suffix = 2
    while cand.lower() in used_lower or cand.lower() == "model":
        cand = f"{base_name}_{suffix}"
        suffix += 1
    used_lower.add(cand.lower())
    return cand


def _create_subset_dwg(
    acad,
    project: ProjectConfig,
    subset: SubsetConfig,
    dwg_path: Path,
    log: LogFn,
    on_sheet_step: Optional[Callable[[SheetConfig], None]] = None,
) -> List[str]:
    """
    Создаёт ОДИН DWG-файл на весь раздел (Subset), где каждая страница —
    отдельная вкладка листа (Paper Space Layout) со своим форматом (A4/A3/A2) и штампом.
    Возвращает список фактических имён Layout в порядке subset.sheets.
    """
    if not subset.sheets:
        return []

    template_path = project.template_dwt.strip()
    is_dwg_template = bool(template_path and template_path.lower().endswith(".dwg") and Path(template_path).is_file())
    is_dwt_template = bool(template_path and template_path.lower().endswith(".dwt") and Path(template_path).is_file())

    _wait_acad_quiescent(acad, log, timeout=6.0)

    if is_dwg_template:
        shutil.copy2(template_path, dwg_path)
        doc = _com_retry(lambda: acad.Documents.Open(str(dwg_path)))
    elif is_dwt_template:
        doc = _com_retry(lambda: acad.Documents.Add(template_path))
    else:
        try:
            doc = _com_retry(lambda: acad.Documents.Add("acadiso.dwt"))
        except Exception:
            doc = _com_retry(lambda: acad.Documents.Add())

    time.sleep(0.2)
    doc = _wait_doc_ready(acad, doc)

    layout_names: List[str] = []
    used_lower: set[str] = set()

    try:
        first_layout = _com_retry(lambda: _pick_paper_layout(doc, project.template_layout_name))

        # Удаляем лишние пустые листы (например, Layout2), если создавали с нуля
        if not is_dwg_template and not is_dwt_template:
            to_remove = []
            for i in range(doc.Layouts.Count):
                lyt = doc.Layouts.Item(i)
                if lyt.Name.lower() != "model" and lyt.Name != first_layout.Name:
                    to_remove.append(lyt)
            for lyt in to_remove:
                try:
                    lyt.Delete()
                except Exception:
                    pass

        for sh_idx, sheet in enumerate(subset.sheets):
            if on_sheet_step:
                on_sheet_step(sheet)

            raw_name = sheet.get_layout_name(subset.code)
            target_name = _unique_layout_name(raw_name, used_lower)

            if sh_idx == 0:
                layout = first_layout
                if layout.Name != target_name:
                    try:
                        _com_retry(lambda: setattr(layout, "Name", target_name))
                    except Exception:
                        target_name = layout.Name
            else:
                layout = _com_retry(lambda: doc.Layouts.Add(target_name))
                if not project.generate_stamp:
                    try:
                        layout.CopyFrom(first_layout)
                    except Exception:
                        pass

            _com_retry(lambda: setattr(doc, "ActiveLayout", layout))
            log(f"    + Лист '{target_name}' [{sheet.paper_format}]: {sheet.number} — {sheet.description}")

            if project.generate_stamp:
                draw_frame_and_stamp(doc, layout, project, subset, sheet, log=log)

            try:
                _com_retry(lambda: doc.Regen(1))
                _com_retry(lambda: acad.ZoomExtents())
            except Exception:
                pass

            layout_names.append(target_name)

        # Возвращаемся на первый лист раздела перед сохранением
        try:
            _com_retry(lambda: setattr(doc, "ActiveLayout", first_layout))
            _com_retry(lambda: acad.ZoomExtents())
        except Exception:
            pass

        if is_dwg_template:
            _com_retry(lambda: doc.Save())
        else:
            _com_retry(lambda: doc.SaveAs(str(dwg_path)))
    finally:
        if project.close_dwg_after_save:
            try:
                _com_retry(lambda: doc.Close(False))
            except Exception:
                pass
        time.sleep(0.35)
        _wait_acad_quiescent(acad, log, timeout=6.0)

    return layout_names


def _set_custom_property(bag, prop_name: str, prop_value: str, sm_suffix: str) -> None:
    """Добавляет или обновляет дополнительное свойство подшивки."""
    val_obj, _ = _create_sm_object("AcSmCustomPropertyValue", sm_suffix)
    val_obj.InitNew(bag)
    val_obj.SetFlags(CUSTOM_SHEETSET_PROP)
    val_obj.SetValue(str(prop_value))
    bag.SetProperty(prop_name, val_obj)


def _create_sheet_set_dst(
    project: ProjectConfig,
    root_dir: Path,
    subset_dirs: Dict[int, Path],
    created_sheets: Dict[Tuple[int, int], Tuple[Path, str]],
    log: LogFn,
) -> Path:
    """
    Создаёт файл подшивки (.dst), заполняет все стандартные и дополнительные свойства,
    создаёт группы листов и импортирует созданные DWG-листы с их свойствами.
    """
    dst_path = root_dir / project.dst_filename
    log(f"Створення підшивки: {dst_path}")

    mgr, sm_suffix = _create_sm_object("AcSmSheetSetMgr")
    log(f"  AcSmSheetSetMgr ініціалізовано (суфікс версії: '{sm_suffix or 'default'}').")

    db = mgr.CreateDatabase(str(dst_path), "", True)
    locked = False
    try:
        db.LockDb(db)
        locked = True

        ss = db.GetSheetSet()
        ss.SetName(project.sheetset_name)
        ss.SetDesc(project.project_number.strip())
        ss.SetProjectNumber(project.project_number.strip())
        ss.SetProjectName(project.project_name.strip())
        if project.phase.strip():
            ss.SetProjectPhase(project.phase.strip())
        if project.milestone.strip():
            ss.SetProjectMilestone(project.milestone.strip())

        # Место хранения листов (корень проекта)
        root_ref, _ = _create_sm_object("AcSmFileReference", sm_suffix)
        root_ref.InitNew(ss)
        root_ref.SetFileName(str(root_dir))
        ss.SetNewSheetLocation(root_ref)

        # Шаблон для создания новых листов (если задан .dwt)
        if project.template_dwt.strip() and Path(project.template_dwt.strip()).is_file():
            try:
                dwt_ref, _ = _create_sm_object("AcSmAcDbLayoutReference", sm_suffix)
                dwt_ref.InitNew(ss)
                dwt_ref.SetFileName(project.template_dwt.strip())
                if project.template_layout_name.strip():
                    dwt_ref.SetName(project.template_layout_name.strip())
                ss.SetDefDwtLayout(dwt_ref)
            except Exception as exc:
                log(f"  [!] Попередження при заданні шаблону DWT у підшивці: {exc}")

        try:
            ss.SetPromptForDwt(False)
        except Exception:
            pass

        # Дополнительные свойства подшивки (Дополнительные свойства подшивки)
        bag = ss.GetCustomPropertyBag()
        for prop_key, prop_val in project.custom_properties().items():
            _set_custom_property(bag, prop_key, prop_val, sm_suffix)
        log("  Властивості підшивки (стандартні та додаткові) заповнено.")

        # Создание групп листов (Subsets) и импорт листов
        for s_idx, subset in enumerate(project.subsets):
            sub_display = subset.display_name
            sub_dir = subset_dirs[s_idx]
            sm_subset = ss.CreateSubset(sub_display, subset.name)

            sub_ref, _ = _create_sm_object("AcSmFileReference", sm_suffix)
            sub_ref.InitNew(sm_subset)
            sub_ref.SetFileName(str(sub_dir))
            sm_subset.SetNewSheetLocation(sub_ref)

            try:
                sm_subset.SetPromptForDwt(False)
            except Exception:
                pass

            prev_sheet = None
            for sh_idx, sheet in enumerate(subset.sheets):
                dwg_path, layout_name = created_sheets[(s_idx, sh_idx)]
                layout_ref, _ = _create_sm_object("AcSmAcDbLayoutReference", sm_suffix)
                layout_ref.InitNew(sm_subset)
                layout_ref.SetFileName(str(dwg_path))
                layout_ref.SetName(layout_name)

                sm_sheet = sm_subset.ImportSheet(layout_ref)
                if prev_sheet is None:
                    sm_subset.InsertComponent(sm_sheet, None)
                else:
                    sm_subset.InsertComponentAfter(sm_sheet, prev_sheet)
                prev_sheet = sm_sheet

                sm_sheet.SetNumber(sheet.number.strip())
                sm_sheet.SetTitle(sheet.get_title(subset.code))
                sm_sheet.SetDesc(sheet.description.strip())
                if sheet.revision_number.strip():
                    try:
                        sm_sheet.SetRevisionNumber(sheet.revision_number.strip())
                    except Exception as exc:
                        log(f"  [!] Не вдалося задати номер редакції для {sheet.number}: {exc}")

            log(f"  + Група '{sub_display}': додано аркушів — {len(subset.sheets)}")

        db.UnlockDb(db, True)
        locked = False
        log(f"Підшивку успішно збережено: {dst_path}")
    finally:
        if locked:
            try:
                db.UnlockDb(db, False)
            except Exception:
                pass
        try:
            mgr.Close(db)
        except Exception:
            pass

    return dst_path


def build_project(
    project: ProjectConfig,
    folders_only: bool = False,
    log: Optional[LogFn] = None,
    progress: Optional[ProgressFn] = None,
) -> Path:
    """
    Главная точка входа: создаёт папки, DWG-листы со штампами и подшивку .dst.
    Если folders_only=True — создаёт только папки и сохраняет project_config.json (без AutoCAD).
    Возвращает путь к созданному .dst файлу (или корневой папке при folders_only=True).
    """
    _log = log or (lambda msg: print(msg))
    _prog = progress or (lambda cur, tot, msg: None)

    total_sheets = sum(len(s.sheets) for s in project.subsets)
    total_steps = total_sheets + 2  # папки + все DWG + .dst
    step = 0

    _prog(step, total_steps, "Створення папок проєкту...")
    root_dir, subset_dirs = create_project_folders(project, _log)

    # Сохраняем копию конфигурации в корне проекта для повторного использования
    cfg_copy = root_dir / "project_config.json"
    project.save_json(cfg_copy)
    _log(f"Конфігурацію збережено: {cfg_copy}")

    step += 1
    if folders_only:
        _prog(total_steps, total_steps, "Готово (режим: тільки папки).")
        return root_dir

    if win32com is None or pythoncom is None:
        raise RuntimeError(
            "Бібліотека pywin32 не встановлена або скрипт запущено не на Windows.\n"
            "Встановіть залежності командою: pip install -r requirements.txt"
        )

    pythoncom.CoInitialize()
    try:
        acad = _connect_autocad(_log)
        # Отключаем всплывающее окно "Диспетчер параметров листов" при создании каждого нового листа
        try:
            disp_prefs = acad.Preferences.Display
            if getattr(disp_prefs, "LayoutShowPlotSetup", False):
                disp_prefs.LayoutShowPlotSetup = False
                _log("Вимкнено спливаюче вікно 'Диспетчер параметрів листів' при створенні нових листів.")
        except Exception:
            pass

        created_sheets: Dict[Tuple[int, int], Tuple[Path, str]] = {}

        for s_idx, subset in enumerate(project.subsets):
            sub_dir = subset_dirs[s_idx]
            if not subset.sheets:
                continue

            if project.one_dwg_per_subset:
                dwg_name = f"{subset.folder_name(project.full_subset_folder_names)}.dwg"
                dwg_path = sub_dir / dwg_name
                _log(f"Створення креслення розділу: {dwg_path.name} (аркушів: {len(subset.sheets)})")

                def _on_step(sh: SheetConfig, _code=subset.code):
                    nonlocal step
                    _prog(step, total_steps, f"Розділ {_code} — лист {sh.number}")
                    step += 1

                layout_names = _create_subset_dwg(
                    acad, project, subset, dwg_path, _log, on_sheet_step=_on_step
                )
                for sh_idx, layout_name in enumerate(layout_names):
                    created_sheets[(s_idx, sh_idx)] = (dwg_path, layout_name)
            else:
                for sh_idx, sheet in enumerate(subset.sheets):
                    dwg_name = sheet.get_dwg_filename(subset.code)
                    dwg_path = sub_dir / dwg_name
                    _prog(step, total_steps, f"Створення DWG: {subset.code} — арк. {sheet.number}")
                    _log(f"Створення DWG [{sheet.paper_format}]: {dwg_path.name}")

                    layout_name = _create_sheet_dwg(acad, project, subset, sheet, dwg_path, _log)
                    created_sheets[(s_idx, sh_idx)] = (dwg_path, layout_name)
                    step += 1

        _prog(step, total_steps, "Створення та заповнення підшивки (.dst)...")
        dst_path = _create_sheet_set_dst(project, root_dir, subset_dirs, created_sheets, _log)
        step += 1

        if project.open_dst_in_autocad:
            try:
                _log("Відкриваємо створену підшивку в Диспетчері підшивок AutoCAD...")
                if acad.Documents.Count == 0:
                    acad.Documents.Add()
                active_doc = acad.ActiveDocument
                dst_cmd_path = str(dst_path).replace("\\", "/")
                active_doc.SendCommand(
                    f'(setvar "FILEDIA" 0) _.OPENSHEETSET "{dst_cmd_path}" (setvar "FILEDIA" 1) \n'
                )
                _log("Підказка: відкривайте аркуші через Диспетчер підшивок — поля #### автоматично заповняться.")
            except Exception as exc:
                _log(f"  [!] Відкрийте підшивку вручну в AutoCAD ({dst_path}): {exc}")

        _prog(total_steps, total_steps, "Готово! Проєкт та підшивку створено.")
        return dst_path
    finally:
        pythoncom.CoUninitialize()
