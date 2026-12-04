# -*- coding: utf-8 -*-
"""
Нативный генератор файлов подшивки AutoCAD (.dst) на чистом Python.

Файл .dst AutoCAD — это UTF-8 XML-структура AcSmDatabase, закодированная
побайтовым обратимым шифром: encoded = ((b + 0x11) & 0xFF) ^ 0x9D.

Не требует COM-регистрации AcSmComponents.dll и одинаково надёжно работает
в AutoCAD 2010–2027 (включая AutoCAD 2026 R25.1), AutoCAD LT и др.
"""

from __future__ import annotations

import os
import uuid
import xml.etree.ElementTree as ET
from pathlib import Path
from typing import Dict, Optional, Tuple

from models import ProjectConfig


# Стандартные CLSID классов AutoCAD Sheet Set Manager (AcSmComponents)
CLSID_DATABASE = "g2162C6B6-0CE4-40E8-912B-46F59DFDF826"
CLSID_SHEETSET = "gB20534F2-0978-418C-8D14-2E6928A077ED"
CLSID_SUBSET = "g076D548F-B0F5-4FE1-B35D-7F7B73B8D322"
CLSID_SHEET = "g16A07941-BC15-4D48-A880-9D5A211D5065"
CLSID_FILE_REF = "g6BF87AE7-1BEC-4BDB-98BB-5B91F7772793"
CLSID_LAYOUT_REF = "g94910E94-4FCA-427C-B6ED-2EC9E1C900C7"
CLSID_CUSTOM_BAG = "g4D103908-8C86-4D95-BBF4-68B9A7B00731"
CLSID_CUSTOM_VAL = "g8D22A2A4-1777-4D78-84CC-69EF741FE954"
CLSID_SHEET_VIEWS = "gF40F931B-64BC-4B90-9FC8-A11A77D6815B"
CLSID_PROJ_POINTS = "gE40EA246-BAB4-4907-81A5-511EA30C16FD"
CLSID_PUBLISH_OPTS = "gF57F96E7-0F16-4DC9-8F09-52F7BB389AB6"
CLSID_RESOURCES = "g3F0FAF10-09DE-4EBA-AED1-C4E4D6FECF5D"
CLSID_SHEET_SEL_SETS = "g444780B8-6527-43A8-8DC4-FAB41B7E48BB"
CLSID_VIEW_CATS = "g021730DF-5BEA-48E9-BC7A-35087A674FD0"
CLSID_VIEW_CAT = "g4AEA81ED-C24F-477B-A534-EA69220A276A"
CLSID_CALLOUTS = "g67C52FE4-0A6B-4C82-A4CC-5E68537747B0"

# Таблицы кодирования / декодирования формата .dst
_ENCODE_TABLE = bytes(((b + 0x11) & 0xFF) ^ 0x9D for b in range(256))
_DECODE_TABLE = bytes(((b ^ 0x9D) - 0x11) & 0xFF for b in range(256))


def encode_dst_bytes(xml_bytes: bytes) -> bytes:
    """Кодирует UTF-8 XML в бинарный формат AutoCAD .dst."""
    return xml_bytes.translate(_ENCODE_TABLE)


def decode_dst_bytes(dst_bytes: bytes) -> bytes:
    """Декодирует бинарный файл AutoCAD .dst обратно в UTF-8 XML."""
    return dst_bytes.translate(_DECODE_TABLE)


def _new_gid() -> str:
    return "g" + str(uuid.uuid4()).upper()


def _add_prop(parent: ET.Element, name: str, vt: int, value: str) -> ET.Element:
    el = ET.SubElement(parent, "AcSmProp", {"propname": name, "vt": str(vt)})
    el.text = value
    return el


def _win_relpath(target: Path, base: Path) -> str:
    """Формирует относительный путь в стиле Windows (напр. '.\\ГП\\ГП.dwg')."""
    try:
        rel = os.path.relpath(str(target), str(base))
    except ValueError:
        return str(target)
    rel = rel.replace("/", "\\")
    if rel == ".":
        return "."
    if not rel.startswith("."):
        rel = ".\\" + rel
    return rel


def _add_file_ref(parent: ET.Element, propname: str, target_path: Path, root_dir: Path) -> ET.Element:
    ref = ET.SubElement(
        parent,
        "AcSmFileReference",
        {
            "clsid": CLSID_FILE_REF,
            "ID": _new_gid(),
            "propname": propname,
            "vt": "13",
        },
    )
    _add_prop(ref, "FileName", 8, str(target_path))
    _add_prop(ref, "Relative_FileName", 8, _win_relpath(target_path, root_dir))
    return ref


def build_dst_xml(
    project: ProjectConfig,
    root_dir: Path,
    subset_dirs: Dict[int, Path],
    created_sheets: Dict[Tuple[int, int], Tuple[Path, str, str]],
) -> bytes:
    """
    Собирает полную XML-структуру AcSmDatabase (UTF-8 bytes) со всеми свойствами
    подшивки, дополнительными свойствами, группами листов и свойствами каждого листа.

    created_sheets[(s_idx, sh_idx)] = (dwg_path, layout_name, layout_handle)
    """
    db = ET.Element(
        "AcSmDatabase",
        {
            "clsid": CLSID_DATABASE,
            "ID": _new_gid(),
        },
    )
    _add_prop(db, "DbFingerPrint", 8, _new_gid())
    _add_prop(db, "DbVersion", 8, "1.1")
    _add_prop(db, "FileRevision", 3, "1")

    ss = ET.SubElement(
        db,
        "AcSmSheetSet",
        {
            "clsid": CLSID_SHEETSET,
            "ID": _new_gid(),
            "propname": "SheetSet",
            "vt": "13",
        },
    )

    # Стандартные свойства подшивки и управления проектом
    _add_prop(ss, "Name", 8, project.sheetset_name)
    _add_prop(ss, "Desc", 8, project.project_number.strip())
    if project.project_number.strip():
        _add_prop(ss, "ProjectNumber", 8, project.project_number.strip())
    if project.project_name.strip():
        _add_prop(ss, "ProjectName", 8, project.project_name.strip())
    if project.phase.strip():
        _add_prop(ss, "ProjectPhase", 8, project.phase.strip())
    if project.milestone.strip():
        _add_prop(ss, "ProjectMilestone", 8, project.milestone.strip())

    # Место хранения листов и шаблон
    _add_file_ref(ss, "NewSheetLocation", root_dir, root_dir)
    if project.template_dwt.strip():
        dwt_ref = ET.SubElement(
            ss,
            "AcSmAcDbLayoutReference",
            {
                "clsid": CLSID_LAYOUT_REF,
                "ID": _new_gid(),
                "propname": "DefDwtLayout",
                "vt": "13",
            },
        )
        _add_prop(dwt_ref, "FileName", 8, project.template_dwt.strip())
        if project.template_layout_name.strip():
            _add_prop(dwt_ref, "Name", 8, project.template_layout_name.strip())

    # PromptForDwt: 0 = Нет, -1 = Да
    _add_prop(ss, "PromptForDwt", 2, "0")

    # Дополнительные свойства подшивки (CustomPropertyBag, Flags=1 -> CUSTOM_SHEETSET_PROP)
    custom_props = project.custom_properties()
    bag = ET.SubElement(
        ss,
        "AcSmCustomPropertyBag",
        {
            "clsid": CLSID_CUSTOM_BAG,
            "ID": _new_gid(),
            "propname": "CustomPropertyBag",
            "vt": "13",
        },
    )
    for prop_key, prop_val in custom_props.items():
        val_el = ET.SubElement(
            bag,
            "AcSmCustomPropertyValue",
            {
                "clsid": CLSID_CUSTOM_VAL,
                "ID": _new_gid(),
                "propname": prop_key,
                "vt": "13",
            },
        )
        _add_prop(val_el, "Flags", 3, "1")
        _add_prop(val_el, "Value", 8, str(prop_val))

    # Служебные контейнеры AutoCAD Sheet Set
    ET.SubElement(
        ss,
        "AcSmProjectPointLocations",
        {"clsid": CLSID_PROJ_POINTS, "ID": _new_gid(), "propname": "ProjectPointLocations", "vt": "13"},
    )
    pub_opts = ET.SubElement(
        ss,
        "AcSmPublishOptions",
        {"clsid": CLSID_PUBLISH_OPTS, "ID": _new_gid(), "propname": "PublishOptions", "vt": "13"},
    )
    _add_prop(pub_opts, "DwfType", 2, "-1")
    _add_prop(pub_opts, "EplotFormat", 3, "2")
    _add_prop(pub_opts, "PromptForName", 2, "-1")

    ET.SubElement(
        ss,
        "AcSmResources",
        {"clsid": CLSID_RESOURCES, "ID": _new_gid(), "propname": "Resources", "vt": "13"},
    )
    ET.SubElement(
        ss,
        "AcSmSheetSelSets",
        {"clsid": CLSID_SHEET_SEL_SETS, "ID": _new_gid(), "propname": "SheetSelSets", "vt": "13"},
    )
    vcats = ET.SubElement(
        ss,
        "AcSmViewCategories",
        {"clsid": CLSID_VIEW_CATS, "ID": _new_gid(), "propname": "ViewCategories", "vt": "13"},
    )
    vcat = ET.SubElement(vcats, "AcSmViewCategory", {"clsid": CLSID_VIEW_CAT, "ID": _new_gid()})
    ET.SubElement(
        vcat,
        "AcSmCalloutBlockReferences",
        {"clsid": CLSID_CALLOUTS, "ID": _new_gid(), "propname": "CalloutBlocks", "vt": "13"},
    )

    # Группы листов (Subsets) и листы (Sheets)
    for s_idx, subset in enumerate(project.subsets):
        sub_el = ET.SubElement(
            ss,
            "AcSmSubset",
            {
                "clsid": CLSID_SUBSET,
                "ID": _new_gid(),
            },
        )
        _add_prop(sub_el, "Desc", 8, subset.name.strip())
        _add_prop(sub_el, "Name", 8, subset.display_name)
        _add_file_ref(sub_el, "NewSheetLocation", subset_dirs[s_idx], root_dir)
        _add_prop(sub_el, "PromptForDwt", 2, "0")

        for sh_idx, sheet in enumerate(subset.sheets):
            info = created_sheets.get((s_idx, sh_idx))
            if not info:
                continue
            dwg_path, layout_name, layout_handle = info

            sh_el = ET.SubElement(
                sub_el,
                "AcSmSheet",
                {
                    "clsid": CLSID_SHEET,
                    "ID": _new_gid(),
                },
            )

            lyt_ref = ET.SubElement(
                sh_el,
                "AcSmAcDbLayoutReference",
                {
                    "clsid": CLSID_LAYOUT_REF,
                    "ID": _new_gid(),
                    "propname": "Layout",
                    "vt": "13",
                },
            )
            if layout_handle:
                _add_prop(lyt_ref, "AcDbHandle", 8, layout_handle)
            _add_prop(lyt_ref, "FileName", 8, str(dwg_path))
            _add_prop(lyt_ref, "Name", 8, layout_name)
            _add_prop(lyt_ref, "Relative_FileName", 8, _win_relpath(dwg_path, root_dir))

            _add_prop(sh_el, "Number", 8, sheet.number.strip())
            ET.SubElement(
                sh_el,
                "AcSmSheetViews",
                {"clsid": CLSID_SHEET_VIEWS, "ID": _new_gid(), "propname": "SheetViews", "vt": "13"},
            )
            _add_prop(sh_el, "Title", 8, sheet.get_title(subset.code))
            _add_prop(sh_el, "Desc", 8, sheet.description.strip())
            _add_prop(sh_el, "RevisionNumber", 8, sheet.revision_number.strip())
            _add_prop(sh_el, "RevisionDate", 8, "")
            _add_prop(sh_el, "IssuePurpose", 8, "")
            _add_prop(sh_el, "Category", 8, "")

    xml_str = ET.tostring(db, encoding="utf-8", xml_declaration=True)
    return xml_str


def write_dst_file(
    dst_path: Path,
    project: ProjectConfig,
    root_dir: Path,
    subset_dirs: Dict[int, Path],
    created_sheets: Dict[Tuple[int, int], Tuple[Path, str, str]],
) -> Path:
    """Генерирует и записывает готовый файл подшивки AutoCAD (.dst)."""
    xml_bytes = build_dst_xml(project, root_dir, subset_dirs, created_sheets)
    dst_bytes = encode_dst_bytes(xml_bytes)
    dst_path.write_bytes(dst_bytes)
    return dst_path
