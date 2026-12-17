"""
Fill in the missing UUIDs of an existing 'COLISA en cours' workbook.

The import workflow creates the UUID of every new row, but workbooks filled
in before that existed have no UUID at all - or only a few. This service
walks such a workbook, creates the UUID column when it is missing, and fills
every empty cell while respecting the family rule:

    the raw scale (the "boss"), the mounted scale and the otolith of one
    individual share a single UUID; every other sample type is independent
    and gets its own.

A UUID already written is never modified. When two members of the same family
already carry different UUIDs, the service refuses to choose: it reports the
conflict and leaves those rows untouched.
"""

from __future__ import annotations

import datetime as dt
import logging
import shutil
from dataclasses import dataclass, field
from pathlib import Path
from typing import Dict, List, Optional, Tuple

from config.constants import DEFAULT_TARGET_SHEET
from domain.business_rules import FamilyUuidGenerator
from infrastructure.workbook_headers import find_any_data_sheet, normalize_value

logger = logging.getLogger(__name__)

UUID_HEADER_LABEL = "UUID"


@dataclass
class UuidBackfillResult:
    """What happened to one workbook."""

    path: Path
    backup_path: Optional[Path] = None
    column_created: bool = False
    uuid_column: int = 0
    rows_scanned: int = 0
    already_present: int = 0
    inherited: int = 0
    created: int = 0
    left_in_conflict: int = 0
    conflicts: List[Tuple[str, List[str]]] = field(default_factory=list)
    error: str = ""

    @property
    def ok(self) -> bool:
        return not self.error

    @property
    def filled(self) -> int:
        """Number of cells actually written."""
        return self.inherited + self.created

    def summary(self) -> str:
        """One readable line for the user."""
        if self.error:
            return f"{self.path.name} : ECHEC - {self.error}"

        parts = [f"{self.filled} UUID ecrits"]
        if self.inherited:
            parts.append(f"{self.inherited} herites d'une famille")
        if self.created:
            parts.append(f"{self.created} crees")
        if self.already_present:
            parts.append(f"{self.already_present} deja presents, conserves")
        if self.left_in_conflict:
            parts.append(f"{self.left_in_conflict} laisses vides (conflit)")
        if self.column_created:
            parts.append("colonne UUID creee")
        return f"{self.path.name} : " + ", ".join(parts)


def _copy_header_style(source_cell, target_cell) -> None:
    """Give a new header cell the look of its neighbour."""
    from copy import copy

    try:
        target_cell.font = copy(source_cell.font)
        target_cell.alignment = copy(source_cell.alignment)
        target_cell.border = copy(source_cell.border)
        target_cell.fill = copy(source_cell.fill)
    except Exception:  # pragma: no cover - styling is cosmetic only
        logger.debug("Style d'en-tete non copie", exc_info=True)


def _create_uuid_column(ws, header_row: int) -> int:
    """
    Append a UUID column at the end of the sheet and return its index.

    The column is added last so that no existing column moves: formulas,
    cell formats and user habits all keep working.
    """
    col_index = ws.max_column + 1
    cell = ws.cell(header_row, col_index)
    cell.value = UUID_HEADER_LABEL

    if col_index > 1:
        _copy_header_style(ws.cell(header_row, col_index - 1), cell)

    try:
        from openpyxl.utils import get_column_letter

        ws.column_dimensions[get_column_letter(col_index)].width = 38
    except Exception:  # pragma: no cover - styling is cosmetic only
        logger.debug("Largeur de colonne non appliquee", exc_info=True)

    return col_index


def _detect_conflicts(
    ws,
    header_row: int,
    uuid_col: int,
    family_col: int,
    type_col: Optional[int],
) -> Dict[str, List[str]]:
    """
    Find families whose members already carry different UUIDs.

    Returns:
        family key -> the distinct UUIDs found, for families with more than one.
    """
    seen: Dict[str, List[str]] = {}

    for row_index in range(header_row + 1, ws.max_row + 1):
        if type_col and not FamilyUuidGenerator.is_family_sample(ws.cell(row_index, type_col).value):
            continue

        family_key = FamilyUuidGenerator.normalize_family_key(ws.cell(row_index, family_col).value)
        existing = str(ws.cell(row_index, uuid_col).value or "").strip()
        if not family_key or not existing:
            continue

        values = seen.setdefault(family_key, [])
        if existing not in values:
            values.append(existing)

    return {key: values for key, values in seen.items() if len(values) > 1}


def backfill_workbook(
    path: Path,
    openpyxl_module,
    make_backup: bool = True,
    sheet_name: str = DEFAULT_TARGET_SHEET,
) -> UuidBackfillResult:
    """
    Fill the missing UUIDs of one workbook, in place.

    Args:
        path: the .xlsx file to complete.
        openpyxl_module: the openpyxl module (injected, as everywhere else).
        make_backup: copy the file next to itself before writing anything.
        sheet_name: the sheet to try first.

    Returns:
        A result describing what was written, and any conflict found.
    """
    path = Path(path)
    result = UuidBackfillResult(path=path)

    try:
        workbook = openpyxl_module.load_workbook(path)
    except Exception as exc:
        result.error = f"ouverture impossible ({exc})"
        return result

    try:
        try:
            ws, header_row, header_map = find_any_data_sheet(workbook, sheet_name)
        except ValueError as exc:
            result.error = str(exc)
            return result

        family_col = header_map.get("num_individu")
        if not family_col:
            result.error = "colonne 'Numero individu' introuvable"
            return result

        type_col = header_map.get("code_type_echantillon")
        uuid_col = header_map.get("uuid")
        if not uuid_col:
            uuid_col = _create_uuid_column(ws, header_row)
            result.column_created = True
        result.uuid_column = uuid_col

        conflicts = _detect_conflicts(ws, header_row, uuid_col, family_col, type_col)
        result.conflicts = sorted((key, values) for key, values in conflicts.items())

        registry = FamilyUuidGenerator.init_registry_from_workbook(
            ws, header_row, uuid_col, family_col, type_col
        )

        code_col = header_map.get("code_echantillon")

        for row_index in range(header_row + 1, ws.max_row + 1):
            family_raw = ws.cell(row_index, family_col).value
            code_raw = ws.cell(row_index, code_col).value if code_col else None
            if not normalize_value(family_raw) and not normalize_value(code_raw):
                continue  # ligne vide

            result.rows_scanned += 1

            if str(ws.cell(row_index, uuid_col).value or "").strip():
                result.already_present += 1
                continue

            sample_code = ws.cell(row_index, type_col).value if type_col else None
            family_key = FamilyUuidGenerator.normalize_family_key(family_raw)
            is_family = FamilyUuidGenerator.is_family_sample(sample_code)

            # Famille incoherente : on ne choisit pas a la place de l'utilisateur.
            if is_family and family_key in conflicts:
                result.left_in_conflict += 1
                continue

            had_family_uuid = is_family and family_key in registry
            ws.cell(row_index, uuid_col).value = FamilyUuidGenerator.resolve(
                registry, family_raw, sample_code
            )
            if had_family_uuid:
                result.inherited += 1
            else:
                result.created += 1

        if result.filled or result.column_created:
            if make_backup:
                stamp = dt.datetime.now().strftime("%Y%m%d_%H%M%S")
                backup = path.with_name(f"{path.stem}_avant_uuid_{stamp}{path.suffix}")
                shutil.copy2(path, backup)
                result.backup_path = backup
            workbook.save(path)

        return result

    except Exception as exc:  # pragma: no cover - garde-fou
        logger.exception("Echec du remplissage UUID sur %s", path)
        result.error = str(exc)
        return result
    finally:
        workbook.close()


def backfill_folder(
    folder: Path,
    openpyxl_module,
    make_backup: bool = True,
    sheet_name: str = DEFAULT_TARGET_SHEET,
) -> List[UuidBackfillResult]:
    """Run :func:`backfill_workbook` on every .xlsx of a folder."""
    folder = Path(folder)
    results: List[UuidBackfillResult] = []

    for candidate in sorted(folder.glob("*.xlsx")):
        if candidate.name.startswith("~$"):
            continue  # fichier temporaire Excel
        if "_avant_uuid_" in candidate.stem:
            continue  # sauvegarde produite par cet outil
        results.append(backfill_workbook(candidate, openpyxl_module, make_backup, sheet_name))

    return results
