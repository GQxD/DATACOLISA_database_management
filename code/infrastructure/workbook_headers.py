"""
Shared helpers to locate the data sheet and the header row of a COLISA workbook.

Both the import workflow and the UUID backfill tool need to find where the
data actually starts in a 'COLISA en cours' file, whose header row is not
always row 1 and whose column order varies between files. Keeping a single
implementation here guarantees that both read a workbook exactly the same way.
"""

from __future__ import annotations

import re
import unicodedata
from typing import Any, Dict, Tuple

from config.mappings import TARGET_HEADERS


def normalize_value(value: Any) -> str:
    """Normalize a cell value to a clean string (4471.0 -> '4471')."""
    if value is None:
        return ""
    if isinstance(value, float):
        if value.is_integer():
            return str(int(value))
        return format(value, "f").rstrip("0").rstrip(".")
    return str(value).strip()


def normalize_header(value: Any) -> str:
    """Normalize a header label: no accent, no case, no punctuation."""
    text = normalize_value(value)
    if not text:
        return ""
    text = unicodedata.normalize("NFKD", text)
    text = "".join(ch for ch in text if not unicodedata.combining(ch))
    text = text.lower()
    text = re.sub(r"[^a-z0-9]+", " ", text)
    return re.sub(r"\s+", " ", text).strip()


def build_alias_index() -> Dict[str, set]:
    """Map every known column key to its normalized header aliases."""
    return {
        key: {normalize_header(alias) for alias in aliases if normalize_header(alias)}
        for key, aliases in TARGET_HEADERS.items()
    }


def find_header_row_and_map(ws) -> Tuple[int, Dict[str, int]]:
    """
    Find the header row and map every known column key to its column index.

    The header row is the first row (within the first 50) that holds both the
    individual number and the sample code: those two always travel together
    in a COLISA workbook.

    Raises:
        ValueError: when no header row can be identified.
    """
    alias_norm = build_alias_index()

    header_map: Dict[str, int] = {}
    for row_index in range(1, 51):
        values = [
            normalize_value(ws.cell(row_index, col).value)
            for col in range(1, min(ws.max_column, 300) + 1)
        ]
        for col_index, value in enumerate(values, start=1):
            value_norm = normalize_header(value)
            if not value_norm:
                continue
            for key, aliases in alias_norm.items():
                if value_norm in aliases:
                    header_map[key] = col_index
        if "num_individu" in header_map and "code_echantillon" in header_map:
            return row_index, header_map
        header_map.clear()

    raise ValueError("Impossible de trouver la ligne d'en-tête")


def resolve_data_sheet(workbook, requested_sheet: str):
    """
    Return the worksheet holding the data, by name or by normalized name.

    When several sheets share the same normalized name, the biggest one wins:
    that is the one carrying the data rather than an empty leftover.
    """
    if requested_sheet in workbook.sheetnames:
        worksheet = workbook[requested_sheet]
        if worksheet.max_row > 1 or worksheet.max_column > 1:
            return worksheet

    requested_norm = normalize_value(requested_sheet).lower()
    candidates = []
    for name in workbook.sheetnames:
        if normalize_value(name).lower() == requested_norm:
            worksheet = workbook[name]
            candidates.append((worksheet.max_row * worksheet.max_column, worksheet))

    if candidates:
        candidates.sort(key=lambda item: item[0], reverse=True)
        return candidates[0][1]

    raise ValueError(f"Onglet cible introuvable: {requested_sheet}")


def find_any_data_sheet(workbook, preferred_sheet: str = ""):
    """
    Return the first worksheet that has a usable header row.

    Tries the preferred sheet first, then every other sheet. Used by tools
    that receive an arbitrary workbook rather than a configured target.

    Returns:
        (worksheet, header_row, header_map)

    Raises:
        ValueError: when no sheet of the workbook has a header row.
    """
    names = list(workbook.sheetnames)
    if preferred_sheet:
        try:
            preferred = resolve_data_sheet(workbook, preferred_sheet)
            names = [preferred.title] + [n for n in names if n != preferred.title]
        except ValueError:
            pass

    for name in names:
        worksheet = workbook[name]
        try:
            header_row, header_map = find_header_row_and_map(worksheet)
        except ValueError:
            continue
        return worksheet, header_row, header_map

    raise ValueError("Aucun onglet de ce fichier ne ressemble à une base COLISA")
