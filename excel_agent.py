from __future__ import annotations

from dataclasses import dataclass
from functools import reduce
from io import BytesIO
from pathlib import Path
from typing import BinaryIO, Iterable

import pandas as pd


EXCEL_EXTENSIONS = {".xlsx", ".xls", ".xlsm"}
CSV_EXTENSIONS = {".csv", ".tsv"}


@dataclass(frozen=True)
class LoadedTable:
    filename: str
    sheet_name: str
    data: pd.DataFrame


def _read_bytes(file_obj: BinaryIO | BytesIO | bytes) -> bytes:
    if isinstance(file_obj, bytes):
        return file_obj

    current_position = None
    if hasattr(file_obj, "tell") and hasattr(file_obj, "seek"):
        current_position = file_obj.tell()
        file_obj.seek(0)

    payload = file_obj.read()

    if current_position is not None:
        file_obj.seek(current_position)

    return payload


def list_sheet_names(filename: str, file_obj: BinaryIO | BytesIO | bytes) -> list[str]:
    extension = Path(filename).suffix.lower()
    payload = _read_bytes(file_obj)

    if extension in CSV_EXTENSIONS:
        return ["CSV"]

    if extension not in EXCEL_EXTENSIONS:
        raise ValueError(f"{filename} is not a supported Excel, CSV, or TSV file.")

    workbook = pd.ExcelFile(BytesIO(payload))
    return list(workbook.sheet_names)


def load_tables(
    files: Iterable[tuple[str, BinaryIO | BytesIO | bytes]],
    sheet_mode: str = "all",
    selected_sheet: str | None = None,
) -> list[LoadedTable]:
    tables: list[LoadedTable] = []

    for filename, file_obj in files:
        extension = Path(filename).suffix.lower()
        payload = _read_bytes(file_obj)

        if extension in CSV_EXTENSIONS:
            separator = "\t" if extension == ".tsv" else ","
            frame = pd.read_csv(BytesIO(payload), sep=separator)
            tables.append(LoadedTable(filename=filename, sheet_name="CSV", data=frame))
            continue

        if extension not in EXCEL_EXTENSIONS:
            raise ValueError(f"{filename} is not a supported Excel, CSV, or TSV file.")

        workbook = pd.ExcelFile(BytesIO(payload))
        if sheet_mode == "first":
            sheet_names = [workbook.sheet_names[0]]
        elif sheet_mode == "selected":
            if not selected_sheet:
                raise ValueError("Choose a sheet name before using selected-sheet mode.")
            sheet_names = [selected_sheet]
        else:
            sheet_names = list(workbook.sheet_names)

        for sheet_name in sheet_names:
            if sheet_name not in workbook.sheet_names:
                continue

            frame = workbook.parse(sheet_name=sheet_name)
            tables.append(LoadedTable(filename=filename, sheet_name=sheet_name, data=frame))

    return tables


def combine_tables(
    tables: list[LoadedTable],
    combine_mode: str = "stack",
    column_mode: str = "all",
    add_source_columns: bool = True,
    join_key: str | None = None,
) -> pd.DataFrame:
    if not tables:
        return pd.DataFrame()

    cleaned = [_clean_table(table, add_source_columns) for table in tables]

    if combine_mode == "merge":
        if not join_key:
            raise ValueError("Choose a key column before merging by key.")
        missing = [table.filename for table, frame in zip(tables, cleaned) if join_key not in frame.columns]
        if missing:
            raise ValueError(f"Key column '{join_key}' was not found in: {', '.join(missing)}")
        return _merge_by_key(cleaned, join_key)

    if column_mode == "common":
        common_columns = set(cleaned[0].columns)
        for frame in cleaned[1:]:
            common_columns &= set(frame.columns)
        ordered_columns = [column for column in cleaned[0].columns if column in common_columns]
        cleaned = [frame.loc[:, ordered_columns] for frame in cleaned]

    return pd.concat(cleaned, ignore_index=True, sort=False)


def available_common_columns(tables: list[LoadedTable]) -> list[str]:
    if not tables:
        return []

    common_columns = set(tables[0].data.columns)
    for table in tables[1:]:
        common_columns &= set(table.data.columns)

    return [column for column in tables[0].data.columns if column in common_columns]


def to_excel_bytes(frame: pd.DataFrame, sheet_name: str = "Combined") -> bytes:
    output = BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        safe_sheet_name = sheet_name[:31] or "Combined"
        frame.to_excel(writer, index=False, sheet_name=safe_sheet_name)

        worksheet = writer.sheets[safe_sheet_name]
        for cell in worksheet[1]:
            cell.style = "Headline 4"

        for column_cells in worksheet.columns:
            values = [str(cell.value) for cell in column_cells if cell.value is not None]
            width = min(max((len(value) for value in values), default=10) + 2, 48)
            worksheet.column_dimensions[column_cells[0].column_letter].width = width

    return output.getvalue()


def _clean_table(table: LoadedTable, add_source_columns: bool) -> pd.DataFrame:
    frame = table.data.copy()
    frame = frame.dropna(axis=0, how="all").dropna(axis=1, how="all")
    frame.columns = [str(column).strip() for column in frame.columns]

    if add_source_columns:
        frame.insert(0, "source_sheet", table.sheet_name)
        frame.insert(0, "source_file", table.filename)

    return frame


def _merge_by_key(frames: list[pd.DataFrame], join_key: str) -> pd.DataFrame:
    prepared = []
    for index, frame in enumerate(frames, start=1):
        label = f"table_{index}"
        source_file = frame["source_file"].iloc[0] if "source_file" in frame.columns and not frame.empty else label
        source_sheet = frame["source_sheet"].iloc[0] if "source_sheet" in frame.columns and not frame.empty else ""
        suffix = _safe_suffix(source_file, source_sheet)

        renamed = frame.copy()
        rename_map = {
            column: f"{column}_{suffix}"
            for column in renamed.columns
            if column != join_key and column not in {"source_file", "source_sheet"}
        }
        renamed = renamed.rename(columns=rename_map)
        prepared.append(renamed)

    return reduce(lambda left, right: pd.merge(left, right, on=join_key, how="outer"), prepared)


def _safe_suffix(filename: str, sheet_name: str) -> str:
    stem = Path(filename).stem or "file"
    source = f"{stem}_{sheet_name}".strip("_")
    return "".join(character if character.isalnum() else "_" for character in source).strip("_")
