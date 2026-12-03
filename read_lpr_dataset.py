"""Parser for the multi-table DHS LPR (Lawful Permanent Residents) CSV dataset."""

import csv
import re
from pathlib import Path
from typing import Dict, List, Optional, Tuple
import pandas as pd


MULTILEVEL_TABLES = {"Table 8", "Table 12", "Supplemental Table 4"}


def _trim_trailing_empty(row: List[str]) -> List[str]:
    """Remove trailing empty strings from a CSV row."""
    end = len(row)
    while end > 0 and row[end - 1].strip() == "":
        end -= 1
    return row[:end]


def _is_blank_row(row: List[str]) -> bool:
    return all(cell.strip() == "" for cell in row)


def _merge_two_level_header(row1: List[str], row2: List[str]) -> List[str]:
    """Combine a 2-row hierarchical header into flat column names."""
    width = max(len(row1), len(row2))
    r1 = row1 + [""] * (width - len(row1))
    r2 = row2 + [""] * (width - len(row2))

    filled_r1 = []
    current_group = ""
    for c1, c2 in zip(r1, r2):
        c1_s = c1.strip()
        c2_s = c2.strip()
        if c1_s:
            current_group = c1_s
            filled_r1.append(c1_s)
        elif c2_s:
            filled_r1.append(current_group)
        else:
            filled_r1.append("")

    headers = []
    for c1_s, c2_s in zip(filled_r1, r2):
        c2_s = c2_s.strip()
        if c1_s and c2_s:
            headers.append(f"{c1_s} - {c2_s}")
        else:
            headers.append(c1_s or c2_s)
    return headers


def _is_footer_line(first_cell: str) -> bool:
    """Detect footnotes, disclosure legend, and source lines at the bottom of a table."""
    s = first_cell.strip()
    if (
        s.startswith("D Data withheld")
        or s.startswith("Source:")
        or s.startswith("Notes:")
        or s.startswith("Note:")
    ):
        return True
    if re.match(r"^\d+\s+[A-Z]", s):
        return True
    return False


def _parse_table_1(data_rows: List[List[str]], parse_numeric: bool = True) -> pd.DataFrame:
    """Unstack Table 1's 4 side-by-side (Year, Number) column pairs into 2 columns."""
    records = []
    for row in data_rows:
        for i in range(0, len(row) - 1, 2):
            year_val = row[i].strip()
            num_val = row[i + 1].strip()
            if year_val or num_val:
                # Handle footnote suffix like "1976 1"
                parts = year_val.split()
                year_clean = parts[0] if parts else year_val
                records.append({"Year": year_clean, "Number": num_val})
    df = pd.DataFrame(records)
    if parse_numeric and not df.empty:
        df["Year"] = pd.to_numeric(df["Year"], errors="coerce").astype("Int64")
        df["Number"] = pd.to_numeric(df["Number"], errors="coerce").astype("Int64")
        df = df.sort_values("Year").reset_index(drop=True)
    return df


def load_lpr_workbook_csv(
    csv_path: str | Path,
    parse_numeric: bool = True,
) -> Tuple[pd.DataFrame, Dict[str, dict]]:
    """
    Read the concatenated DHS LPR multi-table CSV into:
      - toc_df: Table of Contents DataFrame
      - tables: dict mapping table name (e.g. 'Table 1', 'Supplemental Table 1')
                to {'title': str, 'df': pd.DataFrame, 'notes': List[str]}

    If `parse_numeric=True`, numeric columns are converted to pandas nullable Int64
    (note: 'D' = Data withheld to limit disclosure becomes <NA>).
    """
    with open(csv_path, "r", encoding="utf-8-sig", newline="") as f:
        rows = list(csv.reader(f))

    blocks: List[List[List[str]]] = []
    current: List[List[str]] = []
    for row in rows:
        if row and row[0].strip() == "Return to Table of Contents":
            if current:
                blocks.append(current)
                current = []
        else:
            current.append(row)
    if current:
        blocks.append(current)

    toc_records = []
    table_blocks = blocks
    if blocks and any(r and r[0].strip() == "Table of Contents" for r in blocks[0]):
        for row in blocks[0]:
            trimmed = _trim_trailing_empty(row)
            if len(trimmed) >= 2 and (
                trimmed[0].startswith("Table ") or trimmed[0].startswith("LPRSuppTable ")
            ):
                toc_records.append({"Table ID": trimmed[0].strip(), "Description": trimmed[1].strip()})
        table_blocks = blocks[1:]
    toc_df = pd.DataFrame(toc_records)

    tables: Dict[str, dict] = {}
    for block in table_blocks:
        cleaned = [_trim_trailing_empty(r) for r in block if not _is_blank_row(r)]
        if not cleaned:
            continue

        raw_table_id = cleaned[0][0].strip().rstrip(".")
        subtitle = cleaned[1][0].strip() if len(cleaned) > 1 else ""

        idx = 2
        extra_notes: List[str] = []
        while idx < len(cleaned) and len(cleaned[idx]) == 1 and cleaned[idx][0].startswith("("):
            extra_notes.append(cleaned[idx][0].strip())
            idx += 1

        if raw_table_id in MULTILEVEL_TABLES:
            headers = _merge_two_level_header(cleaned[idx], cleaned[idx + 1])
            idx += 2
        else:
            headers = [c.strip() for c in cleaned[idx]]
            idx += 1

        data_rows: List[List[str]] = []
        notes: List[str] = extra_notes
        for row in cleaned[idx:]:
            if row and len(row) == 1 and _is_footer_line(row[0]):
                notes.append(row[0].strip())
            else:
                data_rows.append(row)

        if raw_table_id == "Table 1":
            df = _parse_table_1(data_rows, parse_numeric=parse_numeric)
        else:
            width = len(headers)
            has_sections = any(len(r) == 1 for r in data_rows)
            current_section: Optional[str] = None
            records = []
            for r in data_rows:
                if len(r) == 1:
                    current_section = r[0].strip()
                    continue
                padded = (r + [""] * (width - len(r)))[:width]
                padded = [c.strip() for c in padded]
                if has_sections:
                    records.append([current_section] + padded)
                else:
                    records.append(padded)

            final_cols = (["Section"] + headers) if has_sections else headers
            df = pd.DataFrame(records, columns=final_cols)

            if parse_numeric:
                numeric_start = 2 if has_sections else 1
                for col in df.columns[numeric_start:]:
                    df[col] = pd.to_numeric(df[col], errors="coerce").astype("Int64")

        tables[raw_table_id] = {
            "title": subtitle,
            "df": df,
            "notes": notes,
        }

    return toc_df, tables


def inspect_dataset(csv_path: str | Path) -> None:
    toc_df, tables = load_lpr_workbook_csv(csv_path, parse_numeric=True)
    print("=== TABLE OF CONTENTS ===")
    print(toc_df.to_string(index=False))
    print("\n=== TABLE SCHEMAS ===")
    for name, info in tables.items():
        df = info["df"]
        print(f"\n[{name}] {info['title']}")
        print(f"  Shape: {df.shape[0]} rows x {df.shape[1]} cols")
        print(f"  Columns ({len(df.columns)}): {list(df.columns)}")
        if info["notes"]:
            print(f"  Notes/Source count: {len(info['notes'])}")


if __name__ == "__main__":
    import sys

    if len(sys.argv) < 2:
        print("Usage: python read_lpr_dataset.py <path_to_dataset.csv>")
    else:
        inspect_dataset(sys.argv[1])
