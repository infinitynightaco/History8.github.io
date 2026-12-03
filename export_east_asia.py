"""Extract East Asian immigrants from DHS Table 2 and export to 東亞移民.xlsx."""

from pathlib import Path
from typing import Dict
import pandas as pd
from openpyxl import Workbook
from openpyxl.chart import LineChart, Reference
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from read_lpr_dataset import load_lpr_workbook_csv


# Countries/territories in Table 2 belonging to East Asia (in display order)
EAST_ASIA_MAP: Dict[str, str] = {
    "China": "China",
    "Hong Kong": "Hong Kong",
    "Japan": "Japan",
    "Korea13": "Korea (含南北韓)",
    "Taiwan": "Taiwan",
}


def build_east_asia_df(csv_path: str | Path) -> pd.DataFrame:
    """Load Table 2 and extract East Asian countries plus East Asia & All-Immigrant totals."""
    _, tables = load_lpr_workbook_csv(csv_path, parse_numeric=True)
    if "Table 2" not in tables:
        raise KeyError("找不到 Table 2，請確認輸入的 CSV 檔案是否包含 Table 2。")

    df = tables["Table 2"]["df"].copy()
    label_col = df.columns[0]
    time_cols = list(df.columns[1:])

    df["_clean_label"] = df[label_col].astype(str).str.strip()

    rows = []
    for raw_name, display_name in EAST_ASIA_MAP.items():
        matched = df[df["_clean_label"] == raw_name]
        if matched.empty:
            raise ValueError(f"在 Table 2 中找不到國家/地區：{raw_name}")
        row_data = {"最後居住國": display_name}
        for col in time_cols:
            row_data[col] = int(matched.iloc[0][col])
        rows.append(row_data)

    east_asia_df = pd.DataFrame(rows)

    # Row: East Asia total per period
    ea_total_row = {"最後居住國": "東亞移民總和"}
    for col in time_cols:
        ea_total_row[col] = int(east_asia_df[col].sum())

    # Row: All immigrants total per period (Table 2 "Total" row)
    total_matched = df[df["_clean_label"] == "Total"]
    if total_matched.empty:
        raise ValueError("在 Table 2 中找不到 Total 列")
    all_total_row = {"最後居住國": "全體移民總和"}
    for col in time_cols:
        all_total_row[col] = int(total_matched.iloc[0][col])

    result_df = pd.concat(
        [east_asia_df, pd.DataFrame([ea_total_row, all_total_row])],
        ignore_index=True,
    )
    return result_df


def export_to_excel(result_df: pd.DataFrame, output_path: str | Path) -> Path:
    """Write formatted Excel workbook with data table and trend chart."""
    wb = Workbook()
    ws = wb.active
    ws.title = "東亞移民"

    headers = list(result_df.columns)
    num_time_cols = len(headers) - 1

    # Styles
    header_fill = PatternFill("solid", fgColor="1F4E78")
    header_font = Font(name="Microsoft JhengHei", size=11, bold=True, color="FFFFFF")
    body_font = Font(name="Microsoft JhengHei", size=10)
    country_font = Font(name="Microsoft JhengHei", size=10, bold=True)
    ea_sum_fill = PatternFill("solid", fgColor="D9E1F2")
    all_sum_fill = PatternFill("solid", fgColor="F2F2F2")
    sum_font = Font(name="Microsoft JhengHei", size=10, bold=True)

    thin_side = Side(style="thin", color="D9D9D9")
    top_double = Side(style="thin", color="1F4E78")
    bottom_double = Side(style="double", color="1F4E78")

    cell_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)
    ea_sum_border = Border(left=thin_side, right=thin_side, top=top_double, bottom=thin_side)
    all_sum_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=bottom_double)

    # Write header row (Row 1)
    for col_idx, h in enumerate(headers, start=1):
        cell = ws.cell(row=1, column=col_idx, value=h)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(
            horizontal="left" if col_idx == 1 else "center",
            vertical="center",
        )
        cell.border = cell_border
    ws.row_dimensions[1].height = 24

    # Write country rows (Rows 2..6) and summary rows (Rows 7..8)
    country_count = len(EAST_ASIA_MAP)
    for r_offset, row in result_df.iterrows():
        excel_row = r_offset + 2
        label = row["最後居住國"]
        is_ea_sum = label == "東亞移民總和"
        is_all_sum = label == "全體移民總和"

        label_cell = ws.cell(row=excel_row, column=1, value=label)
        label_cell.alignment = Alignment(horizontal="left", vertical="center")
        if is_ea_sum:
            label_cell.fill = ea_sum_fill
            label_cell.font = sum_font
            label_cell.border = ea_sum_border
        elif is_all_sum:
            label_cell.fill = all_sum_fill
            label_cell.font = sum_font
            label_cell.border = all_sum_border
        else:
            label_cell.font = country_font
            label_cell.border = cell_border

        for c_idx in range(2, num_time_cols + 2):
            col_name = headers[c_idx - 1]
            col_letter = get_column_letter(c_idx)
            if is_ea_sum:
                # Dynamic Excel SUM formula across the 5 East Asian rows
                val = f"=SUM({col_letter}2:{col_letter}{1 + country_count})"
            else:
                val = int(row[col_name])

            cell = ws.cell(row=excel_row, column=c_idx, value=val)
            cell.number_format = "#,##0"
            cell.alignment = Alignment(horizontal="right", vertical="center")

            if is_ea_sum:
                cell.fill = ea_sum_fill
                cell.font = sum_font
                cell.border = ea_sum_border
            elif is_all_sum:
                cell.fill = all_sum_fill
                cell.font = sum_font
                cell.border = all_sum_border
            else:
                cell.font = body_font
                cell.border = cell_border

        ws.row_dimensions[excel_row].height = 20

    # Auto-fit column widths & freeze panes
    ws.column_dimensions["A"].width = 22
    for c_idx in range(2, num_time_cols + 2):
        col_letter = get_column_letter(c_idx)
        header_len = len(str(headers[c_idx - 1]))
        max_val_len = max(len(f"{int(result_df[headers[c_idx - 1]].max()):,}"), header_len)
        ws.column_dimensions[col_letter].width = max(max_val_len + 3, 12)

    ws.freeze_panes = "B2"

    # Second sheet: Trend Chart for East Asian countries
    chart_ws = wb.create_sheet(title="東亞移民趨勢圖")
    chart = LineChart()
    chart.title = "1820–2022 財年東亞各國移民至美國人數趨勢（Table 2 最後居住國）"
    chart.style = 10
    chart.y_axis.title = "移民人數"
    chart.x_axis.title = "時期（財年）"
    chart.width = 28
    chart.height = 14

    data_ref = Reference(ws, min_col=1, min_row=2, max_col=num_time_cols + 1, max_row=1 + country_count)
    cats_ref = Reference(ws, min_col=2, min_row=1, max_col=num_time_cols + 1)
    chart.add_data(data_ref, from_rows=True, titles_from_data=True)
    chart.set_categories(cats_ref)
    chart_ws.add_chart(chart, "A1")

    out = Path(output_path)
    wb.save(out)
    return out


def main() -> None:
    base_dir = Path(__file__).resolve().parent
    csv_path = base_dir / "table2_data.csv"
    out_path = base_dir / "東亞移民.xlsx"

    result_df = build_east_asia_df(csv_path)
    saved = export_to_excel(result_df, out_path)
    print(f"已輸出 Excel：{saved}")
    print(result_df.to_string(index=False))


if __name__ == "__main__":
    main()
