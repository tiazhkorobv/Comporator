import os
import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import PatternFill


def _to_number_or_str(x):
    """Пытаемся сравнивать численно; если не получилось — сравниваем как строки."""
    if pd.isna(x):
        return None
    try:
        return float(str(x).replace(" ", "").replace(",", "."))
    except Exception:
        return str(x).strip()


def compare_files(
    path1, path2,
    col_name1, col_value1,
    col_name2, col_value2,
    output_file="result.xlsx",
    highlight_red=True,
    highlight_yellow=True,
    highlight_green=True,
    show_summary=True,
    unmerge_cells=True,
    autosize_columns=True
):
    # --- Загружаем файлы ---
    ext1 = os.path.splitext(path1)[1].lower()
    ext2 = os.path.splitext(path2)[1].lower()

    df1_full = pd.read_excel(path1) if ext1 in [".xls", ".xlsx"] else pd.read_csv(path1, sep=None, engine="python")
    df2_full = pd.read_excel(path2) if ext2 in [".xls", ".xlsx"] else pd.read_csv(path2, sep=None, engine="python")

    file1_name = os.path.basename(path1)
    file2_name = os.path.basename(path2)

    # --- Проверка колонок ---
    if col_name1 not in df1_full.columns or col_value1 not in df1_full.columns:
        raise ValueError("Выбранные столбцы не найдены в файле 1.")
    if col_name2 not in df2_full.columns or col_value2 not in df2_full.columns:
        raise ValueError("Выбранные столбцы не найдены в файле 2.")

    df1 = df1_full[[col_name1, col_value1]].copy()
    df2 = df2_full[[col_name2, col_value2]].copy()
    df1.columns = ["Наименование", "Значение_файл1"]
    df2.columns = ["Наименование", "Значение_файл2"]

    df1 = df1[~df1["Наименование"].isna()]
    df2 = df2[~df2["Наименование"].isna()]

    dict1 = {k: _to_number_or_str(v) for k, v in zip(df1["Наименование"], df1["Значение_файл1"])}
    dict2 = {k: _to_number_or_str(v) for k, v in zip(df2["Наименование"], df2["Значение_файл2"])}

    # --- Формируем лист "Сравнение" ---
    all_keys = sorted(set(dict1.keys()) | set(dict2.keys()), key=lambda x: str(x))
    rows = []
    stats_count = {"Совпадают": 0, "Разные значения": 0, f"Только в {file1_name}": 0, f"Только в {file2_name}": 0}

    for name in all_keys:
        v1 = dict1.get(name)
        v2 = dict2.get(name)
        out_v1 = next((orig for k, orig in zip(df1["Наименование"], df1_full[col_value1]) if k == name), None)
        out_v2 = next((orig for k, orig in zip(df2["Наименование"], df2_full[col_value2]) if k == name), None)

        if v1 is None and v2 is not None:
            status = f"Только в {file2_name}"
            stats_count[status] += 1
        elif v2 is None and v1 is not None:
            status = f"Только в {file1_name}"
            stats_count[status] += 1
        else:
            if v1 == v2:
                status = "Совпадают"
                stats_count[status] += 1
            else:
                status = "Разные значения"
                stats_count[status] += 1
        rows.append([name, out_v1, out_v2, status])

    df_compare = pd.DataFrame(rows, columns=["Наименование", f"Значение_{file1_name}", f"Значение_{file2_name}", "Статус"])

    # --- Статистика ---
    def _to_num_series(series): return pd.to_numeric(series, errors="coerce")
    total1 = _to_num_series(df_compare[f"Значение_{file1_name}"]).sum(skipna=True)
    total2 = _to_num_series(df_compare[f"Значение_{file2_name}"]).sum(skipna=True)
    diff_total = total2 - total1

    df_stats = pd.DataFrame([
        ["Совпадают", stats_count["Совпадают"]],
        ["Разные значения", stats_count["Разные значения"]],
        [f"Только в {file1_name}", stats_count[f"Только в {file1_name}"]],
        [f"Только в {file2_name}", stats_count[f"Только в {file2_name}"]],
        ["Итого по файл 1", total1],
        ["Итого по файл 2", total2],
        ["Разница (ф2 - ф1)", diff_total],
    ], columns=["Метрика", "Значение"])

    # --- Запись листов ---
    with pd.ExcelWriter(output_file, engine="openpyxl") as writer:
        df_compare.to_excel(writer, sheet_name="Сравнение", index=False)
        df1_full.to_excel(writer, sheet_name=f"Файл1 - {file1_name}", index=False)
        df2_full.to_excel(writer, sheet_name=f"Файл2 - {file2_name}", index=False)
        if show_summary:
            df_stats.to_excel(writer, sheet_name="Статистика", index=False)

    # --- Подсветка построчно ---
    wb = load_workbook(output_file)
    ws_cmp = wb["Сравнение"]

    fill_green = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")
    fill_yellow = PatternFill(start_color="FFEB9C", end_color="FFEB9C", fill_type="solid")
    fill_red = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")

    for row in ws_cmp.iter_rows(min_row=2, max_row=ws_cmp.max_row, min_col=1, max_col=4):
        status_cell = row[3]  # колонка D = Статус
        if highlight_green and status_cell.value == "Совпадают":
            for cell in row:
                cell.fill = fill_green
        elif highlight_yellow and status_cell.value == "Разные значения":
            for cell in row:
                cell.fill = fill_yellow
        elif highlight_red and (status_cell.value.startswith(f"Только в {file1_name}") or
                               status_cell.value.startswith(f"Только в {file2_name}")):
            for cell in row:
                cell.fill = fill_red

    # --- Листы Файл1 и Файл2 ---
    def mark_sheet(sheet_name, other_dict, other_filename):
        ws = wb[sheet_name]
        ws.insert_cols(1)
        ws.cell(row=1, column=1, value="Статус")
        for r in range(2, ws.max_row + 1):
            key = ws.cell(r, 2).value
            val = _to_number_or_str(ws.cell(r, 3).value)
            if key in other_dict:
                if _to_number_or_str(other_dict[key]) == val:
                    status = f"Имеется в {other_filename}"
                else:
                    status = f"Имеется в {other_filename}, но с другим значением"
            else:
                status = f"Не имеется в {other_filename}"
            ws.cell(r, 1, value=status)

        for row in ws.iter_rows(min_row=2, max_row=ws.max_row, min_col=1, max_col=ws.max_column):
            status_cell = row[0]
            if highlight_green and "Имеется в" in status_cell.value and "другим значением" not in status_cell.value:
                for cell in row:
                    cell.fill = fill_green
            elif highlight_yellow and "другим значением" in status_cell.value:
                for cell in row:
                    cell.fill = fill_yellow
            elif highlight_red and "Не имеется" in status_cell.value:
                for cell in row:
                    cell.fill = fill_red

        ws.auto_filter.ref = ws.dimensions
        ws.freeze_panes = "B2"
    
      # --- Новые функции ---
    if unmerge_cells:
        for ws in wb.worksheets:
            merged_ranges = list(ws.merged_cells.ranges)
            for merged_range in merged_ranges:
                top_left_value = ws[merged_range.coord.split(":")[0]].value
                ws.unmerge_cells(str(merged_range))
                for row in ws[merged_range.coord]:
                    for cell in row:
                        cell.value = top_left_value

    if autosize_columns:
        for ws in wb.worksheets:
            for col in ws.columns:
                max_length = 0
                col_letter = col[0].column_letter
                for cell in col:
                    try:
                        if cell.value:
                            max_length = max(max_length, len(str(cell.value)))
                    except:
                        pass
                adjusted_width = max_length + 2
                ws.column_dimensions[col_letter].width = adjusted_width
    
    mark_sheet(f"Файл1 - {file1_name}", dict2, file2_name)
    mark_sheet(f"Файл2 - {file2_name}", dict1, file1_name)

    wb.save(output_file)
    return output_file
