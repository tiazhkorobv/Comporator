import os
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import PatternFill
from openpyxl import load_workbook
from openpyxl.worksheet.table import Table, TableStyleInfo


def compare_files(file1, file2, output_file,
                  col_name, col_value, highlight_red=True,
                  highlight_yellow=True,
                  highlight_green=True,
                  show_summary=True):
    try:
        df1 = pd.read_excel(file1)
    except:
        df1 = pd.read_csv(file1)

    try:
        df2 = pd.read_excel(file2)
    except:
        df2 = pd.read_csv(file2)
# def compare_files(file1, file2, col_name, col_value):
#     df1 = pd.read_excel(file1) if file1.endswith(".xlsx") else pd.read_csv(file1)
#     df2 = pd.read_excel(file2) if file2.endswith(".xlsx") else pd.read_csv(file2)

    # словари для быстрого поиска
    dict1 = dict(zip(df1[col_name], df1[col_value]))
    dict2 = dict(zip(df2[col_name], df2[col_value]))

    comparison = []
    stats = {"Совпадают": 0, "Разные значения": 0, "Только в {file1_name}": 0, "Только в {file2_name}": 0}

    for k, v in dict1.items():
        if k in dict2:
            if dict2[k] == v:
                comparison.append([k, v, dict2[k], "Совпадают"])
                stats["Совпадают"] += 1
            else:
                comparison.append([k, v, dict2[k], "Разные значения"])
                stats["Разные значения"] += 1
        else:
            comparison.append([k, v, None, "Только в {file1_name}"])
            stats["Только в {file1_name}"] += 1

    for k, v in dict2.items():
        if k not in dict1:
            comparison.append([k, None, v, "Только в {file2_name}"])
            stats["Только в {file2_name}"] += 1

    # создаем итоговый Excel
    result_path = "result.xlsx"
    with pd.ExcelWriter(result_path, engine="openpyxl") as writer:
        pd.DataFrame(comparison, columns=[col_name, "Значение_{file1_name}", "Значение_{file2_name}", "Статус"]).to_excel(writer, sheet_name="Сравнение", index=False)
        df1.to_excel(writer, sheet_name="Файл1 - {file1_name}", index=False)
        df2.to_excel(writer, sheet_name="Файл2 - {file2_name}", index=False)
        pd.DataFrame(list(stats.items()), columns=["Метрика", "Количество"]).to_excel(writer, sheet_name="Статистика", index=False)

    # дорабатываем оформление через openpyxl
    wb = load_workbook(result_path)

    def mark_sheet(sheet_name, dictA, dictB, other_file):
        ws = wb[sheet_name]
        ws.insert_cols(1)
        ws.cell(row=1, column=1, value="Статус")

        for row in range(2, ws.max_row + 1):
            key = ws.cell(row=row, column=2).value
            value = ws.cell(row=row, column=3).value
            if key in dictB:
                if dictB[key] == value:
                    status = f"Имеется в {other_file}"
                else:
                    status = f"Имеется в {other_file}, но с другим значением"
            else:
                status = f"Не имеется в {other_file}"
            ws.cell(row=row, column=1, value=status)

        ws.auto_filter.ref = ws.dimensions

        green = PatternFill(start_color="C6EFCE", fill_type="solid")
        red = PatternFill(start_color="FFC7CE", fill_type="solid")
        yellow = PatternFill(start_color="FFEB9C", fill_type="solid")

        for row in range(2, ws.max_row + 1):
            cell = ws.cell(row=row, column=1)
            if "Имеется" in cell.value and "другим" not in cell.value:
                cell.fill = green
            elif "Не имеется" in cell.value:
                cell.fill = red
            elif "другим значением" in cell.value:
                cell.fill = yellow

    mark_sheet("Файл1 - {file1_name}", dict1, dict2, "Файл2 - {file2_name}")
    mark_sheet("Файл2 - {file1_name}", dict2, dict1, "Файл1 - {file1_name}")

    wb.save(result_path)
    return result_path




#     df1.columns = ["Имя", "Сумма"]
#     df2.columns = ["Имя", "Сумма"]

#     dict1 = dict(zip(df1["Имя"], df1["Сумма"]))
#     dict2 = dict(zip(df2["Имя"], df2["Сумма"]))

#     all_names = sorted(set(dict1.keys()) | set(dict2.keys()),
#                        key=lambda x: str(x))

#     file1_name = os.path.basename(file1)
#     file2_name = os.path.basename(file2)

#     wb = Workbook()
#     ws = wb.active
#     ws.title = "Сравнение"

#     ws.append([
#         "п/п",
#         f"Наименование (как в {file1_name})",
#         f"Наименование (как в {file2_name})",
#         f"Значение (как в {file1_name})",
#         f"Значение (как в {file2_name})",
#         "Разница"
#     ])

#     green_fill = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")
#     yellow_fill = PatternFill(start_color="FFEB9C", end_color="FFEB9C", fill_type="solid")
#     red_fill = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")

#     row_num = 1
#     for i, name in enumerate(all_names, start=1):
#         val1 = dict1.get(name, "")
#         val2 = dict2.get(name, "")

#         diff = ""
#         if val1 != "" and val2 != "":
#             try:
#                 diff = float(val1) - float(val2)
#             except:
#                 diff = f"{val1} | {val2}"

#         ws.append([i, name if val1 != "" else "", name if val2 != "" else "", val1, val2, diff])

#         row_num += 1
#         cells = ws[row_num]

#         if val1 != "" and val2 != "":
#             if val1 == val2 and highlight_green:
#                 for c in cells: c.fill = green_fill
#             elif val1 != val2 and highlight_yellow:
#                 for c in cells: c.fill = yellow_fill
#         else:
#             if highlight_red:
#                 for c in cells: c.fill = red_fill

#     if show_summary:
#         ws2 = wb.create_sheet("Статистика")
#         ws2.append(["Критерий", "Количество"])
#         ws2.append(["Значения совпали", sum(1 for n in all_names if dict1.get(n) == dict2.get(n) and dict1.get(n) != "")])
#         ws2.append(["Имеются только в {file1_name}", sum(1 for n in all_names if n in dict1 and n not in dict2)])
#         ws2.append(["Имеются только в {file2_name}", sum(1 for n in all_names if n in dict2 and n not in dict1)])
#         ws2.append(["Имеются в обоих файлах, но с разными значениями", sum(1 for n in all_names if n in dict1 and n in dict2 and dict1[n] != dict2[n])])

#     wb.save(output_file)