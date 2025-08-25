import pandas as pd
import os
from openpyxl import Workbook
from openpyxl.styles import PatternFill

def compare_files(file1, file2, output_file,
                  highlight_red=True,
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

    df1.columns = ["Имя", "Сумма"]
    df2.columns = ["Имя", "Сумма"]

    dict1 = dict(zip(df1["Имя"], df1["Сумма"]))
    dict2 = dict(zip(df2["Имя"], df2["Сумма"]))

    all_names = sorted(set(dict1.keys()) | set(dict2.keys()),
                       key=lambda x: str(x))

    file1_name = os.path.basename(file1)
    file2_name = os.path.basename(file2)

    wb = Workbook()
    ws = wb.active
    ws.title = "Сравнение"

    ws.append([
        "п/п",
        f"Наименование (как в {file1_name})",
        f"Наименование (как в {file2_name})",
        f"Значение (как в {file1_name})",
        f"Значение (как в {file2_name})",
        "Разница"
    ])

    green_fill = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")
    yellow_fill = PatternFill(start_color="FFEB9C", end_color="FFEB9C", fill_type="solid")
    red_fill = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")

    row_num = 1
    for i, name in enumerate(all_names, start=1):
        val1 = dict1.get(name, "")
        val2 = dict2.get(name, "")

        diff = ""
        if val1 != "" and val2 != "":
            try:
                diff = float(val1) - float(val2)
            except:
                diff = f"{val1} | {val2}"

        ws.append([i, name if val1 != "" else "", name if val2 != "" else "", val1, val2, diff])

        row_num += 1
        cells = ws[row_num]

        if val1 != "" and val2 != "":
            if val1 == val2 and highlight_green:
                for c in cells: c.fill = green_fill
            elif val1 != val2 and highlight_yellow:
                for c in cells: c.fill = yellow_fill
        else:
            if highlight_red:
                for c in cells: c.fill = red_fill

    if show_summary:
        ws2 = wb.create_sheet("Статистика")
        ws2.append(["Критерий", "Количество"])
        ws2.append(["Значения совпали", sum(1 for n in all_names if dict1.get(n) == dict2.get(n) and dict1.get(n) != "")])
        ws2.append(["Имеются только в {file1_name}", sum(1 for n in all_names if n in dict1 and n not in dict2)])
        ws2.append(["Имеются только в {file2_name}", sum(1 for n in all_names if n in dict2 and n not in dict1)])
        ws2.append(["Имеются в обоих файлах, но с разными значениями", sum(1 for n in all_names if n in dict1 and n in dict2 and dict1[n] != dict2[n])])

    wb.save(output_file)