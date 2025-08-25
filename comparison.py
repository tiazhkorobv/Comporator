import os
import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import PatternFill
from openpyxl.styles.differential import DifferentialStyle
from openpyxl.formatting.rule import Rule, FormulaRule


def _to_number_or_str(x):
    """Пытаемся сравнивать численно; если не получилось — сравниваем как строки."""
    # None/NaN → None
    if pd.isna(x):
        return None
    # сначала пробуем как число
    try:
        return float(str(x).replace(" ", "").replace(",", "."))  # поддержим '1 234,56'
    except Exception:
        # иначе нормализованная строка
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
):
    # 1) Загружаем исходники полностью (для копии листов)
    ext1 = os.path.splitext(path1)[1].lower()
    ext2 = os.path.splitext(path2)[1].lower()

    if ext1 in [".xlsx", ".xls"]:
        df1_full = pd.read_excel(path1)
    else:
        df1_full = pd.read_csv(path1, sep=None, engine="python")

    if ext2 in [".xlsx", ".xls"]:
        df2_full = pd.read_excel(path2)
    else:
        df2_full = pd.read_csv(path2, sep=None, engine="python")

    file1_name = os.path.basename(path1)
    file2_name = os.path.basename(path2)

    # 2) Столбцы, выбранные пользователем
    # (для расчётов используем только их, но листы копируем полностью)
    if col_name1 not in df1_full.columns or col_value1 not in df1_full.columns:
        raise ValueError("Выбранные столбцы не найдены в файле 1.")
    if col_name2 not in df2_full.columns or col_value2 not in df2_full.columns:
        raise ValueError("Выбранные столбцы не найдены в файле 2.")

    df1 = df1_full[[col_name1, col_value1]].copy()
    df2 = df2_full[[col_name2, col_value2]].copy()
    df1.columns = ["Наименование", "Значение_файл1"]
    df2.columns = ["Наименование", "Значение_файл2"]

    # Уберём строки без наименования
    df1 = df1[~df1["Наименование"].isna()]
    df2 = df2[~df2["Наименование"].isna()]

    # Преобразуем значения для сравнения
    dict1 = {}
    for k, v in zip(df1["Наименование"], df1["Значение_файл1"]):
        dict1[k] = _to_number_or_str(v)

    dict2 = {}
    for k, v in zip(df2["Наименование"], df2["Значение_файл2"]):
        dict2[k] = _to_number_or_str(v)

    # 3) Сформируем лист "Сравнение"
    all_keys = sorted(set(dict1.keys()) | set(dict2.keys()), key=lambda x: str(x))
    rows = []
    stats_count = {
        "Совпадают": 0,
        "Разные значения": 0,
        f"Только в {file1_name}": 0,
        f"Только в {file2_name}": 0,
    }

    def values_equal(a, b):
        if a is None and b is None:
            return True
        if a is None or b is None:
            return False
        return a == b

    for name in all_keys:
        v1 = dict1.get(name, None)
        v2 = dict2.get(name, None)
        # для вывода оставим исходное (как было в файлах), не нормализованное:
        out_v1 = next((orig for k, orig in zip(df1["Наименование"], df1_full[col_value1]) if k == name), None)
        out_v2 = next((orig for k, orig in zip(df2["Наименование"], df2_full[col_value2]) if k == name), None)

        if v1 is None and v2 is not None:
            status = f"Только в {file2_name}"
            stats_count[status] += 1
        elif v2 is None and v1 is not None:
            status = f"Только в {file1_name}"
            stats_count[status] += 1
        else:
            if values_equal(v1, v2):
                status = "Совпадают"
                stats_count[status] += 1
            else:
                status = "Разные значения"
                stats_count[status] += 1

        rows.append([name, out_v1, out_v2, status])

    df_compare = pd.DataFrame(rows, columns=["Наименование", f"Значение_{file1_name}", f"Значение_{file2_name}", "Статус"])

    # Итоги для листа "Статистика"
    def _to_num_series(series):
        return pd.to_numeric(series, errors="coerce")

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

    # 4) Пишем все листы
    with pd.ExcelWriter(output_file, engine="openpyxl") as writer:
        df_compare.to_excel(writer, sheet_name="Сравнение", index=False)
        # Полные копии файлов с добавлением статуса сделаем после записи через openpyxl
        df1_full.to_excel(writer, sheet_name=f"Файл1 - {file1_name}", index=False)
        df2_full.to_excel(writer, sheet_name=f"Файл2 - {file2_name}", index=False)
        if show_summary:
            df_stats.to_excel(writer, sheet_name="Статистика", index=False)

    # 5) Доработка оформления (условное форматирование, статусы на листах 1/2, фильтры)
    wb = load_workbook(output_file)

    # --- Лист "Сравнение": условная подсветка строк по колонке "Статус"
    ws_cmp = wb["Сравнение"]
    max_row = ws_cmp.max_row
    if max_row >= 2:
        data_range = f"A2:D{max_row}"  # красим всю строку
        # цвета (мягкие)
        fill_green = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")
        fill_yellow = PatternFill(start_color="FFEB9C", end_color="FFEB9C", fill_type="solid")
        fill_red = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")

        # if highlight_green:
        #     ws_cmp.conditional_formatting.add(
        #         data_range,
        #         FormulaRule(formula=['$D2="Совпадают"'], dxf=DifferentialStyle(fill=fill_green), stopIfTrue=False)
        #     )
        # if highlight_yellow:
        #     ws_cmp.conditional_formatting.add(
        #         data_range,
        #         FormulaRule(formula=['$D2="Разные значения"'], dxf=DifferentialStyle(fill=fill_yellow), stopIfTrue=False)
        #     )
        # if highlight_red:
        #     # любое "Только в ..."
        #     ws_cmp.conditional_formatting.add(
        #         data_range,
        #         FormulaRule(formula=['NOT(ISERROR(SEARCH("Только в ",$D2)))'], dxf=DifferentialStyle(fill=fill_red), stopIfTrue=False)
        #     )

        ws_cmp.auto_filter.ref = ws_cmp.dimensions
        ws_cmp.freeze_panes = "A2"

    # --- Листы "Файл1" и "Файл2": добавляем статус в колонку A + условная подсветка этой колонки + фильтр
    def mark_sheet(sheet_name, source_df, other_dict, other_filename, key_col, val_col):
        ws = wb[sheet_name]
        ws.insert_cols(1)
        ws.cell(row=1, column=1, value="Статус")

        # Для каждой строки определим статус по ключу/значению
        # Находим индексы исходных колонок (с учётом вставки)
        # Теперь key в колонке 3? Нет: мы вставили слева одну колонку,
        # значит индекс сместился на +1: key_col_index = исходный индекс + 2 (1 для 1-based и 1 за вставку)
        header = [cell.value for cell in ws[1]]
        try:
            key_idx = header.index(key_col) + 1  # текущая позиция (после вставки)
            val_idx = header.index(val_col) + 1
        except ValueError:
            # если вдруг не нашли — просто прерываем разметку
            return

        for r in range(2, ws.max_row + 1):
            key = ws.cell(row=r, column=key_idx).value
            val = ws.cell(row=r, column=val_idx).value
            key_norm = key if key is not None else None
            val_norm = _to_number_or_str(val)

            if key_norm in other_dict:
                if _to_number_or_str(other_dict[key_norm]) == val_norm:
                    status = f"Имеется в {other_filename}"
                else:
                    status = f"Имеется в {other_filename}, но с другим значением"
            else:
                status = f"Не имеется в {other_filename}"
            ws.cell(row=r, column=1, value=status)

        # Фильтр и заморозка
        ws.auto_filter.ref = ws.dimensions
        ws.freeze_panes = "B2"

        # Условное форматирование по тексту в колонке A
        fill_green = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")
        fill_yellow = PatternFill(start_color="FFEB9C", end_color="FFEB9C", fill_type="solid")
        fill_red = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")

        dxf_g = DifferentialStyle(fill=fill_green)
        dxf_y = DifferentialStyle(fill=fill_yellow)
        dxf_r = DifferentialStyle(fill=fill_red)

        rng = f"A2:A{ws.max_row}"
        rule_g = Rule(type="containsText", operator="containsText", text=f"Имеется в {other_filename}", dxf=dxf_g)
        rule_y = Rule(type="containsText", operator="containsText", text="другим значением", dxf=dxf_y)
        rule_r = Rule(type="containsText", operator="containsText", text="Не имеется", dxf=dxf_r)

        ws.conditional_formatting.add(rng, rule_g)
        ws.conditional_formatting.add(rng, rule_y)
        ws.conditional_formatting.add(rng, rule_r)

    # Подготовим словари "другого" файла для статусов на листах
    # (берём именно те словари, что использовали для сравнения)
    other1 = dict2  # для листа Файл1 сравниваем с данными файла 2
    other2 = dict1  # для листа Файл2 сравниваем с данными файла 1

    mark_sheet(f"Файл1 - {file1_name}", df1_full, other1, file2_name, col_name1, col_value1)
    mark_sheet(f"Файл2 - {file2_name}", df2_full, other2, file1_name, col_name2, col_value2)

    wb.save(output_file)
    return output_file
