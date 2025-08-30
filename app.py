# 1. Standard library imports
import os
import threading
import webbrowser
import tempfile
import pandas as pd

# 2. Third-party imports
from flask import Flask, jsonify, request, render_template, send_file

# 3. First-party / local imports
import comparison


def open_browser():
    """Открыть браузер после старта Flask."""
    webbrowser.open("http://127.0.0.1:5000")


app = Flask(__name__)

UPLOAD_FOLDER = "uploads"
os.makedirs(UPLOAD_FOLDER, exist_ok=True)


@app.route("/")
def index():
    return render_template("index.html")


@app.route("/get_columns", methods=["POST"])
def get_columns():
    """Принимаем файл и возвращаем список колонок."""
    file = request.files.get("file")
    if not file:
        return jsonify({"columns": []})

    tmp_path = os.path.join(tempfile.gettempdir(), file.filename)
    file.save(tmp_path)

    try:
        ext = file.filename.lower().split(".")[-1]
        if ext in ["xlsx", "xls"]:
            df = pd.read_excel(tmp_path)
        elif ext == "csv":
            df = pd.read_csv(tmp_path, sep=None, engine="python")
        else:
            return jsonify({"columns": []})
        columns = df.columns.tolist()
    except Exception:
        return jsonify({"columns": []})

    return jsonify({"columns": columns})


@app.route("/compare", methods=["POST"])
def compare():
    """Сравнение двух файлов по выбранным столбцам и опциям подсветки/отчёта."""
    file1 = request.files.get("file1")
    file2 = request.files.get("file2")

    col_name1 = request.form.get("col_name1")
    col_value1 = request.form.get("col_value1")
    col_name2 = request.form.get("col_name2")
    col_value2 = request.form.get("col_value2")

    if not file1 or not file2:
        return "Файлы не загружены", 400
    if not all([col_name1, col_value1, col_name2, col_value2]):
        return "Не выбраны столбцы", 400

    # Чекбоксы: True если чекбокс прислан
    highlight_red = "highlight_red" in request.form
    highlight_yellow = "highlight_yellow" in request.form
    highlight_green = "highlight_green" in request.form
    unmerge_cells = "unmerge_cells" in request.form
    autosize_columns = "autosize_columns" in request.form
    show_summary = "show_summary" in request.form
    # Сохраняем загруженные файлы
    path1 = os.path.join(UPLOAD_FOLDER, file1.filename)
    path2 = os.path.join(UPLOAD_FOLDER, file2.filename)
    file1.save(path1)
    file2.save(path2)

    # Путь для результата
    output_file = os.path.join(UPLOAD_FOLDER, "result.xlsx")

    result_path = comparison.compare_files(
        path1, path2,
        col_name1, col_value1,
        col_name2, col_value2,
        output_file=output_file,
        highlight_red=highlight_red,
        highlight_yellow=highlight_yellow,
        highlight_green=highlight_green,
        show_summary=show_summary,
        unmerge_cells=unmerge_cells,
        autosize_columns=autosize_columns,
    )
    return send_file(result_path, as_attachment=True)


if __name__ == "__main__":
    # Открыть браузер через 1 секунду
    threading.Timer(1.0, open_browser).start()

    app.run(
        host="127.0.0.1",
        port=5000,
        debug=False,
        use_reloader=False  # важно для exe, чтобы не запускалось два раза
    )
