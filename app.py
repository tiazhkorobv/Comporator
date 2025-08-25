# 1. Standard library imports
import os
import threading
import webbrowser
import tempfile
import pandas as pd


# 2. Third-party imports
from flask import Flask,jsonify, request, render_template, send_file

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
    """Принимаем файл и возвращаем список колонок"""
    file = request.files["file"]
    if not file:
        return jsonify({"columns": []})

    tmp_path = os.path.join(tempfile.gettempdir(), file.filename)
    file.save(tmp_path)

    try:
        df = pd.read_excel(tmp_path) if file.filename.endswith(".xlsx") else pd.read_csv(tmp_path)
        columns = df.columns.tolist()
    except Exception:
        return jsonify({"columns": []})

    return jsonify({"columns": columns})

@app.route("/compare", methods=["POST"])
def compare():
    file1 = request.files["file1"]
    file2 = request.files["file2"]
    col_name = request.form["col_name"]
    col_value = request.form["col_value"]

    if not file1 or not file2:
        return "Файлы не загружены", 400

    path1 = os.path.join(UPLOAD_FOLDER, file1.filename)
    path2 = os.path.join(UPLOAD_FOLDER, file2.filename)
    file1.save(path1)
    file2.save(path2)

    result_path = comparison.compare_files(path1, path2, col_name, col_value)

    return send_file(result_path, as_attachment=True)

if __name__ == "__main__":
    # app.run(debug=True)
    Запускаем открытие браузера в отдельном потоке (через 1 секунду)
    threading.Timer(1.0, open_browser).start()

    # Запуск Flask-сервера
    app.run(
        host="127.0.0.1",
        port=5000,
        debug=False,
        use_reloader=False  # важно для exe, чтобы не запускалось два раза
    )
    