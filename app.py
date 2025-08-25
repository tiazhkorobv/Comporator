# 1. Standard library imports
import os
import threading
import webbrowser

# 2. Third-party imports
from flask import Flask, request, render_template, send_file

# 3. First-party / local imports
import comparison

def open_browser():
    """Открыть браузер после старта Flask."""
    webbrowser.open("http://127.0.0.1:5000")

app = Flask(__name__)

UPLOAD_FOLDER = "uploads"
os.makedirs(UPLOAD_FOLDER, exist_ok=True)

@app.route("/", methods=["GET", "POST"])
def index():
    if request.method == "POST":
        file1 = request.files["file1"]
        file2 = request.files["file2"]

        path1 = os.path.join(UPLOAD_FOLDER, file1.filename)
        path2 = os.path.join(UPLOAD_FOLDER, file2.filename)

        file1.save(path1)
        file2.save(path2)

        # параметры из формы
        highlight_red = "highlight_red" in request.form
        highlight_yellow = "highlight_yellow" in request.form
        highlight_green = "highlight_green" in request.form
        show_summary = "show_summary" in request.form

        output_file = "Comparison.xlsx"
        comparison.compare_files(
            path1, path2, output_file,
            highlight_red=highlight_red,
            highlight_yellow=highlight_yellow,
            highlight_green=highlight_green,
            show_summary=show_summary
        )

        return send_file(output_file, as_attachment=True)

    return render_template("index.html")

if __name__ == "__main__":
    # Запускаем открытие браузера в отдельном потоке (через 1 секунду)
    threading.Timer(1.0, open_browser).start()

    # Запуск Flask-сервера
    app.run(
        host="127.0.0.1",
        port=5000,
        debug=False,
        use_reloader=False  # важно для exe, чтобы не запускалось два раза
    )
