from flask import Flask, request, render_template_string, send_file
import os
from datetime import datetime

from budget_automation import run_automation

app = Flask(__name__)

# jednostavan HTML template direktno u kodu (da ne pravimo posebne fajlove)
HTML_FORM = """
<!doctype html>
<html>
<head>
  <title>Digital Budget Automation</title>
</head>
<body>
  <h2>Upload 2025 Digital budget flowplan.xlsx</h2>
  <form method="post" enctype="multipart/form-data">
    <label>Excel file:</label>
    <input type="file" name="file" accept=".xlsx" required><br><br>

    <label>Current month (1-12):</label>
    <input type="number" name="current_month" min="1" max="12" value="11" required><br><br>

    <button type="submit">Process</button>
  </form>
  {% if error %}
    <p style="color:red;">{{ error }}</p>
  {% endif %}
</body>
</html>
"""


@app.route("/", methods=["GET", "POST"])
def index():
    if request.method == "GET":
        return render_template_string(HTML_FORM)

    # POST == upload fajla
    if "file" not in request.files:
        return render_template_string(HTML_FORM, error="No file part")

    file = request.files["file"]
    if file.filename == "":
        return render_template_string(HTML_FORM, error="No selected file")

    try:
        current_month = int(request.form.get("current_month", "11"))
    except ValueError:
        current_month = 11

    # sačuvamo upload u privremeni fajl
    upload_dir = "uploads"
    os.makedirs(upload_dir, exist_ok=True)

    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    input_filename = f"input_{timestamp}.xlsx"
    input_path = os.path.join(upload_dir, input_filename)
    file.save(input_path)

    # pokrenemo automatizaciju
    try:
        output_path = run_automation(input_path, current_month=current_month)
    except Exception as e:
        return render_template_string(
            HTML_FORM, error=f"Error while processing file: {e}"
        )

    # pošaljemo fajl korisniku
    return send_file(
        output_path,
        as_attachment=True,
        download_name=os.path.basename(output_path),
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )


if __name__ == "__main__":
    # lokalno pokretanje
    app.run(host="0.0.0.0", port=5000, debug=True)
