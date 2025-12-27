from flask import Flask, request, send_file, render_template_string
import os
import subprocess

app = Flask(__name__)

UPLOAD_FOLDER = "uploads"
os.makedirs(UPLOAD_FOLDER, exist_ok=True)

HTML = """
<!doctype html>
<title>PDF to Word Converter</title>
<h2>Upload PDF</h2>
<form method=post enctype=multipart/form-data>
  <input type=file name=pdf required>
  <input type=submit value=Convert>
</form>
"""

@app.route("/", methods=["GET", "POST"])
def upload_pdf():
    if request.method == "POST":
        file = request.files["pdf"]
        input_path = os.path.join(UPLOAD_FOLDER, "input.pdf")
        file.save(input_path)

        # Run your existing script
        subprocess.run(["python3", "app.py"], check=True)

        return send_file(
            "output.docx",
            as_attachment=True,
            download_name="output.docx"
        )

    return render_template_string(HTML)

if __name__ == "__main__":
    app.run(host="0.0.0.0", port=5000)
