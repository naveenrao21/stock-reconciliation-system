
from flask import Flask, render_template, request
import pandas as pd
from io import BytesIO

app = Flask(__name__)

# Application configuration
app.config["MAX_CONTENT_LENGTH"] = 20 * 1024 * 1024

ALLOWED_EXTENSIONS = {"xlsx", "xls"}


def allowed_file(filename):
    return (
        "." in filename
        and filename.rsplit(".", 1)[1].lower() in ALLOWED_EXTENSIONS
    )


def inspect_excel(file):
    """Read Excel worksheets and identify their columns."""

    excel_data = BytesIO(file.read())
    workbook = pd.ExcelFile(excel_data)

    sheets = []

    for sheet_name in workbook.sheet_names:
        df = pd.read_excel(workbook, sheet_name=sheet_name)

        sheets.append({
            "sheet_name": sheet_name,
            "columns": df.columns.astype(str).tolist(),
            "total_rows": len(df),
            "preview": df.head(5).fillna("").to_dict("records")
        })

    return sheets


@app.route("/")
def home():
    return render_template("index.html")


@app.route("/upload", methods=["POST"])
def upload_files():

    master_file = request.files.get("master_file")
    location_file = request.files.get("location_file")

    if not master_file or not location_file:
        return render_template(
            "index.html",
            error="Please upload both Excel files."
        )

    if not master_file.filename or not location_file.filename:
        return render_template(
            "index.html",
            error="Please select both Excel files."
        )

    if not allowed_file(master_file.filename):
        return render_template(
            "index.html",
            error="Invalid Master Excel file format."
        )

    if not allowed_file(location_file.filename):
        return render_template(
            "index.html",
            error="Invalid Location Excel file format."
        )

    try:
        master_sheets = inspect_excel(master_file)
        location_sheets = inspect_excel(location_file)

        return render_template(
            "index.html",
            master_sheets=master_sheets,
            location_sheets=location_sheets,
            success="Both Excel files uploaded successfully."
        )

    except Exception as e:
        return render_template(
            "index.html",
            error=f"Unable to read Excel files: {str(e)}"
        )


@app.errorhandler(413)
def file_too_large(error):
    return render_template(
        "index.html",
        error="File size exceeds the 20 MB limit."
    ), 413


if __name__ == "__main__":
    app.run(debug=True)
