import os
import difflib
from openpyxl import Workbook
from openpyxl.styles import PatternFill
from openpyxl.utils import get_column_letter

# ================= CONFIG =================
FOLDER_A = "folder_A"
FOLDER_B = "folder_B"
OUTPUT_DIR = "output"
HTML_DIR = os.path.join(OUTPUT_DIR, "html")
EXCEL_FILE = os.path.join(OUTPUT_DIR, "arxml_diff.xlsx")
FILE_EXTENSIONS = (".arxml",)
# =========================================


# ---------- Styles ----------
FILL_ADDED = PatternFill("solid", fgColor="C6EFCE")
FILL_REMOVED = PatternFill("solid", fgColor="FFC7CE")
FILL_MODIFIED = PatternFill("solid", fgColor="FFEB9C")


def collect_files(base_dir):
    files = {}
    for root, _, filenames in os.walk(base_dir):
        for name in filenames:
            if name.lower().endswith(FILE_EXTENSIONS):
                full = os.path.join(root, name)
                rel = os.path.relpath(full, base_dir)
                files[rel] = full
    return files


def read_lines(path):
    with open(path, "r", encoding="utf-8", errors="ignore") as f:
        return f.readlines()


def write_html_diff(rel_path, file_a, file_b):
    os.makedirs(HTML_DIR, exist_ok=True)

    html_name = rel_path.replace(os.sep, "_") + ".html"
    html_path = os.path.join(HTML_DIR, html_name)

    diff = difflib.HtmlDiff(tabsize=4, wrapcolumn=120)
    html = diff.make_file(
        read_lines(file_a),
        read_lines(file_b),
        fromdesc="Folder A",
        todesc="Folder B"
    )

    with open(html_path, "w", encoding="utf-8") as f:
        f.write(html)

    return html_name


# ================= MAIN =================
os.makedirs(OUTPUT_DIR, exist_ok=True)

files_a = collect_files(FOLDER_A)
files_b = collect_files(FOLDER_B)
all_files = sorted(set(files_a) | set(files_b))

wb = Workbook()
summary = wb.active
summary.title = "SUMMARY"
summary.append(["File Path", "Status", "HTML Diff"])

for rel_path in all_files:
    in_a = rel_path in files_a
    in_b = rel_path in files_b

    if in_a and not in_b:
        summary.append([rel_path, "ONLY_IN_A", ""])
        continue

    if in_b and not in_a:
        summary.append([rel_path, "ONLY_IN_B", ""])
        continue

    lines_a = read_lines(files_a[rel_path])
    lines_b = read_lines(files_b[rel_path])

    if lines_a == lines_b:
        summary.append([rel_path, "IDENTICAL", ""])
        continue

    # ---------- DIFFERENT ----------
    html_file = write_html_diff(rel_path, files_a[rel_path], files_b[rel_path])

    summary.append([rel_path, "DIFFERENT", html_file])
    row = summary.max_row

    # Link to HTML
    summary.cell(row=row, column=3).hyperlink = f"html/{html_file}"
    summary.cell(row=row, column=3).style = "Hyperlink"

    # Create Excel diff sheet
    sheet_name = rel_path.replace(os.sep, "_")[:31]
    ws = wb.create_sheet(sheet_name)

    summary.cell(row=row, column=1).hyperlink = f"#{sheet_name}!A1"
    summary.cell(row=row, column=1).style = "Hyperlink"

    ws.append(["Line No", "Folder A", "Folder B", "Change Type"])

    diff = difflib.ndiff(lines_a, lines_b)
    line_no = 1

    for d in diff:
        code = d[:2]
        text = d[2:].rstrip()

        if code == "  ":
            ws.append([line_no, text, text, "UNCHANGED"])
            line_no += 1

        elif code == "- ":
            ws.append([line_no, text, "", "REMOVED"])
            ws.cell(ws.max_row, 2).fill = FILL_REMOVED
            line_no += 1

        elif code == "+ ":
            ws.append([line_no, "", text, "ADDED"])
            ws.cell(ws.max_row, 3).fill = FILL_ADDED

    for col in range(1, 5):
        ws.column_dimensions[get_column_letter(col)].width = 45

wb.save(EXCEL_FILE)

print("Reports generated:")
print("Excel:", EXCEL_FILE)
print("HTML folder:", HTML_DIR)
