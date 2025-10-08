import os
import json
import tkinter as tk
from tkinter import ttk, messagebox, filedialog
from openpyxl import Workbook
from openpyxl.utils import get_column_letter
from openpyxl.styles import Alignment, Font
import win32com.client as win32
from dbfread import DBF
import datetime
import time
import ctypes  # <-- For setting Windows taskbar icon

# =========================================================
# Helpers
# =========================================================


def _norm_text(val):
    """Normalize a value:
       - Convert to string
       - Strip whitespace
       - Convert to uppercase
       - Ensure None returns as empty string
    """
    return "" if val is None else str(val).strip().upper()


def _row_matches_filters(row, filters):
    """Check if a DBF row satisfies all filters defined in JSON rules."""
    for f in filters:
        col = f["column"]
        op = f["operator"]
        val = f.get("value", None)

        if col not in row:
            raise KeyError(f"Column '{col}' not found in DBF.")

        cell = _norm_text(row[col])

        if op == "=":
            if isinstance(val, list):
                if cell not in {_norm_text(v) for v in val}:
                    return False
            else:
                if cell != _norm_text(val):
                    return False
        elif op == "!=":
            if isinstance(val, list):
                if cell in {_norm_text(v) for v in val}:
                    return False
            else:
                if cell == _norm_text(val):
                    return False
        elif op == "startswith":
            if isinstance(val, list):
                if not any(cell.startswith(_norm_text(v)) for v in val):
                    return False
            else:
                if not cell.startswith(_norm_text(val)):
                    return False
        else:
            raise ValueError(f"Unsupported operator '{op}' in JSON rules.")
    return True


# =========================================================
# Calculate Header Counts
# =========================================================

def calculate_header_counts(rules_folder, dbf_folder_path):
    """Read JSON rules and DBF files, calculate counts or sums per group."""

    results = {}
    group_by_map = {}

    for file_name in os.listdir(rules_folder):
        if not file_name.endswith(".json"):
            continue

        with open(os.path.join(rules_folder, file_name), "r", encoding="utf-8") as f:
            rules = json.load(f)

        for header, rule_sets in rules.items():
            header_counts = results.get(header, {})

            for rule in rule_sets:
                if "formula" in rule:
                    header_counts["_formula"] = rule["formula"]
                    results[header] = header_counts
                    continue

                files = rule.get("source_files", [])
                filters = rule.get("filters", [])
                group_col = rule.get("group_by", "OPERATIONA")
                divide_by = rule.get("divide_by", 1)
                sum_col = rule.get("sum_column", None)

                group_by_map[header] = group_col
                agg = {}

                for file in files:
                    file_path = os.path.join(dbf_folder_path, file)
                    if not os.path.exists(file_path):
                        print(f"Warning: {file_path} does not exist.")
                        continue

                    try:
                        table = DBF(file_path, encoding="cp1252")
                    except Exception as e:
                        print(f"Failed to open {file_path}: {e}")
                        continue

                    for row in table:
                        try:
                            if not _row_matches_filters(row, filters):
                                continue
                        except KeyError:
                            raise

                        if group_col not in row:
                            raise KeyError(
                                f"Grouping column '{group_col}' not found in DBF.")

                        key = _norm_text(row[group_col])
                        if key == "":
                            continue

                        if sum_col:
                            if sum_col not in row:
                                raise KeyError(
                                    f"Sum column '{sum_col}' not found in DBF.")
                            val_raw = row[sum_col]
                            try:
                                val_num = float(val_raw)
                            except (TypeError, ValueError):
                                val_num = 0.0
                            agg[key] = agg.get(key, 0.0) + val_num
                        else:
                            agg[key] = agg.get(key, 0.0) + 1.0

                if sum_col:
                    for k, v in agg.items():
                        total = v / (divide_by if divide_by else 1)
                        header_counts[k] = header_counts.get(
                            k, 0.0) + float(total)
                else:
                    for k, v in agg.items():
                        header_counts[k] = header_counts.get(k, 0.0) + float(v)

            results[header] = header_counts
    return results, group_by_map


# =========================================================
# GUI: Folder Picker
# =========================================================

def get_input_folder():
    """Open folder selection dialog for DBF files."""
    root = tk.Tk()
    root.withdraw()
    folder_selected = filedialog.askdirectory(
        title="Select Folder Containing DBF Files")
    root.destroy()
    if not folder_selected:
        messagebox.showerror(
            "Error", "You must select a folder containing DBF files.")
        raise SystemExit
    return folder_selected


# =========================================================
# GUI: Year & Month Selection
# =========================================================

def get_year_month():
    """Pop-up window for selecting report year and month."""
    root = tk.Tk()

    # --- Set AppUserModelID so Windows taskbar uses custom icon ---
    try:
        appid = "TNB.GIS.AssetReport"
        ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID(appid)
    except Exception as e:
        print(f"Failed to set AppUserModelID: {e}")

    root.title("GIS Asset Performance Report Dashboard")
    root.resizable(False, False)

    try:
        root.iconbitmap("assets/tnb_logo.ico")
    except Exception as e:
        print(f"Failed to load window icon: {e}")

    style = ttk.Style(root)
    style.configure("TLabel", font=("Segoe UI", 11))
    style.configure("TButton", font=("Segoe UI", 11, "bold"), padding=6)
    style.configure("TCombobox", font=("Segoe UI", 11), padding=4)

    frame = ttk.Frame(root, padding=(30, 20))
    frame.pack(expand=True, fill='both')

    year_var = tk.StringVar()
    month_var = tk.StringVar()
    selection_frame = ttk.Frame(frame, padding=(10, 10))
    selection_frame.pack()

    ttk.Label(selection_frame, text="📆 Select Report Year:", font=("Segoe UI", 11, "bold")).grid(
        row=0, column=0, sticky="w", pady=(0, 5))
    year_combobox = ttk.Combobox(
        selection_frame, textvariable=year_var, state="readonly", width=12)
    year_combobox['values'] = [str(y) for y in range(2020, 2051)]
    year_combobox.grid(row=1, column=0, pady=(0, 15), sticky="ew")

    ttk.Label(selection_frame, text="📆 Select Report Month:", font=("Segoe UI", 11, "bold")).grid(
        row=2, column=0, sticky="w", pady=(0, 5))
    month_combobox = ttk.Combobox(
        selection_frame, textvariable=month_var, state="readonly", width=18)
    month_combobox['values'] = [
        "January", "February", "March", "April", "May",
        "June", "July", "August", "September", "October",
        "November", "December"
    ]
    month_combobox.grid(row=3, column=0, pady=(0, 20), sticky="ew")

    def submit():
        if year_var.get() == "":
            messagebox.showerror("Error", "Select a year")
            return
        if month_var.get() == "":
            messagebox.showerror("Error", "Select a month")
            return
        root.destroy()

    ttk.Button(frame, text="Generate Report", command=submit).pack(pady=5)

    root.update_idletasks()
    root.lift()
    root.attributes("-topmost", True)
    root.after_idle(root.attributes, "-topmost", False)

    root.update()
    width = max(root.winfo_width(), 460)
    height = root.winfo_height() + 30
    screen_width = root.winfo_screenwidth()
    screen_height = root.winfo_screenheight()
    x = (screen_width // 2) - (width // 2)
    y = (screen_height // 2) - (height // 2)
    root.geometry(f"{width}x{height}+{x}+{y}")

    root.mainloop()
    return int(year_var.get()), month_var.get()


# =========================================================
# Main Flow
# =========================================================

dbf_folder = get_input_folder()
year, month = get_year_month()

with open("config/headers.json", "r", encoding="utf-8") as f:
    headers = json.load(f)["headers"]
with open("config/state_business_area_number_station.json", "r", encoding="utf-8") as f:
    stations_data = json.load(f)

rules_folder = "rules"
counts, group_by_map = calculate_header_counts(rules_folder, dbf_folder)

reports_dir = os.path.join(os.getcwd(), "reports")
os.makedirs(reports_dir, exist_ok=True)
timestamp = time.strftime("%Y%m%d_%H%M%S")
predefined_filename = f"GIS_Asset_Performance_Report_{month}_{year}_{timestamp}.xlsx"
save_path = os.path.join(reports_dir, predefined_filename)

wb = Workbook()
ws = wb.active

max_lines = max(header.count("\n") + 1 for header in headers)
ws.row_dimensions[1].height = max_lines * 15

for col_num, header in enumerate(headers, 1):
    cell = ws.cell(row=1, column=col_num, value=header.replace("\n", " "))
    cell.font = Font(bold=True)
    cell.alignment = Alignment(
        horizontal="center", vertical="center", wrap_text=False)
    col_letter = get_column_letter(col_num)
    ws.column_dimensions[col_letter].width = max(len(header) + 2, 10)

current_row = 2
month_map = {m: i for i, m in enumerate(
    ["January", "February", "March", "April", "May", "June",
     "July", "August", "September", "October", "November", "December"], 1)}

for state, stations in stations_data.items():
    for entry in stations:
        station_name = entry.get("Station", "")
        ba_num_raw = entry.get("Business Area Number", "")
        try:
            ba_num = int(ba_num_raw)
        except (TypeError, ValueError):
            ba_num = None

        for col_num, header in enumerate(headers, 1):
            if header == "Month / Year":
                month_num = month_map.get(month, 1)
                value = datetime.date(year, month_num, 1)
            elif header == "State":
                value = state
            elif "Business Area" in header:
                value = ba_num
            elif header == "Station":
                value = station_name
            else:
                header_data = counts.get(header, {})
                if "_formula" in header_data:
                    formula = header_data["_formula"]
                    for ref in ["Total PE", "Total VCB", "Total Compact Sub"]:
                        ref_val = counts.get(ref, {}).get(
                            _norm_text(station_name), 0)
                        formula = formula.replace(ref, str(ref_val))
                    try:
                        value = float(eval(formula))
                    except Exception:
                        value = 0
                else:
                    group_col = group_by_map.get(header, "OPERATIONA")
                    if _norm_text(group_col) == "BA_NUMBER":
                        value = header_data.get(_norm_text(str(ba_num_raw)), 0)
                    else:
                        value = header_data.get(_norm_text(station_name), 0)
                if isinstance(value, (int, float)):
                    value = round(value)

            cell = ws.cell(row=current_row, column=col_num, value=value)
            cell.alignment = Alignment(
                horizontal="center", vertical="center", wrap_text=False)
            if header == "Month / Year":
                cell.number_format = "MMMM YYYY"
        current_row += 1

ws.freeze_panes = ws["E2"]
wb.save(save_path)
print(f"Excel file created at {save_path}")

try:
    excel = win32.DispatchEx("Excel.Application")
    excel.Visible = False
    workbook = excel.Workbooks.Open(save_path)
    sheet = workbook.Sheets(1)
    sheet.Rows.AutoFit()
    sheet.Columns.AutoFit()
    workbook.Save()
    workbook.Close()
    excel.Quit()
    print("Columns and rows auto-fitted using isolated Excel instance.")
except Exception as e:
    print(f"Excel COM autofit failed: {e}")
