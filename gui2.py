import pandas as pd
import tkinter as tk
from tkinter import ttk, messagebox
import os

# ================= FILE PATH =================
FILE_PATH = r"C:\Users\jaiharish\Documents\MTTT.xls"

# ================= CHECK FILE =================
if not os.path.exists(FILE_PATH):
    messagebox.showerror("Error", "Excel file not found")
    exit()

# ================= LOAD EXCEL =================
excel = pd.ExcelFile(FILE_PATH, engine="xlrd")
sheet_names = excel.sheet_names

# ================= MAIN WINDOW =================
root = tk.Tk()
root.title("Excel Data Viewer")
root.geometry("1100x600")
root.configure(bg="#f4f6f7")

# ================= HEADER =================
header = tk.Frame(root, bg="#1f618d", height=70)
header.pack(fill="x")

tk.Label(
    header,
    text="Excel File Data Viewer",
    bg="#1f618d",
    fg="white",
    font=("Segoe UI", 20, "bold")
).pack(pady=15)

# ================= CONTROL PANEL =================
control = tk.Frame(root, bg="#ecf0f1", padx=15, pady=10)
control.pack(fill="x")

tk.Label(
    control,
    text="Select Sheet:",
    bg="#ecf0f1",
    font=("Segoe UI", 12)
).pack(side="left", padx=(0, 5))

sheet_combo = ttk.Combobox(
    control,
    values=sheet_names,
    state="readonly",
    width=30,
    font=("Segoe UI", 11)
)
sheet_combo.pack(side="left", padx=5)

tk.Button(
    control,
    text="Show Selected Sheet",
    bg="#3498db",
    fg="white",
    font=("Segoe UI", 11),
    command=lambda: show_selected_sheet()
).pack(side="left", padx=10)

tk.Button(
    control,
    text="Show All Sheets",
    bg="#2ecc71",
    fg="white",
    font=("Segoe UI", 11),
    command=lambda: show_all_sheets()
).pack(side="left", padx=5)

# ================= DATA AREA =================
data_frame = tk.Frame(root, bg="white")
data_frame.pack(fill="both", expand=True, padx=15, pady=10)

tree = ttk.Treeview(data_frame, show="headings")
tree.pack(side="left", fill="both", expand=True)

v_scroll = ttk.Scrollbar(data_frame, orient="vertical", command=tree.yview)
v_scroll.pack(side="right", fill="y")

h_scroll = ttk.Scrollbar(root, orient="horizontal", command=tree.xview)
h_scroll.pack(fill="x")

tree.configure(yscrollcommand=v_scroll.set, xscrollcommand=h_scroll.set)

# ================= HELPER FUNCTIONS =================
def clear_table():
    tree.delete(*tree.get_children())

def load_dataframe(df):
    clear_table()
    tree["columns"] = list(df.columns)

    for col in df.columns:
        tree.heading(col, text=col)
        tree.column(col, width=150, anchor="center")

    for _, row in df.iterrows():
        tree.insert("", "end", values=list(row))

# ================= BUTTON ACTIONS =================
def show_selected_sheet():
    sheet = sheet_combo.get()
    if not sheet:
        messagebox.showwarning("Warning", "Please select a sheet")
        return

    df = pd.read_excel(FILE_PATH, sheet_name=sheet, engine="xlrd")
    load_dataframe(df)

def show_all_sheets():
    combined_df = pd.DataFrame()

    for sheet in sheet_names:
        df = pd.read_excel(FILE_PATH, sheet_name=sheet, engine="xlrd")
        df.insert(0, "Sheet", sheet)
        combined_df = pd.concat([combined_df, df], ignore_index=True)

    load_dataframe(combined_df)

# ================= FOOTER =================
footer = tk.Frame(root, bg="#f4f6f7")
footer.pack(fill="x")

tk.Label(
    footer,
    text="Single-Page Tkinter GUI | Excel Viewer",
    bg="#f4f6f7",
    fg="gray",
    font=("Segoe UI", 9)
).pack(pady=5)

# ================= RUN =================
root.mainloop()
