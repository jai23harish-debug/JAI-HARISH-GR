import pandas as pd
import tkinter as tk
from tkinter import ttk, messagebox
import os

# ================= FILE PATH =================
FILE_PATH = r"C:\Users\jaiharish\Documents\MTTT.xls"

# ================= CHECK FILE =================
if not os.path.exists(FILE_PATH):
    messagebox.showerror("File Error", "Excel file not found.\nPlease check the file path.")
    exit()

# ================= LOAD EXCEL =================
excel = pd.ExcelFile(FILE_PATH, engine="xlrd")
sheet_names = excel.sheet_names

# ================= MAIN WINDOW =================
root = tk.Tk()
root.title("Excel Data Viewer")
root.geometry("500x350")
root.resizable(False, False)

# ================= HEADER =================
header = tk.Frame(root, bg="#2c3e50", height=70)
header.pack(fill="x")

tk.Label(
    header,
    text="Excel File Data Viewer",
    fg="white",
    bg="#2c3e50",
    font=("Segoe UI", 18, "bold")
).pack(pady=15)

# ================= BODY =================
body = tk.Frame(root, padx=20, pady=20)
body.pack(fill="both", expand=True)

tk.Label(
    body,
    text="Select an Excel Sheet",
    font=("Segoe UI", 12)
).pack(anchor="w", pady=(0, 5))

sheet_combo = ttk.Combobox(
    body,
    values=sheet_names,
    state="readonly",
    font=("Segoe UI", 11)
)
sheet_combo.pack(fill="x", pady=(0, 15))

# ================= DATA WINDOW =================
def open_data_window(df, sheet_name):
    win = tk.Toplevel(root)
    win.title(f"Sheet Data - {sheet_name}")
    win.geometry("950x450")

    tk.Label(
        win,
        text=f"Sheet Name: {sheet_name}",
        font=("Segoe UI", 14, "bold")
    ).pack(pady=10)

    frame = tk.Frame(win)
    frame.pack(fill="both", expand=True, padx=10, pady=10)

    tree = ttk.Treeview(frame, columns=list(df.columns), show="headings")
    tree.pack(side="left", fill="both", expand=True)

    v_scroll = ttk.Scrollbar(frame, orient="vertical", command=tree.yview)
    v_scroll.pack(side="right", fill="y")

    h_scroll = ttk.Scrollbar(win, orient="horizontal", command=tree.xview)
    h_scroll.pack(fill="x")

    tree.configure(yscrollcommand=v_scroll.set, xscrollcommand=h_scroll.set)

    for col in df.columns:
        tree.heading(col, text=col)
        tree.column(col, width=150, anchor="center")

    for _, row in df.iterrows():
        tree.insert("", "end", values=list(row))

# ================= BUTTON FUNCTIONS =================
def view_selected_sheet():
    sheet = sheet_combo.get()
    if not sheet:
        messagebox.showwarning("Selection Required", "Please select a sheet.")
        return

    df = pd.read_excel(FILE_PATH, sheet_name=sheet, engine="xlrd")
    open_data_window(df, sheet)

def view_all_sheets():
    for sheet in sheet_names:
        df = pd.read_excel(FILE_PATH, sheet_name=sheet, engine="xlrd")
        open_data_window(df, sheet)

# ================= BUTTONS =================
btn_frame = tk.Frame(body)
btn_frame.pack(pady=10)

tk.Button(
    btn_frame,
    text="View Selected Sheet",
    width=22,
    bg="#3498db",
    fg="white",
    font=("Segoe UI", 11),
    command=view_selected_sheet
).grid(row=0, column=0, padx=5)

tk.Button(
    btn_frame,
    text="View All Sheets",
    width=22,
    bg="#2ecc71",
    fg="white",
    font=("Segoe UI", 11),
    command=view_all_sheets
).grid(row=0, column=1, padx=5)

# ================= FOOTER =================
footer = tk.Frame(root)
footer.pack(fill="x")

tk.Label(
    footer,
    text="Tkinter GUI | Excel Sheet Viewer",
    font=("Segoe UI", 9),
    fg="gray"
).pack(pady=5)

# ================= RUN =================
root.mainloop()
