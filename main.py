import sqlite3
import tkinter as tk
from tkinter import ttk, messagebox, filedialog
from datetime import datetime

DB_NAME = "spare_parts.db"
REQUESTED_BY_NAMES = ["Chaminda", "Ilham", "Ishad", "Aboo", "Ratheesh", "Madu","Joy"]

def get_columns(cur, table_name: str):
    cur.execute(f"PRAGMA table_info({table_name})")
    return [row[1] for row in cur.fetchall()]

def init_db():
    conn = sqlite3.connect(DB_NAME)
    cur = conn.cursor()

    cur.execute("""
        CREATE TABLE IF NOT EXISTS requests (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            date TEXT,
            part_number TEXT,
            description TEXT,
            qty INTEGER,
            priority TEXT,
            requested_by TEXT,
            status TEXT,
            customer_name TEXT,
            customer_phone TEXT
        )
    """)

    # Safe upgrades for old DB
    cols = get_columns(cur, "requests")
    if "customer_name" not in cols:
        cur.execute("ALTER TABLE requests ADD COLUMN customer_name TEXT")
    if "customer_phone" not in cols:
        cur.execute("ALTER TABLE requests ADD COLUMN customer_phone TEXT")

    conn.commit()
    conn.close()

def add_request():
    part_no = part_var.get().strip()
    desc = desc_var.get().strip()
    requested_by = by_var.get().strip()
    customer_name = customer_name_var.get().strip()
    customer_phone = customer_phone_var.get().strip()

    if not part_no:
        messagebox.showerror("Error", "Part Number cannot be empty")
        return

    try:
        qty = int(qty_var.get())
    except ValueError:
        messagebox.showerror("Error", "Quantity must be a number")
        return

    conn = sqlite3.connect(DB_NAME)
    cur = conn.cursor()
    cur.execute("""
        INSERT INTO requests (
            date, part_number, description, qty, priority,
            requested_by, status, customer_name, customer_phone
        )
        VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
    """, (
        datetime.now().strftime("%Y-%m-%d"),
        part_no,
        desc,
        qty,
        priority_var.get(),
        requested_by,
        status_var.get(),
        customer_name,
        customer_phone
    ))
    conn.commit()
    conn.close()

    clear_inputs()
    load_requests()

def fetch_rows(filter_text=""):
    conn = sqlite3.connect(DB_NAME)
    cur = conn.cursor()

    if filter_text.strip():
        like = f"%{filter_text.strip()}%"
        cur.execute("""
            SELECT id, date, part_number, description, qty,
                   priority, requested_by, status, customer_name, customer_phone
            FROM requests
            WHERE part_number LIKE ?
               OR description LIKE ?
               OR requested_by LIKE ?
               OR status LIKE ?
               OR customer_name LIKE ?
               OR customer_phone LIKE ?
            ORDER BY id DESC
        """, (like, like, like, like, like, like))
    else:
        cur.execute("""
            SELECT id, date, part_number, description, qty,
                   priority, requested_by, status, customer_name, customer_phone
            FROM requests
            ORDER BY id DESC
        """)

    rows = cur.fetchall()
    conn.close()
    return rows

def load_requests(filter_text=""):
    for row in tree.get_children():
        tree.delete(row)

    rows = fetch_rows(filter_text)
    for r in rows:
        tree.insert("", "end", values=r)

def clear_inputs():
    part_var.set("")
    desc_var.set("")
    qty_var.set("1")
    by_var.set("")
    customer_name_var.set("")
    customer_phone_var.set("")
    priority_var.set("Normal")
    status_var.set("Pending")

def delete_selected():
    selected = tree.selection()
    if not selected:
        messagebox.showwarning("Select", "Please select a row to delete")
        return

    item = tree.item(selected[0])
    req_id = item["values"][0]

    if not messagebox.askyesno("Confirm", "Delete selected request?"):
        return

    conn = sqlite3.connect(DB_NAME)
    cur = conn.cursor()
    cur.execute("DELETE FROM requests WHERE id = ?", (req_id,))
    conn.commit()
    conn.close()

    load_requests(search_var.get())

def search_now():
    load_requests(search_var.get())

def export_to_excel():
    try:
        from openpyxl import Workbook
        from openpyxl.utils import get_column_letter
    except Exception:
        messagebox.showerror("Missing Library", "openpyxl is not installed.\nRun: pip install openpyxl")
        return

    # Export current filtered view (uses Search box)
    filter_text = search_var.get()
    rows = fetch_rows(filter_text)

    if not rows:
        messagebox.showinfo("No Data", "No records to export.")
        return

    default_name = f"SpareParts_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx"
    filepath = filedialog.asksaveasfilename(
        defaultextension=".xlsx",
        initialfile=default_name,
        filetypes=[("Excel Workbook", "*.xlsx")]
    )
    if not filepath:
        return

    headers = ["ID", "Date", "Part Number", "Description", "Qty",
               "Priority", "Requested By", "Status", "Customer Name", "Phone Number"]

    wb = Workbook()
    ws = wb.active
    ws.title = "Requests"

    ws.append(headers)
    for r in rows:
        ws.append(list(r))

    # Make header bold + freeze top row + autofilter
    for cell in ws[1]:
        cell.font = cell.font.copy(bold=True)
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions

    # Auto column width (simple)
    for col_idx, col_name in enumerate(headers, start=1):
        max_len = len(col_name)
        for cell in ws[get_column_letter(col_idx)]:
            if cell.value is not None:
                max_len = max(max_len, len(str(cell.value)))
        ws.column_dimensions[get_column_letter(col_idx)].width = min(max_len + 2, 45)

    try:
        wb.save(filepath)
        messagebox.showinfo("Exported", f"Excel saved:\n{filepath}")
    except Exception as e:
        messagebox.showerror("Export Error", str(e))

# --- UI ---
init_db()

root = tk.Tk()
root.title("Makita Spare Parts Requirements")
root.geometry("1200x650")

frm = ttk.LabelFrame(root, text="New Requirement")
frm.pack(fill="x", padx=10, pady=8)

part_var = tk.StringVar()
desc_var = tk.StringVar()
qty_var = tk.StringVar(value="1")
by_var = tk.StringVar()
customer_name_var = tk.StringVar()
customer_phone_var = tk.StringVar()
priority_var = tk.StringVar(value="Normal")
status_var = tk.StringVar(value="Pending")

ttk.Label(frm, text="Makita Part Number").grid(row=0, column=0, padx=6, pady=4, sticky="w")
ttk.Entry(frm, textvariable=part_var, width=25).grid(row=0, column=1, padx=6, pady=4)

ttk.Label(frm, text="Description").grid(row=0, column=2, padx=6, pady=4, sticky="w")
ttk.Entry(frm, textvariable=desc_var, width=40).grid(row=0, column=3, padx=6, pady=4)

ttk.Label(frm, text="Qty").grid(row=0, column=4, padx=6, pady=4, sticky="w")
ttk.Entry(frm, textvariable=qty_var, width=8).grid(row=0, column=5, padx=6, pady=4)

ttk.Label(frm, text="Priority").grid(row=1, column=0, padx=6, pady=4, sticky="w")
ttk.Combobox(frm, textvariable=priority_var, values=["Low", "Normal", "High", "Urgent"],
             width=15, state="readonly").grid(row=1, column=1, padx=6, pady=4, sticky="w")

ttk.Label(frm, text="Requested By").grid(row=1, column=2, padx=6, pady=4, sticky="w")
ttk.Combobox(frm, textvariable=by_var, values=REQUESTED_BY_NAMES, width=22, state="normal")\
    .grid(row=1, column=3, padx=6, pady=4, sticky="w")

ttk.Label(frm, text="Status").grid(row=1, column=4, padx=6, pady=4, sticky="w")
ttk.Combobox(frm, textvariable=status_var, values=["Pending", "Ordered", "Received", "Cancelled"],
             width=15, state="readonly").grid(row=1, column=5, padx=6, pady=4, sticky="w")

ttk.Label(frm, text="Customer Name").grid(row=2, column=0, padx=6, pady=4, sticky="w")
ttk.Entry(frm, textvariable=customer_name_var, width=25).grid(row=2, column=1, padx=6, pady=4, sticky="w")

ttk.Label(frm, text="Phone Number").grid(row=2, column=2, padx=6, pady=4, sticky="w")
ttk.Entry(frm, textvariable=customer_phone_var, width=22).grid(row=2, column=3, padx=6, pady=4, sticky="w")

ttk.Button(frm, text="Add Requirement", command=add_request).grid(row=2, column=5, padx=6, pady=6, sticky="e")
ttk.Button(frm, text="Clear", command=clear_inputs).grid(row=2, column=4, padx=6, pady=6, sticky="e")

# Search
search_frame = ttk.Frame(root)
search_frame.pack(fill="x", padx=10, pady=6)

search_var = tk.StringVar()
ttk.Label(search_frame, text="Search").pack(side="left")
ttk.Entry(search_frame, textvariable=search_var, width=45).pack(side="left", padx=6)
ttk.Button(search_frame, text="Search", command=search_now).pack(side="left")

# Table
cols = (
    "ID", "Date", "Part Number", "Description", "Qty",
    "Priority", "Requested By", "Status", "Customer Name", "Phone Number"
)
tree = ttk.Treeview(root, columns=cols, show="headings")
tree.pack(fill="both", expand=True, padx=10, pady=6)

for c in cols:
    tree.heading(c, text=c)
    width = 130
    if c == "Description":
        width = 320
    tree.column(c, width=width)

# Buttons
btns = ttk.Frame(root)
btns.pack(fill="x", padx=10, pady=6)

ttk.Button(btns, text="Export to Excel", command=export_to_excel).pack(side="left")
ttk.Button(btns, text="Delete Selected", command=delete_selected).pack(side="right")

load_requests()
root.mainloop()
