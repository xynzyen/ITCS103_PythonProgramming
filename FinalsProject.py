
import tkinter as tk
from tkinter import ttk, messagebox
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font
import os

# =========================================
# EXCEL FILE SETUP
# =========================================
PurchaseOrder = "purchase_orders.xlsx"

# Create Excel File Only Once
if not os.path.isfile(PurchaseOrder):

    wb = Workbook()

    ws = wb.active
    ws.title = "Orders"

    headers = [
        "PO Number",
        "Supplier",
        "Order Date",
        "Status",
        "Total Amount"
    ]

    ws.append(headers)

    # Bold Headers
    for cell in ws[1]:
        cell.font = Font(bold=True)

    wb.save(PurchaseOrder)
    wb.close()

# =========================================
# MAIN WINDOW
# =========================================
window = tk.Tk()

window.title("Purchase Order System")
window.geometry("1350x750")
window.configure(bg="#f5f7fb")

# =========================================
# FUNCTIONS
# =========================================
def load_data():

    for row in tree.get_children():
        tree.delete(row)

    wb = load_workbook(PurchaseOrder)
    ws = wb["Orders"]

    for row in ws.iter_rows(min_row=2, values_only=True):

        tree.insert("", tk.END, values=row)

    wb.close()

    update_dashboard()

# =========================================
# DASHBOARD UPDATE
# =========================================
def update_dashboard():

    wb = load_workbook(PurchaseOrder)
    ws = wb["Orders"]

    total_orders = 0
    total_amount = 0
    pending_orders = 0
    completed_orders = 0

    for row in ws.iter_rows(min_row=2, values_only=True):

        total_orders += 1

        try:
            total_amount += float(row[4])
        except:
            pass

        if row[3] == "Pending":
            pending_orders += 1

        if row[3] == "Completed":
            completed_orders += 1

    total_orders_label.config(
        text=str(total_orders)
    )

    total_amount_label.config(
        text=f"₱{total_amount:,.2f}"
    )

    pending_orders_label.config(
        text=str(pending_orders)
    )

    completed_orders_label.config(
        text=str(completed_orders)
    )

    wb.close()

# =========================================
# OPEN EXCEL FILE
# =========================================
def open_excel_file():

    try:
        os.startfile(PurchaseOrder)

    except:
        messagebox.showerror(
            "Error",
            "Could not open Excel file."
        )

# =========================================
# DELETE ORDER
# =========================================
def delete_order():

    selected = tree.selection()

    if not selected:

        messagebox.showwarning(
            "No Selection",
            "Please select an order first."
        )
        return

    item = tree.item(selected[0])

    values = item["values"]

    po_number = values[0]

    confirm = messagebox.askyesno(
        "Delete Order",
        f"Delete {po_number}?"
    )

    if not confirm:
        return

    wb = load_workbook(PurchaseOrder)
    ws = wb["Orders"]

    row_to_delete = None

    for row in range(2, ws.max_row + 1):

        if ws.cell(row, 1).value == po_number:

            row_to_delete = row
            break

    if row_to_delete:

        ws.delete_rows(row_to_delete)

    wb.save(PurchaseOrder)
    wb.close()

    load_data()

    messagebox.showinfo(
        "Deleted",
        "Purchase order deleted successfully."
    )

# =========================================
# EDIT STATUS
# =========================================
def edit_status():

    selected = tree.selection()

    if not selected:

        messagebox.showwarning(
            "No Selection",
            "Please select an order first."
        )
        return

    item = tree.item(selected[0])

    values = item["values"]

    po_number = values[0]

    edit_window = tk.Toplevel(window)

    edit_window.title("Edit Status")
    edit_window.geometry("350x220")
    edit_window.configure(bg="white")
    edit_window.resizable(False, False)

    title = tk.Label(
        edit_window,
        text="Edit Order Status",
        font=("Segoe UI", 16, "bold"),
        bg="white"
    )
    title.pack(pady=20)

    po_label = tk.Label(
        edit_window,
        text=f"PO Number: {po_number}",
        font=("Segoe UI", 11),
        bg="white"
    )
    po_label.pack()

    status_combo = ttk.Combobox(
        edit_window,
        values=[
            "Pending",
            "Approved",
            "Completed",
            "Cancelled"
        ],
        width=25
    )

    status_combo.set(values[3])

    status_combo.pack(
        pady=20,
        ipady=5
    )

    def save_status():

        new_status = status_combo.get()

        wb = load_workbook(PurchaseOrder)
        ws = wb["Orders"]

        for row in ws.iter_rows(min_row=2):

            if row[0].value == po_number:

                row[3].value = new_status
                break

        wb.save(PurchaseOrder)
        wb.close()

        load_data()

        messagebox.showinfo(
            "Success",
            "Status updated successfully."
        )

        edit_window.destroy()

    save_button = tk.Button(
        edit_window,
        text="Save Status",
        bg="#2563eb",
        fg="white",
        font=("Segoe UI", 10, "bold"),
        bd=0,
        padx=20,
        pady=10,
        command=save_status
    )

    save_button.pack()

# =========================================
# NEW PURCHASE ORDER WINDOW
# =========================================
def open_new_order_window():

    new_window = tk.Toplevel(window)

    new_window.title("New Purchase Order")
    new_window.geometry("850x550")
    new_window.configure(bg="white")
    new_window.resizable(False, False)

    # =====================================
    # AUTO ORDER NUMBER
    # =====================================
    wb = load_workbook(PurchaseOrder)
    ws = wb["Orders"]

    last_row = ws.max_row

    if last_row <= 1:

        next_number = 1

    else:

        last_po = ws.cell(last_row, 1).value

        try:
            next_number = int(
                last_po.split("-")[-1]
            ) + 1

        except:
            next_number = 1

    po_number = f"PO-2026-{next_number:04d}"

    wb.close()

    # =====================================
    # TITLE
    # =====================================
    title = tk.Label(
        new_window,
        text="New Purchase Order",
        font=("Segoe UI", 22, "bold"),
        bg="white"
    )

    title.pack(
        anchor="w",
        padx=30,
        pady=20
    )

    # =====================================
    # CONTENT FRAME
    # =====================================
    content_frame = tk.Frame(
        new_window,
        bg="white"
    )

    content_frame.pack(
        fill="both",
        expand=True,
        padx=30
    )

    # =====================================
    # FORM FRAME
    # =====================================
    form_frame = tk.Frame(
        content_frame,
        bg="white"
    )

    form_frame.pack(
        side="left",
        fill="both",
        expand=True
    )

    # Supplier
    tk.Label(
        form_frame,
        text="Supplier *",
        font=("Segoe UI", 11, "bold"),
        bg="white"
    ).pack(anchor="w")

    supplier_entry = ttk.Entry(
        form_frame,
        width=40
    )

    supplier_entry.pack(
        ipady=8,
        pady=(5, 15)
    )

    # Order Date
    tk.Label(
        form_frame,
        text="Order Date *",
        font=("Segoe UI", 11, "bold"),
        bg="white"
    ).pack(anchor="w")

    date_entry = ttk.Entry(
        form_frame,
        width=40
    )

    date_entry.insert(0, "mm/dd/yyyy")

    date_entry.pack(
        ipady=8,
        pady=(5, 15)
    )

    # Status
    tk.Label(
        form_frame,
        text="Status *",
        font=("Segoe UI", 11, "bold"),
        bg="white"
    ).pack(anchor="w")

    status_combo = ttk.Combobox(
        form_frame,
        values=[
            "Pending",
            "Approved",
            "Completed",
            "Cancelled"
        ],
        width=37
    )

    status_combo.pack(
        ipady=8,
        pady=(5, 15)
    )

    # Subtotal
    tk.Label(
        form_frame,
        text="Sub Total *",
        font=("Segoe UI", 11, "bold"),
        bg="white"
    ).pack(anchor="w")

    subtotal_entry = ttk.Entry(
        form_frame,
        width=40
    )

    subtotal_entry.pack(
        ipady=8,
        pady=(5, 15)
    )

    # Shipping
    tk.Label(
        form_frame,
        text="Shipping *",
        font=("Segoe UI", 11, "bold"),
        bg="white"
    ).pack(anchor="w")

    shipping_entry = ttk.Entry(
        form_frame,
        width=40
    )

    shipping_entry.pack(
        ipady=8,
        pady=(5, 15)
    )

    # =====================================
    # SUMMARY FRAME
    # =====================================
    summary_frame = tk.Frame(
        content_frame,
        bg="#f8fafc",
        width=250
    )

    summary_frame.pack(
        side="right",
        fill="y"
    )

    summary_frame.pack_propagate(False)

    tk.Label(
        summary_frame,
        text="Order Summary",
        font=("Segoe UI", 16, "bold"),
        bg="#f8fafc"
    ).pack(
        anchor="w",
        padx=20,
        pady=20
    )

    tk.Label(
        summary_frame,
        text=po_number,
        font=("Segoe UI", 18, "bold"),
        fg="#2563eb",
        bg="#f8fafc"
    ).pack(
        anchor="w",
        padx=20,
        pady=10
    )

    subtotal_summary = tk.Label(
        summary_frame,
        text="Sub Total: ₱0.00",
        font=("Segoe UI", 11),
        bg="#f8fafc"
    )

    subtotal_summary.pack(
        anchor="w",
        padx=20,
        pady=10
    )

    shipping_summary = tk.Label(
        summary_frame,
        text="Shipping: ₱0.00",
        font=("Segoe UI", 11),
        bg="#f8fafc"
    )

    shipping_summary.pack(
        anchor="w",
        padx=20,
        pady=10
    )

    total_summary = tk.Label(
        summary_frame,
        text="Total Amount: ₱0.00",
        font=("Segoe UI", 13, "bold"),
        fg="#2563eb",
        bg="#f8fafc"
    )

    total_summary.pack(
        anchor="w",
        padx=20,
        pady=20
    )

    # =====================================
    # AUTO TOTAL
    # =====================================
    def update_total(event=None):

        try:
            subtotal = float(subtotal_entry.get())
        except:
            subtotal = 0

        try:
            shipping = float(shipping_entry.get())
        except:
            shipping = 0

        total = subtotal + shipping

        subtotal_summary.config(
            text=f"Sub Total: ₱{subtotal:,.2f}"
        )

        shipping_summary.config(
            text=f"Shipping: ₱{shipping:,.2f}"
        )

        total_summary.config(
            text=f"Total Amount: ₱{total:,.2f}"
        )

    subtotal_entry.bind(
        "<KeyRelease>",
        update_total
    )

    shipping_entry.bind(
        "<KeyRelease>",
        update_total
    )

    # =====================================
    # SAVE ORDER
    # =====================================
    def save_order():

        supplier = supplier_entry.get()
        order_date = date_entry.get()
        status = status_combo.get()

        try:
            subtotal = float(subtotal_entry.get())
        except:
            subtotal = 0

        try:
            shipping = float(shipping_entry.get())
        except:
            shipping = 0

        total_amount = subtotal + shipping

        if (
            supplier == "" or
            order_date == "" or
            status == ""
        ):

            messagebox.showwarning(
                "Missing Data",
                "Please complete all fields."
            )

            return

        wb = load_workbook(PurchaseOrder)
        ws = wb["Orders"]

        ws.append([
            po_number,
            supplier,
            order_date,
            status,
            total_amount
        ])

        wb.save(PurchaseOrder)
        wb.close()

        load_data()

        messagebox.showinfo(
            "Success",
            "Purchase order saved successfully."
        )

        new_window.destroy()

    # =====================================
    # BUTTON FRAME
    # =====================================
    button_frame = tk.Frame(
        new_window,
        bg="white"
    )

    button_frame.pack(
        fill="x",
        pady=20
    )

    cancel_button = tk.Button(
        button_frame,
        text="Cancel",
        bg="#e5e7eb",
        fg="black",
        font=("Segoe UI", 10),
        bd=0,
        padx=20,
        pady=10,
        command=new_window.destroy
    )

    cancel_button.pack(
        side="right",
        padx=10
    )

    save_button = tk.Button(
        button_frame,
        text="Save Purchase Order",
        bg="#2563eb",
        fg="white",
        font=("Segoe UI", 10, "bold"),
        bd=0,
        padx=20,
        pady=10,
        command=save_order
    )

    save_button.pack(side="right")

# =========================================
# TITLE
# =========================================
title = tk.Label(
    window,
    text="Purchase Orders",
    font=("Segoe UI", 28, "bold"),
    bg="#f5f7fb"
)

title.pack(
    anchor="w",
    padx=40,
    pady=25
)

# =========================================
# DASHBOARD CARDS
# =========================================
cards_frame = tk.Frame(
    window,
    bg="#f5f7fb"
)

cards_frame.pack(
    fill="x",
    padx=30
)

def create_card(title_text, value_text):

    card = tk.Frame(
        cards_frame,
        bg="white",
        width=260,
        height=110
    )

    card.pack(
        side="left",
        padx=10
    )

    card.pack_propagate(False)

    tk.Label(
        card,
        text=title_text,
        font=("Segoe UI", 11),
        bg="white"
    ).pack(
        anchor="w",
        padx=20,
        pady=(20, 5)
    )

    value = tk.Label(
        card,
        text=value_text,
        font=("Segoe UI", 20, "bold"),
        bg="white"
    )

    value.pack(
        anchor="w",
        padx=20
    )

    return value

total_orders_label = create_card(
    "Total Orders",
    "0"
)

total_amount_label = create_card(
    "Total Amount",
    "₱0.00"
)

pending_orders_label = create_card(
    "Pending Orders",
    "0"
)

completed_orders_label = create_card(
    "Completed Orders",
    "0"
)

# =========================================
# TOP BUTTONS
# =========================================
top_frame = tk.Frame(
    window,
    bg="#f5f7fb"
)

top_frame.pack(
    fill="x",
    padx=40,
    pady=20
)

new_button = tk.Button(
    top_frame,
    text="+ New Purchase Order",
    bg="#2563eb",
    fg="white",
    font=("Segoe UI", 10, "bold"),
    bd=0,
    padx=20,
    pady=10,
    command=open_new_order_window
)

new_button.pack(side="right", padx=10)

excel_button = tk.Button(
    top_frame,
    text="Open Excel File",
    bg="#10b981",
    fg="white",
    font=("Segoe UI", 10, "bold"),
    bd=0,
    padx=20,
    pady=10,
    command=open_excel_file
)

excel_button.pack(side="right", padx=10)

edit_button = tk.Button(
    top_frame,
    text="Edit Status",
    bg="#f59e0b",
    fg="white",
    font=("Segoe UI", 10, "bold"),
    bd=0,
    padx=20,
    pady=10,
    command=edit_status
)

edit_button.pack(side="right", padx=10)

delete_button = tk.Button(
    top_frame,
    text="Delete Order",
    bg="#ef4444",
    fg="white",
    font=("Segoe UI", 10, "bold"),
    bd=0,
    padx=20,
    pady=10,
    command=delete_order
)

delete_button.pack(side="right", padx=10)

# =========================================
# TABLE FRAME
# =========================================
table_frame = tk.Frame(
    window,
    bg="white"
)

table_frame.pack(
    fill="both",
    expand=True,
    padx=40,
    pady=10
)

# =========================================
# TABLE
# =========================================
columns = (
    "PO Number",
    "Supplier",
    "Order Date",
    "Status",
    "Total Amount"
)

tree = ttk.Treeview(
    table_frame,
    columns=columns,
    show="headings",
    height=18
)

for col in columns:

    tree.heading(col, text=col)

    tree.column(
        col,
        width=240
    )

tree.pack(
    fill="both",
    expand=True,
    padx=20,
    pady=20
)

# =========================================
# STYLE
# =========================================
style = ttk.Style()

style.theme_use("clam")

style.configure(
    "Treeview",
    background="white",
    foreground="black",
    rowheight=35,
    fieldbackground="white",
    font=("Segoe UI", 10)
)

style.configure(
    "Treeview.Heading",
    font=("Segoe UI", 10, "bold"),
    background="#e5e7eb",
    foreground="black"
)

load_data()
window.mainloop()
