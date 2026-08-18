from tkinter import *
from tkinter import messagebox
from datetime import datetime
import sqlite3
from PIL import Image, ImageTk
from reportlab.pdfgen import (canvas)
from tkinter import ttk
from openpyxl import Workbook
import shutil
import matplotlib.pyplot as plt

conn = sqlite3.connect("biryani_master.db")
cursor = conn.cursor()

cursor.execute("""
CREATE TABLE IF NOT EXISTS orders(
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    item TEXT,
    qty INTEGER,
    bill INTEGER,
    status TEXT
)
""")

cursor.execute("""
CREATE TABLE IF NOT EXISTS employees(
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    name TEXT,
    salary INTEGER,
    overtime INTEGER,
    duty_hours INTEGER,
    bonus INTEGER
)
""")

conn.commit()

menu = {
    "Chicken Biryani": 300,
    "Beef Biryani": 350,
    "Mutton Biryani": 500,
    "Special Biryani": 600
}

ADMIN_PASSWORD = "1234"


def create_bill(name, item, qty, bill):
    pdf = canvas.Canvas(f"Bill_{name}.pdf")

    pdf.setTitle("Biryani Master Bill")

    pdf.setFont("Helvetica-Bold", 20)
    pdf.drawString(150, 800, "BIRYANI MASTER")

    pdf.setFont("Helvetica", 12)

    pdf.drawString(50, 760, f"Customer : {name}")
    pdf.drawString(50, 740, f"Item : {item}")
    pdf.drawString(50, 720, f"Quantity : {qty}")
    pdf.drawString(50, 700, f"Total Bill : Rs {bill}")
    pdf.drawString(50, 680, f"Date : {datetime.now().strftime('%d-%m-%Y %I:%M %p')}")

    pdf.save()

    messagebox.showinfo("Success", "PDF Bill Saved Successfully")


def place_order():
    if name_entry.get() == "" or phone_entry.get() == "":
        messagebox.showerror("Error", "Enter Customer Name & Phone")
        return

    qty = qty_entry.get()
    item = item_var.get()

    if not qty.isdigit():
        messagebox.showerror("Error", "Enter valid quantity")
        return

    qty = int(qty)
    bill = menu[item] * qty

    cursor.execute(
        "INSERT INTO orders(item,qty,bill,status) VALUES(?,?,?,?)",
        (item, qty, bill, "Pending")
    )

    conn.commit()
    create_bill(
        name_entry.get(),
        item,
        qty,
        bill
    )

    result.config(
        text=f"""
Customer : {name_entry.get()}

Phone : {phone_entry.get()}

Table : {table_entry.get()}

Order : {order_type.get()}

Item : {item}

Qty : {qty}

Bill : Rs {bill}
"""
    )

    name_entry.delete(0, END)
    phone_entry.delete(0, END)
    table_entry.delete(0, END)
    qty_entry.delete(0, END)


def show_sales():
    cursor.execute("SELECT SUM(bill) FROM orders")
    total = cursor.fetchone()[0]

    if total is None:
        total = 0

    messagebox.showinfo("Sales", f"Total Sales = Rs {total}")


def top_selling():
    cursor.execute("""
        SELECT item, COUNT(*)
        FROM orders
        GROUP BY item
        ORDER BY COUNT(*) DESC
        LIMIT 1
    """)

    row = cursor.fetchone()

    if row:
        messagebox.showinfo(
            "Top Selling Item",
            f"🍛 {row[0]}\n\nTotal Orders : {row[1]}"
        )
    else:
        messagebox.showinfo(
            "Top Selling Item",
            "No Orders Found"
        )


def today_report():
    cursor.execute("SELECT COUNT(*), SUM(bill) FROM orders")

    row = cursor.fetchone()

    total_orders = row[0]
    total_sales = row[1]

    if total_sales is None:
        total_sales = 0

    messagebox.showinfo(
        "Today's Report",
        f"""
📦 Today's Orders : {total_orders}

💰 Today's Sales : Rs {total_sales}
"""
    )


def daily_sales():
    cursor.execute("SELECT COUNT(*), SUM(bill) FROM orders")

    row = cursor.fetchone()

    orders = row[0]

    sales = row[1]

    if sales is None:
        sales = 0

    messagebox.showinfo(
        "Daily Sales Report",
        f"""
Today's Orders : {orders}

Today's Sales : Rs {sales}
"""
    )


def total_customers():
    cursor.execute("SELECT COUNT(*) FROM orders")

    total = cursor.fetchone()[0]

    messagebox.showinfo(
        "Customers",
        f"Total Customers : {total}"
    )


def view_orders():
    win = Toplevel(root)
    win.title("All Orders")
    win.geometry("800x450")

    tree = ttk.Treeview(
        win,
        columns=("ID", "Item", "Qty", "Bill", "Status"),
        show="headings"
    )

    tree.heading("ID", text="ID")
    tree.heading("Item", text="Item")
    tree.heading("Qty", text="Quantity")
    tree.heading("Bill", text="Bill")
    tree.heading("Status", text="Status")

    tree.column("ID", width=60)
    tree.column("Item", width=220)
    tree.column("Qty", width=80)
    tree.column("Bill", width=100)
    tree.column("Status", width=120)

    cursor.execute("SELECT * FROM orders")

    for row in cursor.fetchall():
        tree.insert("", END, values=row)

    tree.pack(fill=BOTH, expand=True, padx=10, pady=10)


def export_orders():
    wb = Workbook()
    ws = wb.active
    ws.title = "Orders"

    ws.append(["ID", "Item", "Quantity", "Bill", "Status"])

    cursor.execute("SELECT * FROM orders")

    for row in cursor.fetchall():
        ws.append(row)

    wb.save("Orders_Report.xlsx")

    messagebox.showinfo(
        "Success",
        "Orders exported successfully!"
    )


def delete_order():
    win = Toplevel(root)
    win.title("Delete Order")
    win.geometry("300x180")

    Label(win, text="Order ID").pack(pady=2)

    oid = Entry(win)
    oid.pack()

    def delete():
        cursor.execute(
            "DELETE FROM orders WHERE id=?",
            (oid.get(),)
        )

        conn.commit()

        messagebox.showinfo(
            "Success",
            "Order Deleted Successfully"
        )

        win.destroy()

    Button(
        win,
        text="Delete",
        bg="red",
        fg="white",
        command=delete
    ).pack(pady=15)


def change_password():
    win = Toplevel(root)
    win.title("Change Password")
    win.geometry("320x250")

    Label(win, text="Old Password").pack(pady=2)
    old = Entry(win, show="*")
    old.pack()

    Label(win, text="New Password").pack(pady=2)
    new = Entry(win, show="*")
    new.pack()

    def change():

        global ADMIN_PASSWORD

        if old.get() == ADMIN_PASSWORD:

            ADMIN_PASSWORD = new.get()

            messagebox.showinfo(
                "Success",
                "Password Changed Successfully"
            )

            win.destroy()

        else:

            messagebox.showerror(
                "Error",
                "Wrong Old Password"
            )

    Button(
        win,
        text="Change Password",
        bg="green",
        fg="white",
        command=change
    ).pack(pady=15)


def sales_graph():
    cursor.execute("""
        SELECT item, SUM(qty)
        FROM orders
        GROUP BY item
    """)

    rows = cursor.fetchall()

    if not rows:
        messagebox.showinfo("Graph", "No Orders Found")
        return

    items = []
    qty = []

    for row in rows:
        items.append(row[0])
        qty.append(row[1])

    plt.figure(figsize=(8, 5))
    plt.bar(items, qty)

    plt.title("Biryani Sales")
    plt.xlabel("Items")
    plt.ylabel("Quantity Sold")

    plt.show()


def backup_database():
    try:

        shutil.copy(
            "biryani_master.db",
            "biryani_master_backup.db"
        )

        messagebox.showinfo(
            "Backup",
            "Database Backup Created Successfully"
        )

    except Exception as e:

        messagebox.showerror(
            "Error",
            str(e)
        )


def view_pending():
    cursor.execute("SELECT * FROM orders WHERE status='Pending'")
    rows = cursor.fetchall()

    if not rows:
        messagebox.showinfo("Pending Orders", "No Pending Orders")
        return

    text = ""

    for r in rows:
        text += f"""
==========================
Order ID : {r[0]}
Item     : {r[1]}
Quantity : {r[2]}
Bill     : Rs {r[3]}
Status   : {r[4]}
==========================
"""

    messagebox.showinfo("Pending Orders", text)


def update_order_status():
    win = Toplevel(root)
    win.title("Update Order Status")
    win.geometry("300x250")

    Label(win, text="Order ID").pack(pady=2)

    oid = Entry(win)
    oid.pack()

    Label(win, text="Status").pack(pady=2)

    status = StringVar(value="Pending")

    OptionMenu(
        win,
        status,
        "Pending",
        "Cooking",
        "Ready",
        "Delivered"
    ).pack(pady=2)

    def update():
        cursor.execute(
            "UPDATE orders SET status=? WHERE id=?",
            (status.get(), oid.get())
        )

        conn.commit()

        messagebox.showinfo(
            "Success",
            "Order Status Updated"
        )

        win.destroy()

    Button(
        win,
        text="Update",
        bg="green",
        fg="white",
        command=update
    ).pack(pady=15)


def search_order():
    win = Toplevel(root)
    win.title("Search Order")
    win.geometry("350x300")

    Label(win, text="Order ID").pack(pady=2)

    oid = Entry(win)
    oid.pack()

    def search():

        cursor.execute(
            "SELECT * FROM orders WHERE id=?",
            (oid.get(),)
        )

        row = cursor.fetchone()

        if row:

            messagebox.showinfo(
                "Order Details",
                f"""
Order ID : {row[0]}

Item : {row[1]}

Quantity : {row[2]}

Bill : Rs {row[3]}

Status : {row[4]}
"""
            )

        else:

            messagebox.showerror(
                "Error",
                "Order Not Found"
            )

    Button(
        win,
        text="Search",
        bg="blue",
        fg="white",
        command=search
    ).pack(pady=15)


def add_employee_window():
    win = Toplevel(root)
    win.title("Add Employee")
    win.geometry("300x320")

    Label(win, text="Name").pack()
    name = Entry(win)
    name.pack()

    Label(win, text="Salary").pack()
    salary = Entry(win)
    salary.pack()

    Label(win, text="Overtime Hours").pack()
    overtime = Entry(win)
    overtime.pack()

    Label(win, text="Duty Hours").pack()
    duty = Entry(win)
    duty.pack()

    def save():
        bonus = int(overtime.get() or 0) * 100

        cursor.execute(
            "INSERT INTO employees(name,salary,overtime,duty_hours,bonus) VALUES(?,?,?,?,?)",
            (name.get(), int(salary.get()), int(overtime.get() or 0), int(duty.get() or 0), bonus)
        )
        conn.commit()
        messagebox.showinfo("Success", "Employee Added")

    Button(win, text="Save Employee", command=save, bg="green", fg="white").pack(pady=10)


def update_employee():
    win = Toplevel(root)
    win.title("Update Employee")
    win.geometry("300x250")

    Label(win, text="Employee ID").pack(pady=2)
    eid = Entry(win)
    eid.pack()

    Label(win, text="New Salary").pack(pady=2)
    salary = Entry(win)
    salary.pack()

    def update():
        cursor.execute(
            "UPDATE employees SET salary=? WHERE id=?",
            (salary.get(), eid.get())
        )
        conn.commit()
        messagebox.showinfo("Success", "Employee Updated")
        win.destroy()

    Button(
        win,
        text="Update",
        bg="green",
        fg="white",
        command=update
    ).pack(pady=10)


def delete_employee():
    win = Toplevel(root)
    win.title("Delete Employee")
    win.geometry("300x180")

    Label(win, text="Employee ID").pack(pady=2)
    eid = Entry(win)
    eid.pack()

    def delete():
        cursor.execute(
            "DELETE FROM employees WHERE id=?",
            (eid.get(),)
        )
        conn.commit()
        messagebox.showinfo("Success", "Employee Deleted")
        win.destroy()

    Button(
        win,
        text="Delete",
        bg="red",
        fg="white",
        command=delete
    ).pack(pady=10)


def search_employee():
    win = Toplevel(root)
    win.title("Search Employee")
    win.geometry("300x250")

    Label(win, text="Employee ID").pack(pady=2)
    eid = Entry(win)
    eid.pack()

    def search():

        cursor.execute(
            "SELECT * FROM employees WHERE id=?",
            (eid.get(),)
        )

        row = cursor.fetchone()

        if row:
            messagebox.showinfo(
                "Employee Details",
                f"""ID : {row[0]}

Name : {row[1]}

Salary : {row[2]}

Overtime : {row[3]}

Duty Hours : {row[4]}

Bonus : {row[5]}"""
            )
        else:
            messagebox.showerror("Error", "Employee Not Found")

    Button(
        win,
        text="Search",
        bg="blue",
        fg="white",
        command=search
    ).pack(pady=10)


def view_employees():
    cursor.execute("SELECT * FROM employees")
    rows = cursor.fetchall()

    text = ""
    for e in rows:
        text += f"\nID:{e[0]}\nName:{e[1]}\nSalary:{e[2]}\nOvertime:{e[3]}\nDuty Hours:{e[4]}\nBonus:{e[5]}\n-----------------\n"

    messagebox.showinfo("Employees", text if text else "No Employees")


def salary_report():
    cursor.execute("SELECT * FROM employees")
    rows = cursor.fetchall()

    text = ""
    for e in rows:
        total = e[2] + (e[3] * 200) + (e[4] * 50) + e[5]
        text += f"{e[1]} : Rs {total}\n"

    messagebox.showinfo("Salary Report", text if text else "No Data")


def go_home(win):
    win.destroy()
    root.deiconify()


def admin_btn(parent, text, command):
    Button(
        parent,
        text=text,
        command=command,
        bg="#ff7f00",
        fg="white",
        font=("Segoe UI", 11, "bold"),
        width=25,
        height=2,
        bd=0,
        cursor="hand2"
    ).pack(pady=8)


def open_admin_panel():
    root.withdraw()

    admin = Toplevel(root)
    admin.title("Admin Dashboard")
    admin.geometry("1200x750")
    admin.minsize(1000, 650)
    admin.configure(bg="#eef2f5")

    # ================= HEADER =================

    header = Frame(admin, bg="#2c3e50", height=105)
    header.pack(fill=X)
    header.pack_propagate(False)

    Label(
        header,
        text="👨‍💼  ADMIN DASHBOARD",
        bg="#2c3e50",
        fg="white",
        font=("Segoe UI", 25, "bold")
    ).pack(side=LEFT, padx=35, pady=25)

    Label(
        header,
        text=datetime.now().strftime("%d-%m-%Y"),
        bg="#2c3e50",
        fg="#ffd21f",
        font=("Segoe UI", 13, "bold")
    ).pack(side=RIGHT, padx=35)

    # ================= MAIN =================

    main = Frame(admin, bg="#eef2f5")
    main.pack(fill=BOTH, expand=True, padx=18, pady=15)

    # ================= STAT CARDS =================

    stats = Frame(main, bg="#eef2f5")
    stats.pack(fill=X, pady=(0, 15))

    cursor.execute("SELECT COUNT(*) FROM orders")
    total_orders = cursor.fetchone()[0]

    cursor.execute("SELECT SUM(bill) FROM orders")
    total_sales = cursor.fetchone()[0]

    if total_sales is None:
        total_sales = 0

    cursor.execute("SELECT COUNT(*) FROM employees")
    total_employees = cursor.fetchone()[0]

    def stat_card(parent, title, value, icon, color):

        card = Frame(
            parent,
            bg=color,
            height=100
        )

        card.pack(
            side=LEFT,
            fill=BOTH,
            expand=True,
            padx=6
        )

        card.pack_propagate(False)

        Label(
            card,
            text=f"{icon}  {title}",
            bg=color,
            fg="white",
            font=("Segoe UI", 12, "bold")
        ).pack(pady=(13, 2))

        Label(
            card,
            text=str(value),
            bg=color,
            fg="white",
            font=("Segoe UI", 21, "bold")
        ).pack()

    stat_card(
        stats,
        "ORDERS",
        total_orders,
        "📦",
        "#27ae60"
    )

    stat_card(
        stats,
        "TOTAL SALES",
        f"Rs {total_sales}",
        "💰",
        "#2980b9"
    )

    stat_card(
        stats,
        "STAFF",
        total_employees,
        "👥",
        "#e67e22"
    )

    # ================= TITLE =================

    Label(
        main,
        text="⚙  MANAGEMENT CONTROLS",
        bg="#eef2f5",
        fg="#2c3e50",
        font=("Segoe UI", 18, "bold")
    ).pack(pady=(3, 10))

    # ================= BUTTON AREA =================

    controls = Frame(
        main,
        bg="white",
        bd=2,
        relief=RIDGE
    )

    controls.pack(
        fill=BOTH,
        expand=True
    )

    for col in range(3):
        controls.columnconfigure(
            col,
            weight=1
        )

    for row in range(6):
        controls.rowconfigure(
            row,
            weight=1
        )

    def admin_button(text, command, row, col):

        button = Button(
            controls,
            text=text,
            command=command,
            bg="#ff7f00",
            fg="white",
            activebackground="#e66f00",
            activeforeground="white",
            font=("Segoe UI", 11, "bold"),
            bd=0,
            relief=FLAT,
            cursor="hand2"
        )

        button.grid(
            row=row,
            column=col,
            sticky="nsew",
            padx=8,
            pady=7
        )

        def hover_in(event):
            button.config(bg="#e66f00")

        def hover_out(event):
            button.config(bg="#ff7f00")

        button.bind("<Enter>", hover_in)
        button.bind("<Leave>", hover_out)

    # ================= ROW 1 =================

    admin_button(
        "📦  View Orders",
        view_orders,
        0,
        0
    )

    admin_button(
        "🔍  Search Order",
        search_order,
        0,
        1
    )

    admin_button(
        "⏳  Pending Orders",
        view_pending,
        0,
        2
    )

    # ================= ROW 2 =================

    admin_button(
        "🚚  Update Status",
        update_order_status,
        1,
        0
    )

    admin_button(
        "💰  Total Sales",
        show_sales,
        1,
        1
    )

    admin_button(
        "🏆  Top Selling",
        top_selling,
        1,
        2
    )

    # ================= ROW 3 =================

    admin_button(
        "📅  Today's Report",
        today_report,
        2,
        0
    )

    admin_button(
        "📊  Daily Sales",
        daily_sales,
        2,
        1
    )

    admin_button(
        "👥  Customers",
        total_customers,
        2,
        2
    )

    # ================= ROW 4 =================

    admin_button(
        "👤  Add Employee",
        add_employee_window,
        3,
        0
    )

    admin_button(
        "👥  View Employees",
        view_employees,
        3,
        1
    )

    admin_button(
        "📊  Salary Report",
        salary_report,
        3,
        2
    )

    # ================= ROW 5 =================

    admin_button(
        "✏️  Update Employee",
        update_employee,
        4,
        0
    )

    admin_button(
        "🗑️  Delete Employee",
        delete_employee,
        4,
        1
    )

    admin_button(
        "🔍  Search Employee",
        search_employee,
        4,
        2
    )

    # ================= ROW 6 =================

    admin_button(
        "🔑  Change Password",
        change_password,
        5,
        0
    )

    admin_button(
        "📤  Export Orders",
        export_orders,
        5,
        1
    )

    admin_button(
        "📈  Sales Graph",
        sales_graph,
        5,
        2
    )

    # ================= BACK HOME =================

    Button(
        admin,
        text="🏠  BACK TO HOME",
        bg="#2c3e50",
        fg="white",
        activebackground="#1f2d3d",
        activeforeground="white",
        font=("Segoe UI", 12, "bold"),
        bd=0,
        cursor="hand2",
        width=25,
        height=2,
        command=lambda: go_home(admin)
    ).pack(pady=12)


def open_admin_login():
    login = Toplevel(root)
    login.title("Admin Login")
    login.geometry("250x150")

    Label(login, text="Password").pack(pady=2)

    pwd = Entry(login, show="*")
    pwd.pack()

    def check():
        if pwd.get() == ADMIN_PASSWORD:
            login.destroy()
            open_admin_panel()
        else:
            messagebox.showerror("Error", "Wrong Password")

    Button(login, text="Login", command=check).pack(pady=10)


def update_clock():
    clock.config(text=datetime.now().strftime("%d-%m-%Y %I:%M:%S %p"))
    root.after(1000, update_clock)


root = Tk()
root.title("Biryani Master Management System")

# Home screen size
root.geometry("1200x800")
root.minsize(1100, 750)

root.configure(bg="#fff8f0")
Label(
    root,
    text="🍛 BIRYANI MASTER MANAGEMENT SYSTEM",
    bg="#ff7f00",
    fg="white",
    font=("Segoe UI", 22, "bold"),
    pady=18
).pack(fill=X)

Label(
    root,
    text="Restaurant Management Software",
    bg="#fff8f0",
    fg="#555",
    font=("Segoe UI", 11, "italic")
).pack(pady=2)

clock = Label(root, bg="#fff8f0", font=("Segoe UI", 11, "bold"))
clock.pack(pady=2)
update_clock()

# ================= TOP BAR =================

topbar = Frame(root, bg="#fff8f0")
topbar.pack(fill=X, padx=20, pady=5)

Button(
    topbar,
    text="🔐 ADMIN PANEL",
    command=open_admin_login,
    bg="#343a40",
    fg="white",
    font=("Segoe UI", 11, "bold"),
    width=18,
    height=2,
    cursor="hand2"
).pack(side=RIGHT)

# =======================
# MAIN BODY
# =======================

body = Frame(
    root,
    bg="#fff8f0"
)

body.pack(
    fill=BOTH,
    expand=True,
    padx=20,
    pady=(5, 5)
)


# =======================
# =======================
# LEFT PANEL - CUSTOMER
# =======================

left = Frame(
    body,
    bg="white",
    bd=3,
    relief=RIDGE
)

left.pack(
    side=LEFT,
    fill=BOTH,
    expand=True,
    padx=(0, 10)
)

# Heading
Label(
    left,
    text="👤 CUSTOMER MODE",
    bg="white",
    fg="#d35400",
    font=("Segoe UI", 17, "bold")
).pack(pady=(12, 2))

Label(
    left,
    text="Place Biryani Orders",
    bg="white",
    fg="gray",
    font=("Segoe UI", 10)
).pack(pady=(0, 15))


# =======================
# FORM FRAME
# =======================

form = Frame(left, bg="white")
form.pack(fill=X, padx=35)


# Customer Name
Label(
    form,
    text="Customer Name",
    bg="white",
    font=("Segoe UI", 10, "bold"),
    width=16,
    anchor="w"
).grid(row=0, column=0, pady=7, sticky="w")

name_entry = Entry(
    form,
    font=("Segoe UI", 11),
    width=30
)

name_entry.grid(
    row=0,
    column=1,
    padx=10,
    pady=7,
    sticky="w"
)


# Phone Number
Label(
    form,
    text="Phone Number",
    bg="white",
    font=("Segoe UI", 10, "bold"),
    width=16,
    anchor="w"
).grid(row=1, column=0, pady=7, sticky="w")

phone_entry = Entry(
    form,
    font=("Segoe UI", 11),
    width=30
)

phone_entry.grid(
    row=1,
    column=1,
    padx=10,
    pady=7,
    sticky="w"
)


# Table Number
Label(
    form,
    text="Table Number",
    bg="white",
    font=("Segoe UI", 10, "bold"),
    width=16,
    anchor="w"
).grid(row=2, column=0, pady=7, sticky="w")

table_entry = Entry(
    form,
    font=("Segoe UI", 11),
    width=30
)

table_entry.grid(
    row=2,
    column=1,
    padx=10,
    pady=7,
    sticky="w"
)


# Order Type
Label(
    form,
    text="Order Type",
    bg="white",
    font=("Segoe UI", 10, "bold"),
    width=16,
    anchor="w"
).grid(row=3, column=0, pady=7, sticky="w")

order_type = StringVar(value="Dine In")

OptionMenu(
    form,
    order_type,
    "Dine In",
    "Take Away",
    "Delivery"
).grid(
    row=3,
    column=1,
    padx=10,
    pady=7,
    sticky="w"
)


# Select Item
Label(
    form,
    text="Select Item",
    bg="white",
    font=("Segoe UI", 10, "bold"),
    width=16,
    anchor="w"
).grid(row=4, column=0, pady=7, sticky="w")

item_var = StringVar(value="Chicken Biryani")

OptionMenu(
    form,
    item_var,
    *menu.keys()
).grid(
    row=4,
    column=1,
    padx=10,
    pady=7,
    sticky="w"
)


# Quantity
Label(
    form,
    text="Quantity",
    bg="white",
    font=("Segoe UI", 10, "bold"),
    width=16,
    anchor="w"
).grid(row=5, column=0, pady=7, sticky="w")

qty_entry = Entry(
    form,
    font=("Segoe UI", 11),
    width=15
)

qty_entry.grid(
    row=5,
    column=1,
    padx=10,
    pady=7,
    sticky="w"
)


# =======================
# PLACE ORDER BUTTON
# =======================

Button(
    left,
    text="🍛 PLACE ORDER",
    command=place_order,
    bg="#28a745",
    fg="white",
    font=("Segoe UI", 11, "bold"),
    width=20,
    height=1,
    cursor="hand2"
).pack(pady=15)


# Result
result = Label(
    left,
    text="",
    bg="white",
    fg="green",
    font=("Segoe UI", 9, "bold"),
    justify=LEFT
)

result.pack()


# =======================
# RIGHT PANEL - MENU
# =======================

right = Frame(
    body,
    bg="white",
    bd=3,
    relief=RIDGE,
    width=430
)

right.pack(
    side=RIGHT,
    fill=BOTH,
    padx=(10, 0)
)

right.pack_propagate(False)


# Heading

Label(
    right,
    text="🍛 TODAY'S MENU",
    bg="white",
    fg="#d35400",
    font=("Segoe UI", 17, "bold")
).pack(pady=(8, 4))


# Menu Card

menu_card = Frame(
    right,
    bg="#fff8f0",
    bd=1,
    relief=SOLID
)

menu_card.pack(
    fill=X,
    padx=15,
    pady=5
)


items = [
    ("🍗 Chicken Biryani", "Rs 300"),
    ("🥩 Beef Biryani", "Rs 350"),
    ("🍖 Mutton Biryani", "Rs 500"),
    ("👑 Special Biryani", "Rs 600")
]


for item, price in items:

    row = Frame(
        menu_card,
        bg="#fff8f0"
    )

    row.pack(
        fill=X,
        padx=10,
        pady=5
    )

    Label(
        row,
        text=item,
        bg="#fff8f0",
        font=("Segoe UI", 10, "bold")
    ).pack(side=LEFT)

    Label(
        row,
        text=price,
        bg="#fff8f0",
        fg="#ff7f00",
        font=("Segoe UI", 10, "bold")
    ).pack(side=RIGHT)


# =======================
# BIRYANI IMAGE
# =======================

image_area = Frame(
    right,
    bg="white",
    height=190
)

image_area.pack(
    fill=X,
    padx=15,
    pady=7
)

image_area.pack_propagate(False)


try:

    img = Image.open("images/menu.png")

    img = img.resize(
        (260, 170),
        Image.LANCZOS
    )

    menu_photo = ImageTk.PhotoImage(img)

    image_label = Label(
        image_area,
        image=menu_photo,
        bg="white"
    )

    image_label.image = menu_photo

    image_label.pack(
        pady=5
    )

except Exception:

    Label(
        image_area,
        text="🍛",
        bg="white",
        fg="#ff7f00",
        font=("Segoe UI Emoji", 55)
    ).pack(pady=10)


# =======================
# QUALITY TEXT
# =======================

Label(
    right,
    text="⭐⭐⭐⭐⭐ Premium Restaurant Quality",
    bg="white",
    fg="#27ae60",
    font=("Segoe UI", 10, "bold")
).pack(pady=(2, 2))


Label(
    right,
    text="🍽️ Fresh • Hygienic • Delicious",
    bg="white",
    fg="gray",
    font=("Segoe UI", 9, "italic")
).pack(pady=2)

# ================= FOOTER =================

Label(
    root,
    text="Developed by Ahmad Tahir",
    bg="#fff8f0",
    fg="gray"
).pack(side=BOTTOM, pady=10)

root.mainloop()