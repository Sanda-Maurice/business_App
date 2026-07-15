import tkinter as tk
from tkinter import ttk, messagebox
import json, os
from datetime import datetime, timedelta
from openpyxl import Workbook
from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg
from matplotlib.figure import Figure
from reportlab.lib.pagesizes import A5
from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer
from reportlab.lib import colors
from reportlab.lib.styles import getSampleStyleSheet

# ================= FILE NAMES =================
SALES_FILE = "sales_data.json"
STOCK_FILE = "stock_data.json"
REPORT_FOLDER = os.path.join(os.path.expanduser("~"), "Desktop", "SalesReports")
os.makedirs(REPORT_FOLDER, exist_ok=True)

# ================= LOGIN SYSTEM =================
def login():
    if username_entry.get() == "admin" and password_entry.get() == "1234":
        login_window.destroy()
        open_main_app()
    else:
        messagebox.showerror("Login Failed", "Wrong credentials")

login_window = tk.Tk()
login_window.title("Login - Exy Business Tools")
login_window.geometry("300x200")
login_window.protocol("WM_DELETE_WINDOW", lambda: exit())

tk.Label(login_window, text="Login", font=("Arial", 16)).pack(pady=10)
tk.Label(login_window, text="Username").pack()
username_entry = tk.Entry(login_window)
username_entry.pack()
tk.Label(login_window, text="Password").pack()
password_entry = tk.Entry(login_window, show="*")
password_entry.pack()
tk.Button(login_window, text="Login", command=login).pack(pady=10)

# ================= MAIN APP =================
def open_main_app():
    # ---------------- LOAD DATA ----------------
    if os.path.exists(SALES_FILE):
        with open(SALES_FILE, "r") as f:
            sales_data = json.load(f)
    else:
        sales_data = []

    if os.path.exists(STOCK_FILE):
        with open(STOCK_FILE, "r") as f:
            stock_data = json.load(f)
    else:
        stock_data = []

    # ---------- HELPER FUNCTIONS ----------------
    def save_sales():
        with open(SALES_FILE, "w") as f:
            json.dump(sales_data, f)

    def save_stock():
        with open(STOCK_FILE, "w") as f:
            json.dump(stock_data, f)

    # ================= STOCK WINDOW =================
    def load_stock_window(tree, filter_query=""):
        tree.delete(*tree.get_children())
        for item in stock_data:
            if filter_query.lower() in item["item"].strip().lower():
                total_value = item["qty"] * item["cost"]
                tree.insert("", "end", values=(item["item"], item["qty"], item["cost"], item["sell"], total_value))

    def clear_stock_entries(item_e, qty_e, cost_e, sell_e):
        item_e.delete(0, tk.END)
        qty_e.delete(0, tk.END)
        cost_e.delete(0, tk.END)
        sell_e.delete(0, tk.END)

    def add_stock_window(item_e, qty_e, cost_e, sell_e, tree):
        name = item_e.get().strip()
        try:
            qty = int(qty_e.get())
            cost = int(cost_e.get())
            sell = int(sell_e.get())
        except:
            messagebox.showerror("Error", "Invalid input")
            return
        for item in stock_data:
            if item["item"].strip().lower() == name.lower():
                item["qty"] += qty
                item["cost"] = cost
                item["sell"] = sell
                save_stock()
                load_stock_window(tree)
                clear_stock_entries(item_e, qty_e, cost_e, sell_e)
                return
        stock_data.append({"item": name, "qty": qty, "cost": cost, "sell": sell})
        save_stock()
        load_stock_window(tree)
        clear_stock_entries(item_e, qty_e, cost_e, sell_e)

    def edit_stock_window(item_e, qty_e, cost_e, sell_e, tree):
        selected = tree.selection()
        if not selected:
            return
        index = tree.index(selected[0])
        record = stock_data[index]
        item_e.delete(0, tk.END)
        item_e.insert(0, record["item"])
        qty_e.delete(0, tk.END)
        qty_e.insert(0, record["qty"])
        cost_e.delete(0, tk.END)
        cost_e.insert(0, record["cost"])
        sell_e.delete(0, tk.END)
        sell_e.insert(0, record["sell"])
        tree.delete(selected)
        stock_data.pop(index)
        save_stock()

    def delete_stock_window(tree):
        selected = tree.selection()
        if not selected:
            return
        index = tree.index(selected[0])
        tree.delete(selected)
        stock_data.pop(index)
        save_stock()

    def open_stock_window():
        stock_win = tk.Toplevel()
        stock_win.title("Stock Management")
        stock_win.geometry("700x450")
        stock_win.configure(bg="#eef2f3")

        tk.Label(stock_win, text="Stock Management", font=("Arial", 16, "bold"), bg="#eef2f3").pack(pady=5)

        # --- Search Frame ---
        search_frame = tk.Frame(stock_win, bg="#eef2f3")
        search_frame.pack(pady=5)
        tk.Label(search_frame, text="Search Item:", bg="#eef2f3").grid(row=0, column=0)
        search_entry = tk.Entry(search_frame)
        search_entry.grid(row=0, column=1, padx=5)
        def search_stock():
            load_stock_window(stock_tree, search_entry.get())
        def clear_search():
            search_entry.delete(0, tk.END)
            load_stock_window(stock_tree)
        tk.Button(search_frame, text="Search", bg="#3498db", fg="white", command=search_stock).grid(row=0, column=2, padx=5)
        tk.Button(search_frame, text="Clear", bg="#95a5a6", fg="white", command=clear_search).grid(row=0, column=3, padx=5)

        # --- Entry Frame for Add/Edit ---
        entry_frame = tk.Frame(stock_win, bg="#eef2f3")
        entry_frame.pack(pady=5)
        tk.Label(entry_frame, text="Item", bg="#eef2f3").grid(row=0, column=0)
        tk.Label(entry_frame, text="Qty", bg="#eef2f3").grid(row=0, column=1)
        tk.Label(entry_frame, text="Cost", bg="#eef2f3").grid(row=0, column=2)
        tk.Label(entry_frame, text="Selling", bg="#eef2f3").grid(row=0, column=3)

        item_e = tk.Entry(entry_frame); item_e.grid(row=1, column=0)
        qty_e = tk.Entry(entry_frame); qty_e.grid(row=1, column=1)
        cost_e = tk.Entry(entry_frame); cost_e.grid(row=1, column=2)
        sell_e = tk.Entry(entry_frame); sell_e.grid(row=1, column=3)

        # --- Buttons ---
        btn_frame2 = tk.Frame(stock_win, bg="#eef2f3")
        btn_frame2.pack(pady=5)
        tk.Button(btn_frame2, text="Add", bg="#2ecc71", fg="white",
                  command=lambda: add_stock_window(item_e, qty_e, cost_e, sell_e, stock_tree)).grid(row=0, column=0, padx=5)
        tk.Button(btn_frame2, text="Edit", bg="#f39c12", fg="white",
                  command=lambda: edit_stock_window(item_e, qty_e, cost_e, sell_e, stock_tree)).grid(row=0, column=1, padx=5)
        tk.Button(btn_frame2, text="Delete", bg="#e74c3c", fg="white",
                  command=lambda: delete_stock_window(stock_tree)).grid(row=0, column=2, padx=5)
        tk.Button(btn_frame2, text="Refresh", bg="#3498db", fg="white",
                  command=lambda: load_stock_window(stock_tree)).grid(row=0, column=3, padx=5)

        # --- Stock Table ---
        columns = ("Item", "Qty", "Cost", "Selling", "Total Value")
        stock_tree = ttk.Treeview(stock_win, columns=columns, show="headings")
        for col in columns:
            stock_tree.heading(col, text=col)
            stock_tree.column(col, anchor="center")
        stock_tree.pack(fill="both", expand=True, pady=10)

        load_stock_window(stock_tree)

    # ================= SALES MANAGEMENT =================
    def add_sale():
        try:
            item_name = item_entry.get().strip()
            qty = int(qty_entry.get())
            cost = int(cost_entry.get())
            sell = int(sell_entry.get())
        except:
            messagebox.showerror("Error", "Invalid input")
            return
        for stock_item in stock_data:
            if stock_item["item"].strip().lower() == item_name.lower():
                if stock_item["qty"] < qty:
                    messagebox.showerror("Error", f"Not enough stock! Available: {stock_item['qty']}")
                    return
                stock_item["qty"] -= qty
                save_stock()
                break
        else:
            messagebox.showerror("Error", f"Item '{item_name}' not found in stock")
            return
        date = datetime.now().strftime("%Y-%m-%d")
        total = qty * sell
        profit = qty * (sell - cost)
        record = [date, item_name, qty, cost, sell, total, profit]
        sales_data.append(record)
        sales_tree.insert("", "end", values=record)
        save_sales()
        clear_sale_fields()

    def clear_sale_fields():
        item_entry.delete(0, tk.END)
        qty_entry.delete(0, tk.END)
        cost_entry.delete(0, tk.END)
        sell_entry.delete(0, tk.END)

    def load_sales(filter_today=False, search_query=""):
        sales_tree.delete(*sales_tree.get_children())
        today = datetime.now().strftime("%Y-%m-%d")
        for row in sales_data:
            if (not filter_today or row[0] == today) and search_query.lower() in row[1].strip().lower():
                sales_tree.insert("", "end", values=row)

    def edit_sale():
        selected = sales_tree.selection()
        if not selected:
            return
        index = sales_tree.index(selected[0])
        record = sales_data[index]
        item_entry.insert(0, record[1])
        qty_entry.insert(0, record[2])
        cost_entry.insert(0, record[3])
        sell_entry.insert(0, record[4])
        for stock_item in stock_data:
            if stock_item["item"].strip().lower() == record[1].strip().lower():
                stock_item["qty"] += record[2]
        save_stock()
        sales_tree.delete(selected)
        sales_data.pop(index)
        save_sales()

    def delete_sale():
        selected = sales_tree.selection()
        if not selected:
            return
        index = sales_tree.index(selected[0])
        record = sales_data[index]
        for stock_item in stock_data:
            if stock_item["item"].strip().lower() == record[1].strip().lower():
                stock_item["qty"] += record[2]
        save_stock()
        sales_tree.delete(selected)
        sales_data.pop(index)
        save_sales()

    def show_summary():
        total_sales = sum(row[5] for row in sales_data)
        total_profit = sum(row[6] for row in sales_data)
        status_label.config(
            text=f"Total Sales: {total_sales} | Total Profit: {total_profit}",
            fg="green"
        )

    def export_excel():
        file_path = os.path.join(REPORT_FOLDER, f"sales_report_{datetime.now().strftime('%Y-%m-%d')}.xlsx")
        wb = Workbook()
        ws = wb.active
        ws.append(["Date", "Item", "Qty", "Cost", "Selling", "Total", "Profit"])
        for row in sales_data:
            ws.append(row)
        wb.save(file_path)
        messagebox.showinfo("Success", f"Exported to {file_path}")

    # ================= DASHBOARD =================
    def open_dashboard():
        dash = tk.Toplevel()
        dash.title("Dashboard")
        dash.geometry("800x500")
        dash.configure(bg="#eef2f3")

        tk.Label(dash, text="Sales Dashboard", font=("Arial", 16, "bold"), bg="#eef2f3").pack(pady=5)

        total_sales = sum(row[5] for row in sales_data)
        total_profit = sum(row[6] for row in sales_data)
        tk.Label(dash, text=f"Total Sales: {total_sales}", bg="#eef2f3", font=("Arial", 12)).pack()
        tk.Label(dash, text=f"Total Profit: {total_profit}", bg="#eef2f3", font=("Arial", 12)).pack()

        daily_sales = {}
        for i in range(7):
            day = (datetime.now() - timedelta(days=i)).strftime("%Y-%m-%d")
            daily_sales[day] = sum(row[5] for row in sales_data if row[0] == day)
        fig = Figure(figsize=(6,2.5))  # reduced height
        ax = fig.add_subplot(111)
        days = list(daily_sales.keys())[::-1]
        values = [daily_sales[d] for d in days]
        ax.bar(days, values, color="#3498db")
        ax.set_title("Sales Last 7 Days", fontsize=10)
        ax.set_ylabel("Total Sales", fontsize=9)
        ax.set_xticks(range(len(days)))
        ax.set_xticklabels(days, rotation=45, ha='right', fontsize=8)
        fig.tight_layout()

        canvas = FigureCanvasTkAgg(fig, master=dash)
        canvas.draw()
        canvas.get_tk_widget().pack(fill="both", expand=True, pady=10)

    # ================= PRODUCT STATISTICS =================
    
    def make_receipt():
        selected = sales_tree.selection()
        if not selected:
            messagebox.showerror("Error", "Select at least one sale")
            return

        receipt_data = []
        total_amount = 0

        for item in selected:
            values = sales_tree.item(item)["values"]
            # values = [Date, Item, Qty, Cost, Selling, Total, Profit]
            receipt_data.append([values[1], values[2], values[4], values[5]])
            total_amount += values[5]

        receipt_folder = os.path.join(os.path.expanduser("~"), "Desktop", "Receipts")
        os.makedirs(receipt_folder, exist_ok=True)

        file_path = os.path.join(
            receipt_folder,
            f"Receipt_{datetime.now().strftime('%Y%m%d_%H%M%S')}.pdf"
        )

        doc = SimpleDocTemplate(file_path, pagesize=A5)
        styles = getSampleStyleSheet()
        elements = []

        elements.append(Paragraph("<b><font size=16>EXY BUSINESS TOOLS</font></b>", styles["Title"]))
        elements.append(Spacer(1, 10))
        elements.append(Paragraph(f"Date: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}", styles["Normal"]))
        elements.append(Spacer(1, 10))

        table_data = [["Item", "Qty", "Price", "Total"]] + receipt_data

        table = Table(table_data, colWidths=[100, 40, 50, 50])
        table.setStyle(TableStyle([
            ('BACKGROUND', (0,0), (-1,0), colors.black),
            ('TEXTCOLOR', (0,0), (-1,0), colors.white),
            ('ALIGN', (0,0), (-1,-1), 'CENTER'),
            ('GRID', (0,0), (-1,-1), 0.5, colors.grey),
        ]))

        elements.append(table)
        elements.append(Spacer(1, 10))
        elements.append(Paragraph(f"<b>Total Amount: {total_amount}</b>", styles["Normal"]))
        elements.append(Spacer(1, 10))
        elements.append(Paragraph("Thank you for your purchase!", styles["Normal"]))

        doc.build(elements)

        messagebox.showinfo("Success", f"Receipt saved to:\n{file_path}")
        # --- Table ---
        columns = ("Item", "Total Sold Qty", "Revenue", "Profit")
        tree = ttk.Treeview(stats_win, columns=columns, show="headings")
        for col in columns:
            tree.heading(col, text=col)
            tree.column(col, anchor="center")
        tree.pack(fill="both", expand=True, pady=10)

        for item, info in stats.items():
            tree.insert("", "end", values=(item, info["qty"], info["revenue"], info["profit"]))

        # --- Chart ---
        fig = Figure(figsize=(6,2.5))  # smaller figure
        ax = fig.add_subplot(111)
        items = list(stats.keys())
        qty_values = [stats[i]["qty"] for i in items]
        ax.bar(items, qty_values, color="#1abc9c")
        ax.set_title("Total Sold Quantity per Product", fontsize=10)
        ax.set_ylabel("Quantity Sold", fontsize=9)
        ax.set_xticks(range(len(items)))
        ax.set_xticklabels(items, rotation=45, ha='right', fontsize=8)
        fig.tight_layout()

        canvas = FigureCanvasTkAgg(fig, master=stats_win)
        canvas.draw()
        canvas.get_tk_widget().pack(fill="both", expand=True, pady=10)

    # ================= UI =================
    app = tk.Toplevel()
    app.title("Exy Business Tools - Admin POS")
    app.geometry("1000x700")
    app.configure(bg="#eef2f3")
    app.protocol("WM_DELETE_WINDOW", lambda: exit())

    tk.Label(app, text="EXY BUSINESS TOOLS", font=("Arial", 18, "bold"), bg="#eef2f3").pack()
    tk.Label(app, text="Admin POS & Profit Tracker", bg="#eef2f3").pack()

    sale_frame = tk.Frame(app, bg="white")
    sale_frame.pack(pady=10, fill="x")
    tk.Label(sale_frame, text="Item", bg="white").grid(row=0, column=0)
    tk.Label(sale_frame, text="Qty", bg="white").grid(row=0, column=1)
    tk.Label(sale_frame, text="Cost", bg="white").grid(row=0, column=2)
    tk.Label(sale_frame, text="Selling", bg="white").grid(row=0, column=3)

    item_entry = tk.Entry(sale_frame); item_entry.grid(row=1, column=0)
    qty_entry = tk.Entry(sale_frame); qty_entry.grid(row=1, column=1)
    cost_entry = tk.Entry(sale_frame); cost_entry.grid(row=1, column=2)
    sell_entry = tk.Entry(sale_frame); sell_entry.grid(row=1, column=3)

    # --- Search Sales ---
    search_frame_sales = tk.Frame(app, bg="#eef2f3")
    search_frame_sales.pack(pady=5)
    tk.Label(search_frame_sales, text="Search Sale by Item:", bg="#eef2f3").grid(row=0, column=0)
    search_sales_entry = tk.Entry(search_frame_sales)
    search_sales_entry.grid(row=0, column=1, padx=5)
    tk.Button(search_frame_sales, text="Search", bg="#3498db", fg="white",
              command=lambda: load_sales(False, search_sales_entry.get())).grid(row=0, column=2, padx=5)
    tk.Button(search_frame_sales, text="Clear", bg="#95a5a6", fg="white",
              command=lambda: [search_sales_entry.delete(0, tk.END), load_sales()]).grid(row=0, column=3, padx=5)

    btn_frame = tk.Frame(app, bg="#eef2f3")
    btn_frame.pack(pady=10)
    tk.Button(btn_frame, text="Add Sale", bg="#2ecc71", fg="white", command=add_sale).grid(row=0, column=0, padx=5)
    tk.Button(btn_frame, text="Edit Sale", bg="#f39c12", fg="white", command=edit_sale).grid(row=0, column=1, padx=5)
    tk.Button(btn_frame, text="Delete Sale", bg="#e74c3c", fg="white", command=delete_sale).grid(row=0, column=2, padx=5)
    tk.Button(btn_frame, text="Summary", bg="#3498db", fg="white", command=show_summary).grid(row=0, column=3, padx=5)
    tk.Button(btn_frame, text="Today", command=lambda: load_sales(True)).grid(row=0, column=4, padx=5)
    tk.Button(btn_frame, text="All", command=lambda: load_sales(False)).grid(row=0, column=5, padx=5)
    tk.Button(btn_frame, text="Export Excel", command=export_excel).grid(row=0, column=6, padx=5)
    tk.Button(btn_frame, text="Stock", bg="#9b59b6", fg="white", command=open_stock_window).grid(row=0, column=7, padx=5)
    tk.Button(btn_frame, text="Dashboard", bg="#1abc9c", fg="white", command=open_dashboard).grid(row=0, column=8, padx=5)
    tk.Button(btn_frame, text="Receipt", bg="#16a085", fg="white", command=make_receipt).grid(row=0, column=10, padx=5)
    
    columns = ("Date", "Item", "Qty", "Cost", "Selling", "Total", "Profit")
    sales_tree = ttk.Treeview(app, columns=columns, show="headings")
    for col in columns:
        sales_tree.heading(col, text=col)
        sales_tree.column(col, anchor="center")
    sales_tree.pack(fill="both", expand=True)

    status_label = tk.Label(app, text="", bg="#eef2f3")
    status_label.pack()

    load_sales()
    app.mainloop()

login_window.mainloop()