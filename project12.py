# pharmacy_full_system.py
import os
import time
import tempfile
from datetime import datetime
import tkinter as tk
from tkinter import ttk, messagebox, filedialog
import mysql.connector
import pandas as pd
from reportlab.lib.pagesizes import A4
from reportlab.pdfgen import canvas

# ----------------- CONFIG -----------------
DB_HOST = "localhost"
DB_USER = "root"
DB_PASSWORD = "Naresh@9917"   # <-- change if your MySQL password is different
DB_NAME = "project"
TABLE_NAME = "medicine"       # table: medicine

# ----------------- DB HELPERS -----------------
def get_connection():
    return mysql.connector.connect(
        host=DB_HOST,
        user=DB_USER,
        password=DB_PASSWORD,
        database=DB_NAME
    )

def ensure_database_and_table():
    # Connect without selecting database to create DB if needed
    tmp = mysql.connector.connect(host=DB_HOST, user=DB_USER, password=DB_PASSWORD)
    cur = tmp.cursor()
    cur.execute(f"CREATE DATABASE IF NOT EXISTS {DB_NAME}")
    tmp.commit()
    cur.close()
    tmp.close()

    # Now connect to DB and ensure table
    con = get_connection()
    cur = con.cursor()
    create_table_q = f"""
    CREATE TABLE IF NOT EXISTS {TABLE_NAME} (
        med_id INT AUTO_INCREMENT PRIMARY KEY,
        med_name VARCHAR(200),
        med_type VARCHAR(100),
        quantity INT,
        price FLOAT
    );
    """
    cur.execute(create_table_q)
    con.commit()
    cur.close()
    con.close()

# Ensure DB/table exist on start
ensure_database_and_table()

# ----------------- GUI APP -----------------
class PharmacyApp:
    def __init__(self, root):
        self.root = root
        self.root.title("💊 Pharmacy Management System (Full)")
        self.root.geometry("1100x700")
        self.root.resizable(True, True)

        # Variables
        self.name_var = tk.StringVar()
        self.type_var = tk.StringVar()
        self.qty_var = tk.StringVar()
        self.price_var = tk.StringVar()
        self.search_var = tk.StringVar()

        # Cart structure: list of dicts {med_id, name, qty, price, total}
        self.cart = []

        self.build_ui()
        self.load_medicines()
        self.update_total_stock_value()
        self.check_low_stock_on_startup()

    def build_ui(self):
        top_frame = tk.Frame(self.root, pady=8)
        top_frame.pack(fill="x")

        title = tk.Label(top_frame, text="Pharmacy Management System", font=("Helvetica", 20, "bold"))
        title.pack(side="left", padx=12)

        # export and excel
        tk.Button(top_frame, text="Export to Excel", command=self.export_to_excel, bg="#1abc9c", fg="white").pack(side="right", padx=6)
        tk.Button(top_frame, text="Generate Report (PDF)", command=self.export_inventory_pdf).pack(side="right", padx=6)


        # --- left: form & actions ---
        left_frame = tk.LabelFrame(self.root, text="Medicine Details", padx=10, pady=10)
        left_frame.pack(side="left", fill="y", padx=12, pady=8)

        tk.Label(left_frame, text="Name:").grid(row=0, column=0, sticky="w")
        tk.Entry(left_frame, textvariable=self.name_var, width=30).grid(row=0, column=1, pady=4)

        tk.Label(left_frame, text="Type:").grid(row=1, column=0, sticky="w")
        tk.Entry(left_frame, textvariable=self.type_var, width=30).grid(row=1, column=1, pady=4)

        tk.Label(left_frame, text="Quantity:").grid(row=2, column=0, sticky="w")
        tk.Entry(left_frame, textvariable=self.qty_var, width=30).grid(row=2, column=1, pady=4)

        tk.Label(left_frame, text="Price (per unit):").grid(row=3, column=0, sticky="w")
        tk.Entry(left_frame, textvariable=self.price_var, width=30).grid(row=3, column=1, pady=4)

        btn_add = tk.Button(left_frame, text="➕ Add Medicine", width=18, bg="#27ae60", fg="white", command=self.add_medicine)
        btn_add.grid(row=4, column=0, pady=8, columnspan=2)

        btn_update = tk.Button(left_frame, text="✏️ Update Selected", width=18, command=self.update_medicine)
        btn_update.grid(row=5, column=0, columnspan=2, pady=4)

        btn_delete = tk.Button(left_frame, text="🗑️ Delete Selected", width=18, bg="#e74c3c", fg="white", command=self.delete_medicine)
        btn_delete.grid(row=6, column=0, columnspan=2, pady=4)

        btn_clear = tk.Button(left_frame, text="Clear Fields", width=18, command=self.clear_fields)
        btn_clear.grid(row=7, column=0, columnspan=2, pady=4)

        # Low stock & total value
        self.low_stock_label = tk.Label(left_frame, text="Low stock: —", fg="darkred")
        self.low_stock_label.grid(row=8, column=0, columnspan=2, pady=8)

        self.total_value_label = tk.Label(left_frame, text="Total Inventory Value: ₹0.00", fg="darkblue", font=("Arial", 10, "bold"))
        self.total_value_label.grid(row=9, column=0, columnspan=2, pady=6)

        # --- middle: table & search ---
        mid_frame = tk.Frame(self.root)
        mid_frame.pack(side="left", fill="both", expand=True, padx=8, pady=8)

        search_frame = tk.Frame(mid_frame)
        search_frame.pack(fill="x", pady=6)
        tk.Label(search_frame, text="🔍 Search:").pack(side="left")
        tk.Entry(search_frame, textvariable=self.search_var, width=30).pack(side="left", padx=6)
        tk.Button(search_frame, text="Search", command=self.search_medicine).pack(side="left", padx=4)
        tk.Button(search_frame, text="Refresh", command=self.load_medicines).pack(side="left", padx=4)

        # Treeview for medicines
        cols = ("med_id", "med_name", "med_type", "quantity", "price")
        self.tree = ttk.Treeview(mid_frame, columns=cols, show="headings", selectmode="browse")
        self.tree.heading("med_id", text="ID")
        self.tree.heading("med_name", text="Name")
        self.tree.heading("med_type", text="Type")
        self.tree.heading("quantity", text="Qty")
        self.tree.heading("price", text="Price")
        self.tree.column("med_id", width=60, anchor="center")
        self.tree.column("med_name", width=240)
        self.tree.column("med_type", width=120)
        self.tree.column("quantity", width=80, anchor="center")
        self.tree.column("price", width=100, anchor="e")
        self.tree.pack(fill="both", expand=True)
        self.tree.bind("<<TreeviewSelect>>", self.on_tree_select)

        # --- right: billing / cart ---
        right_frame = tk.LabelFrame(self.root, text="Billing / Cart", padx=10, pady=10)
        right_frame.pack(side="right", fill="y", padx=12, pady=8)

        # Cart tree
        cart_cols = ("med_id", "med_name", "qty", "unit_price", "total")
        self.cart_tree = ttk.Treeview(right_frame, columns=cart_cols, show="headings", height=8)
        for c,h in zip(cart_cols, ["ID","Name","Qty","Unit Price","Total"]):
            self.cart_tree.heading(c, text=h)
            self.cart_tree.column(c, width=90, anchor="center")
        self.cart_tree.pack()

        # Add to cart controls
        tk.Label(right_frame, text="Select Qty:").pack(pady=6)
        self.cart_qty_var = tk.StringVar(value="1")
        tk.Entry(right_frame, textvariable=self.cart_qty_var, width=10).pack()

        tk.Button(right_frame, text="➕ Add Selected to Cart", command=self.add_selected_to_cart, bg="#16a085", fg="white").pack(pady=6)
        tk.Button(right_frame, text="➖ Remove Selected from Cart", command=self.remove_selected_from_cart).pack(pady=4)
        tk.Button(right_frame, text="🧾 Generate Bill (PDF)", command=self.generate_bill_pdf, bg="#2c3e50", fg="white").pack(pady=8)

        # bill summary
        self.subtotal_var = tk.StringVar(value="0.00")
        self.discount_var = tk.StringVar(value="0.00")
        self.net_var = tk.StringVar(value="0.00")

        tk.Label(right_frame, text="Subtotal:").pack(anchor="w")
        tk.Label(right_frame, textvariable=self.subtotal_var, font=("Arial", 12, "bold")).pack(anchor="w")

        tk.Label(right_frame, text="Discount (₹):").pack(anchor="w", pady=(6,0))
        tk.Entry(right_frame, textvariable=self.discount_var, width=10).pack(anchor="w")
        tk.Button(right_frame, text="Apply Discount", command=self.apply_discount).pack(pady=4)

        tk.Label(right_frame, text="Net Payable:").pack(anchor="w", pady=(6,0))
        tk.Label(right_frame, textvariable=self.net_var, font=("Arial", 12, "bold")).pack(anchor="w")

        tk.Button(right_frame, text="Clear Cart", command=self.clear_cart).pack(pady=6)

    # ---------------- DB / CRUD ----------------
    def execute_query(self, query, params=()):
        con = get_connection()
        cur = con.cursor()
        cur.execute(query, params)
        con.commit()
        cur.close()
        con.close()

    def fetch_query(self, query, params=()):
        con = get_connection()
        cur = con.cursor()
        cur.execute(query, params)
        rows = cur.fetchall()
        cur.close()
        con.close()
        return rows

    def load_medicines(self):
        for r in self.tree.get_children():
            self.tree.delete(r)
        rows = self.fetch_query(f"SELECT med_id, med_name, med_type, quantity, price FROM {TABLE_NAME} ORDER BY med_id ASC")
        for r in rows:
            self.tree.insert("", tk.END, values=r)
        self.update_total_stock_value()
        self.check_low_stock()

    def add_medicine(self):
        name = self.name_var.get().strip()
        typ = self.type_var.get().strip()
        try:
            qty = int(self.qty_var.get())
            price = float(self.price_var.get())
        except:
            messagebox.showwarning("Input Error", "Quantity must be integer and price numeric.")
            return
        if not name or not typ:
            messagebox.showwarning("Input Error", "All fields required.")
            return
        self.execute_query(f"INSERT INTO {TABLE_NAME} (med_name, med_type, quantity, price) VALUES (%s,%s,%s,%s)", (name, typ, qty, price))
        messagebox.showinfo("Added", f"Medicine '{name}' added.")
        self.clear_fields()
        self.load_medicines()

    def delete_medicine(self):
        sel = self.tree.selection()
        if not sel:
            messagebox.showwarning("Select", "Select a medicine to delete.")
            return
        item = self.tree.item(sel)
        med_id = item["values"][0]
        confirm = messagebox.askyesno("Confirm", "Delete selected medicine?")
        if not confirm:
            return
        self.execute_query(f"DELETE FROM {TABLE_NAME} WHERE med_id=%s", (med_id,))
        messagebox.showinfo("Deleted", "Medicine deleted.")
        self.load_medicines()

    def update_medicine(self):
        sel = self.tree.selection()
        if not sel:
            messagebox.showwarning("Select", "Select a medicine to update.")
            return
        try:
            qty = int(self.qty_var.get())
            price = float(self.price_var.get())
        except:
            messagebox.showwarning("Input Error", "Quantity must be integer and price numeric.")
            return
        name = self.name_var.get().strip()
        typ = self.type_var.get().strip()
        if not name or not typ:
            messagebox.showwarning("Input Error", "All fields required.")
            return
        item = self.tree.item(sel)
        med_id = item["values"][0]
        self.execute_query(f"UPDATE {TABLE_NAME} SET med_name=%s, med_type=%s, quantity=%s, price=%s WHERE med_id=%s", (name, typ, qty, price, med_id))
        messagebox.showinfo("Updated", "Medicine updated.")
        self.clear_fields()
        self.load_medicines()

    def search_medicine(self):
        keyword = self.search_var.get().strip()
        for r in self.tree.get_children():
            self.tree.delete(r)
        rows = self.fetch_query(f"SELECT med_id, med_name, med_type, quantity, price FROM {TABLE_NAME} WHERE med_name LIKE %s", ("%" + keyword + "%",))
        for r in rows:
            self.tree.insert("", tk.END, values=r)

    def on_tree_select(self, event):
        sel = self.tree.selection()
        if not sel:
            return
        item = self.tree.item(sel)
        med_id, name, typ, qty, price = item["values"]
        self.name_var.set(name)
        self.type_var.set(typ)
        self.qty_var.set(str(qty))
        self.price_var.set(str(price))

    def clear_fields(self):
        self.name_var.set("")
        self.type_var.set("")
        self.qty_var.set("")
        self.price_var.set("")

    # ---------------- CART / BILL ----------------
    def add_selected_to_cart(self):
        sel = self.tree.selection()
        if not sel:
            messagebox.showwarning("Select", "Select a medicine to add to cart.")
            return
        item = self.tree.item(sel)
        med_id, name, typ, available_qty, price = item["values"]
        try:
            qty = int(self.cart_qty_var.get())
        except:
            messagebox.showwarning("Input Error", "Invalid cart quantity.")
            return
        if qty <= 0:
            messagebox.showwarning("Input Error", "Quantity must be > 0.")
            return
        if qty > int(available_qty):
            messagebox.showwarning("Stock Error", f"Only {available_qty} available.")
            return
        # If already in cart, increase qty
        for c in self.cart:
            if c["med_id"] == med_id:
                c["qty"] += qty
                c["total"] = c["qty"] * c["unit_price"]
                break
        else:
            entry = {"med_id": med_id, "name": name, "qty": qty, "unit_price": float(price), "total": qty * float(price)}
            self.cart.append(entry)
        self.refresh_cart_view()
        self.calculate_totals()

    def refresh_cart_view(self):
        for r in self.cart_tree.get_children():
            self.cart_tree.delete(r)
        for c in self.cart:
            self.cart_tree.insert("", tk.END, values=(c["med_id"], c["name"], c["qty"], f"{c['unit_price']:.2f}", f"{c['total']:.2f}"))

    def remove_selected_from_cart(self):
        sel = self.cart_tree.selection()
        if not sel:
            messagebox.showwarning("Select", "Select item in cart to remove.")
            return
        item = self.cart_tree.item(sel)
        med_id = item["values"][0]
        self.cart = [c for c in self.cart if c["med_id"] != med_id]
        self.refresh_cart_view()
        self.calculate_totals()

    def calculate_totals(self):
        subtotal = sum(c["total"] for c in self.cart)
        try:
            discount = float(self.discount_var.get())
        except:
            discount = 0.0
        net = max(0.0, subtotal - discount)
        self.subtotal_var.set(f"₹{subtotal:.2f}")
        self.net_var.set(f"₹{net:.2f}")

    def apply_discount(self):
        self.calculate_totals()
        messagebox.showinfo("Discount Applied", f"Net payable: {self.net_var.get()}")

    def clear_cart(self):
        self.cart = []
        self.refresh_cart_view()
        self.calculate_totals()

    def generate_bill_pdf(self):
        if not self.cart:
            messagebox.showwarning("Cart Empty", "Add some items to cart before generating bill.")
            return
        # Ask for customer details
        cust_name = tk.simpledialog.askstring("Customer", "Enter customer name (optional):")
        cust_phone = tk.simpledialog.askstring("Customer", "Enter customer phone (optional):")

        # Create PDF
        ts = datetime.now().strftime("%Y%m%d_%H%M%S")
        fname = f"bill_{ts}.pdf"
        c = canvas.Canvas(fname, pagesize=A4)
        width, height = A4

        x_margin = 40
        y = height - 50
        c.setFont("Helvetica-Bold", 16)
        c.drawString(x_margin, y, "Pharmacy Bill")
        c.setFont("Helvetica", 10)
        y -= 20
        c.drawString(x_margin, y, f"Date: {datetime.now().strftime('%d-%b-%Y %H:%M:%S')}")
        y -= 15
        if cust_name:
            c.drawString(x_margin, y, f"Customer: {cust_name}")
            y -= 15
        if cust_phone:
            c.drawString(x_margin, y, f"Phone: {cust_phone}")
            y -= 15

        y -= 10
        c.line(x_margin, y, width - x_margin, y)
        y -= 20

        # Table headers
        c.setFont("Helvetica-Bold", 10)
        c.drawString(x_margin, y, "Item")
        c.drawString(x_margin + 300, y, "Qty")
        c.drawString(x_margin + 360, y, "Rate")
        c.drawString(x_margin + 440, y, "Total")
        y -= 15
        c.setFont("Helvetica", 10)

        subtotal = 0.0
        for item in self.cart:
            if y < 80:
                c.showPage()
                y = height - 50
            c.drawString(x_margin, y, str(item["name"]))
            c.drawString(x_margin + 300, y, str(item["qty"]))
            c.drawRightString(x_margin + 420, y, f"{item['unit_price']:.2f}")
            c.drawRightString(x_margin + 520, y, f"{item['total']:.2f}")
            y -= 15
            subtotal += item["total"]

        y -= 10
        c.line(x_margin, y, width - x_margin, y)
        y -= 20

        try:
            discount = float(self.discount_var.get())
        except:
            discount = 0.0
        net = subtotal - discount

        # Totals
        c.drawRightString(x_margin + 520, y, f"Subtotal: ₹{subtotal:.2f}")
        y -= 15
        c.drawRightString(x_margin + 520, y, f"Discount: ₹{discount:.2f}")
        y -= 15
        c.setFont("Helvetica-Bold", 12)
        c.drawRightString(x_margin + 520, y, f"Net Payable: ₹{net:.2f}")

        c.showPage()
        c.save()

        # After bill created, reduce stock and record sale rows (optional - here we reduce stock)
        for item in self.cart:
            # reduce stock
            self.execute_query(f"UPDATE {TABLE_NAME} SET quantity = quantity - %s WHERE med_id=%s", (item["qty"], item["med_id"]))

        messagebox.showinfo("Bill Generated", f"Bill saved as: {os.path.abspath(fname)}")
        self.clear_cart()
        self.load_medicines()

    # ----------------- Extras -----------------
    def export_to_excel(self):
        rows = self.fetch_query(f"SELECT med_id, med_name, med_type, quantity, price FROM {TABLE_NAME}")
        if not rows:
            messagebox.showinfo("No Data", "No records to export.")
            return
        df = pd.DataFrame(rows, columns=["ID", "Name", "Type", "Quantity", "Price"])
        save_path = filedialog.asksaveasfilename(defaultextension=".xlsx", filetypes=[("Excel files","*.xlsx")], initialfile="pharmacy_inventory.xlsx")
        if save_path:
            df.to_excel(save_path, index=False)
            messagebox.showinfo("Exported", f"Exported to {save_path}")

    def export_inventory_pdf(self):
        rows = self.fetch_query(f"SELECT med_id, med_name, med_type, quantity, price FROM {TABLE_NAME}")
        if not rows:
            messagebox.showinfo("No Data", "No records to export.")
            return
        ts = datetime.now().strftime("%Y%m%d_%H%M%S")
        fname = f"inventory_{ts}.pdf"
        c = canvas.Canvas(fname, pagesize=A4)
        width, height = A4
        y = height - 50
        x = 40
        c.setFont("Helvetica-Bold", 16)
        c.drawString(x, y, "Pharmacy Inventory Report")
        y -= 25
        c.setFont("Helvetica", 10)
        c.drawString(x, y, f"Date: {datetime.now().strftime('%d-%b-%Y %H:%M:%S')}")
        y -= 20
        c.line(x, y, width - x, y)
        y -= 20

        c.setFont("Helvetica-Bold", 10)
        c.drawString(x, y, "ID")
        c.drawString(x + 50, y, "Name")
        c.drawString(x + 300, y, "Type")
        c.drawString(x + 420, y, "Qty")
        c.drawString(x + 480, y, "Price")
        y -= 15
        c.setFont("Helvetica", 10)

        for r in rows:
            if y < 80:
                c.showPage()
                y = height - 50
            c.drawString(x, y, str(r[0]))
            c.drawString(x + 50, y, str(r[1])[:35])
            c.drawString(x + 300, y, str(r[2])[:15])
            c.drawRightString(x + 470, y, str(r[3]))
            c.drawRightString(x + 540, y, f"{r[4]:.2f}")
            y -= 15

        c.save()
        messagebox.showinfo("Exported", f"Inventory PDF saved as {os.path.abspath(fname)}")

    def update_total_stock_value(self):
        row = self.fetch_query(f"SELECT SUM(quantity * price) FROM {TABLE_NAME}")
        total = row[0][0] if row and row[0][0] else 0.0
        self.total_value_label.config(text=f"Total Inventory Value: ₹{total:.2f}")

    def check_low_stock(self):
        rows = self.fetch_query(f"SELECT med_name, quantity FROM {TABLE_NAME} WHERE quantity <= 5")
        if rows:
            msgs = [f"{r[0]} ({r[1]} left)" for r in rows]
            txt = "Low stock: " + ", ".join(msgs[:4])
            if len(msgs) > 4:
                txt += f", +{len(msgs)-4} more"
            self.low_stock_label.config(text=txt)
        else:
            self.low_stock_label.config(text="Low stock: —")

    def check_low_stock_on_startup(self):
        # show popup once at app start if low stock
        rows = self.fetch_query(f"SELECT med_name, quantity FROM {TABLE_NAME} WHERE quantity <= 5")
        if rows:
            msgs = "\n".join([f"{r[0]} - only {r[1]} left" for r in rows])
            messagebox.showwarning("Low Stock Alert", msgs)

# ----------------- RUN APP -----------------
if __name__ == "__main__":
    root = tk.Tk()
    app = PharmacyApp(root)
    root.mainloop()
