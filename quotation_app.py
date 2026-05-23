import os
import json
import uuid
import datetime
import shutil
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import pandas as pd
from docx import Document
from fpdf import FPDF

BASE_DIR = os.path.abspath(os.path.dirname(__file__))
DATA_DIR = os.path.join(BASE_DIR, "quotation_data")
EXPORT_DIR = os.path.join(BASE_DIR, "exports")
ITEMS_FILE = os.path.join(DATA_DIR, "items.json")
QUOTES_FILE = os.path.join(DATA_DIR, "quotes.json")
COMPANY_NAME = "LAXMI IRRIGATORS"
COMPANY_DETAILS = (
    "Expert in Green house, Poly house, Shade Net, Fanpad Automation System\n"
    "8, Siddhivinayak Apartment, Beed Bypass, Chh. Sambhajinagar – 431001.\n"
    "Email : laxmiirrigators101@gmail.com   Mob : 9168661156"
)
GSTN = "27AIBPM8454B3ZB"
AUTHORIZED_TEXT = (
    "Authorized Dealers in : Jain Irrigation systems ltd. Jalgaon, AgriPlast Ginegar, "
    "Tufflex India, Green Pro"
)

os.makedirs(DATA_DIR, exist_ok=True)
os.makedirs(EXPORT_DIR, exist_ok=True)


def load_json(path, default):
    if not os.path.exists(path):
        return default
    try:
        with open(path, "r", encoding="utf-8") as f:
            return json.load(f)
    except Exception:
        return default


def save_json(path, value):
    with open(path, "w", encoding="utf-8") as f:
        json.dump(value, f, indent=2, ensure_ascii=False)


class QuoteApp(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Quotation Creator - LAXMI IRRIGATORS")
        self.geometry("1180x720")
        self.resizable(True, True)
        self.items = load_json(ITEMS_FILE, [])
        self.quotes = load_json(QUOTES_FILE, [])
        self.current_quote_id = None
        self.quote_rows = []
        self.build_ui()
        self.refresh_quote_list()
        self.set_default_quote_number()

    def build_ui(self):
        self.style = ttk.Style(self)
        self.style.configure("Treeview.Heading", font=(None, 10, "bold"))

        header = ttk.Frame(self)
        header.pack(fill="x", padx=10, pady=(10, 0))
        ttk.Label(header, text=COMPANY_NAME, font=(None, 18, "bold")).pack()
        ttk.Label(header, text=COMPANY_DETAILS, justify="center", font=(None, 10)).pack()
        ttk.Label(header, text=f"GSTN {GSTN}", font=(None, 10, "bold")).pack(pady=(4, 8))
        ttk.Label(header, text=AUTHORIZED_TEXT, justify="center", font=(None, 9)).pack()

        self.tabs = ttk.Notebook(self)
        self.tabs.pack(fill="both", expand=True, padx=10, pady=10)

        self.create_tab = ttk.Frame(self.tabs)
        self.list_tab = ttk.Frame(self.tabs)
        self.tabs.add(self.create_tab, text="Create / Edit Quotation")
        self.tabs.add(self.list_tab, text="Saved Quotations")

        self.build_create_tab()
        self.build_list_tab()

    def build_create_tab(self):
        top_frame = ttk.Frame(self.create_tab)
        top_frame.pack(fill="x", padx=8, pady=8)

        info_frame = ttk.LabelFrame(top_frame, text="Quotation Details")
        info_frame.pack(fill="x", side="left", expand=True, padx=(0, 8))

        row = 0
        ttk.Label(info_frame, text="Quotation No:").grid(row=row, column=0, sticky="e", pady=4, padx=4)
        self.quote_number_var = tk.StringVar()
        ttk.Entry(info_frame, textvariable=self.quote_number_var, width=18).grid(row=row, column=1, sticky="w", pady=4)
        ttk.Button(info_frame, text="Auto Next", command=self.set_default_quote_number).grid(row=row, column=2, sticky="w", pady=4, padx=4)

        row += 1
        ttk.Label(info_frame, text="Date:").grid(row=row, column=0, sticky="e", pady=4, padx=4)
        self.quote_date_var = tk.StringVar(value=datetime.date.today().isoformat())
        ttk.Entry(info_frame, textvariable=self.quote_date_var, width=18).grid(row=row, column=1, sticky="w", pady=4)

        row += 1
        ttk.Label(info_frame, text="Customer Name:").grid(row=row, column=0, sticky="e", pady=4, padx=4)
        self.customer_name_var = tk.StringVar()
        ttk.Entry(info_frame, textvariable=self.customer_name_var, width=36).grid(row=row, column=1, columnspan=2, sticky="w", pady=4)

        row += 1
        ttk.Label(info_frame, text="Customer Address:").grid(row=row, column=0, sticky="ne", pady=4, padx=4)
        self.customer_address_text = tk.Text(info_frame, width=40, height=3)
        self.customer_address_text.grid(row=row, column=1, columnspan=2, sticky="w", pady=4)

        row += 1
        ttk.Label(info_frame, text="Customer Mobile:").grid(row=row, column=0, sticky="e", pady=4, padx=4)
        self.customer_mobile_var = tk.StringVar()
        ttk.Entry(info_frame, textvariable=self.customer_mobile_var, width=22).grid(row=row, column=1, sticky="w", pady=4)

        row += 1
        ttk.Label(info_frame, text="GST %:").grid(row=row, column=0, sticky="e", pady=4, padx=4)
        self.gst_rate_var = tk.StringVar(value="18")
        ttk.Entry(info_frame, textvariable=self.gst_rate_var, width=10).grid(row=row, column=1, sticky="w", pady=4)
        ttk.Label(info_frame, text="Enter total GST %. CGST and SGST are 50/50.").grid(row=row, column=2, sticky="w", padx=4)

        row += 1
        ttk.Label(info_frame, text="Transport Charges:").grid(row=row, column=0, sticky="e", pady=4, padx=4)
        self.transport_var = tk.StringVar(value="0")
        ttk.Entry(info_frame, textvariable=self.transport_var, width=12).grid(row=row, column=1, sticky="w", pady=4)

        row += 1
        ttk.Label(info_frame, text="Payment Terms:").grid(row=row, column=0, sticky="ne", pady=4, padx=4)
        self.payment_text = tk.Text(info_frame, width=40, height=2)
        self.payment_text.grid(row=row, column=1, columnspan=2, sticky="w", pady=4)

        row += 1
        ttk.Label(info_frame, text="Conditions:").grid(row=row, column=0, sticky="ne", pady=4, padx=4)
        self.conditions_text = tk.Text(info_frame, width=40, height=2)
        self.conditions_text.grid(row=row, column=1, columnspan=2, sticky="w", pady=4)

        right_frame = ttk.LabelFrame(top_frame, text="Item Master")
        right_frame.pack(fill="y", side="right", padx=(0, 8))
        ttk.Button(right_frame, text="Import Items from Excel", command=self.import_items).pack(fill="x", padx=8, pady=8)
        ttk.Button(right_frame, text="Add New Item", command=self.add_new_item_popup).pack(fill="x", padx=8, pady=4)
        ttk.Button(right_frame, text="Add Item Row", command=self.add_item_row).pack(fill="x", padx=8, pady=4)
        ttk.Label(right_frame, text="Items loaded:", font=(None, 9, "bold")).pack(fill="x", padx=8, pady=(10, 0))
        self.item_count_label = ttk.Label(right_frame, text=f"{len(self.items)}")
        self.item_count_label.pack(fill="x", padx=8, pady=(0, 8))
        ttk.Separator(right_frame, orient="horizontal").pack(fill="x", padx=8, pady=6)
        ttk.Label(right_frame, text="Export current quotation", font=(None, 9, "bold")).pack(fill="x", padx=8, pady=(0, 4))
        ttk.Button(right_frame, text="Export PDF", command=self.export_current_pdf).pack(fill="x", padx=8, pady=2)
        ttk.Button(right_frame, text="Export Word", command=self.export_current_word).pack(fill="x", padx=8, pady=2)
        ttk.Button(right_frame, text="Export Excel", command=self.export_current_excel).pack(fill="x", padx=8, pady=2)
        ttk.Label(right_frame, text="Item list for selection and HSN lookup.").pack(fill="x", padx=8, pady=(10,8))

        items_frame = ttk.Frame(self.create_tab)
        items_frame.pack(fill="both", expand=True, padx=8, pady=4)

        header_frame = ttk.Frame(items_frame)
        header_frame.pack(fill="x")
        columns = ["Sr.", "Name of Item", "HSN Code", "Qty", "Rate", "Total Amount", ""]
        widths = [6, 40, 15, 10, 12, 14, 8]
        for idx, text in enumerate(columns):
            ttk.Label(header_frame, text=text, anchor="center", font=(None, 9, "bold"), relief="ridge").grid(row=0, column=idx, sticky="nsew", ipadx=2, ipady=4)
            header_frame.grid_columnconfigure(idx, weight=1)

        self.item_rows_container = tk.Canvas(items_frame, height=280)
        self.item_rows_container.pack(side="left", fill="both", expand=True)
        self.rows_inner = ttk.Frame(self.item_rows_container)
        self.item_rows_container.create_window((0, 0), window=self.rows_inner, anchor="nw")
        self.rows_inner.bind("<Configure>", lambda e: self.item_rows_container.configure(scrollregion=self.item_rows_container.bbox("all")))

        scrollbar = ttk.Scrollbar(items_frame, orient="vertical", command=self.item_rows_container.yview)
        scrollbar.pack(side="right", fill="y")
        self.item_rows_container.configure(yscrollcommand=scrollbar.set)

        bottom_frame = ttk.Frame(self.create_tab)
        bottom_frame.pack(fill="x", padx=8, pady=8)
        summary_frame = ttk.Frame(bottom_frame)
        summary_frame.pack(side="left", fill="x", expand=True)

        self.subtotal_var = tk.StringVar(value="0.00")
        self.cgst_var = tk.StringVar(value="0.00")
        self.sgst_var = tk.StringVar(value="0.00")
        self.grand_total_var = tk.StringVar(value="0.00")

        self.add_item_row()

        ttk.Label(summary_frame, text="Sub Total:").grid(row=0, column=0, sticky="e", padx=4, pady=2)
        ttk.Label(summary_frame, textvariable=self.subtotal_var, width=14, anchor="e").grid(row=0, column=1, sticky="e", padx=4, pady=2)
        ttk.Label(summary_frame, text="CGST:").grid(row=1, column=0, sticky="e", padx=4, pady=2)
        ttk.Label(summary_frame, textvariable=self.cgst_var, width=14, anchor="e").grid(row=1, column=1, sticky="e", padx=4, pady=2)
        ttk.Label(summary_frame, text="SGST:").grid(row=2, column=0, sticky="e", padx=4, pady=2)
        ttk.Label(summary_frame, textvariable=self.sgst_var, width=14, anchor="e").grid(row=2, column=1, sticky="e", padx=4, pady=2)
        ttk.Label(summary_frame, text="Grand Total:").grid(row=3, column=0, sticky="e", padx=4, pady=2)
        ttk.Label(summary_frame, textvariable=self.grand_total_var, width=14, anchor="e").grid(row=3, column=1, sticky="e", padx=4, pady=2)

        action_frame = ttk.Frame(bottom_frame)
        action_frame.pack(side="right", fill="x")
        ttk.Button(action_frame, text="Add Item", command=self.add_item_row).grid(row=0, column=0, padx=4, pady=4)
        ttk.Button(action_frame, text="Calculate Total", command=self.update_totals).grid(row=0, column=1, padx=4, pady=4)
        ttk.Button(action_frame, text="Save Quotation", command=self.save_quote).grid(row=0, column=2, padx=4, pady=4)
        ttk.Button(action_frame, text="Export PDF", command=self.export_current_pdf).grid(row=0, column=3, padx=4, pady=4)
        ttk.Button(action_frame, text="Export Word", command=self.export_current_word).grid(row=0, column=4, padx=4, pady=4)
        ttk.Button(action_frame, text="Export Excel", command=self.export_current_excel).grid(row=0, column=5, padx=4, pady=4)

    def build_list_tab(self):
        frame = ttk.Frame(self.list_tab)
        frame.pack(fill="both", expand=True, padx=8, pady=8)

        self.quote_tree = ttk.Treeview(frame, columns=("quote_no", "date", "customer"), show="headings", selectmode="browse")
        self.quote_tree.heading("quote_no", text="Quote No")
        self.quote_tree.heading("date", text="Date")
        self.quote_tree.heading("customer", text="Customer")
        self.quote_tree.column("quote_no", width=120)
        self.quote_tree.column("date", width=120)
        self.quote_tree.column("customer", width=320)
        self.quote_tree.pack(fill="both", expand=True, side="left")

        tree_scroll = ttk.Scrollbar(frame, orient="vertical", command=self.quote_tree.yview)
        tree_scroll.pack(side="left", fill="y")
        self.quote_tree.configure(yscrollcommand=tree_scroll.set)

        button_frame = ttk.Frame(self.list_tab)
        button_frame.pack(fill="x", padx=8, pady=8)
        ttk.Button(button_frame, text="View PDF", command=self.view_selected_pdf).pack(side="left", padx=4)
        ttk.Button(button_frame, text="Edit Quote", command=self.edit_selected_quote).pack(side="left", padx=4)
        ttk.Button(button_frame, text="Export PDF", command=self.export_selected_pdf).pack(side="left", padx=4)
        ttk.Button(button_frame, text="Export Word", command=self.export_selected_word).pack(side="left", padx=4)
        ttk.Button(button_frame, text="Export Excel", command=self.export_selected_excel).pack(side="left", padx=4)
        ttk.Button(button_frame, text="Delete Quote", command=self.delete_selected_quote).pack(side="left", padx=4)

    def add_item_row(self):
        row_index = len(self.quote_rows) + 1
        row_frame = ttk.Frame(self.rows_inner)
        row_frame.grid(row=row_index, column=0, sticky="nsew", pady=1)

        sr_label = ttk.Label(row_frame, text=str(row_index), width=4, anchor="center", relief="ridge")
        sr_label.grid(row=0, column=0, sticky="nsew")

        item_name_var = tk.StringVar()
        item_combobox = ttk.Combobox(row_frame, textvariable=item_name_var, width=38, values=[item["name"] for item in self.items])
        item_combobox.grid(row=0, column=1, sticky="nsew")
        item_combobox.bind("<<ComboboxSelected>>", lambda e, var=item_name_var, hsn_idx=row_index - 1: self.fill_hsn_from_items(var, hsn_idx))

        hsn_var = tk.StringVar()
        hsn_entry = ttk.Entry(row_frame, textvariable=hsn_var, width=16)
        hsn_entry.grid(row=0, column=2, sticky="nsew")

        qty_var = tk.StringVar(value="0")
        qty_entry = ttk.Entry(row_frame, textvariable=qty_var, width=12)
        qty_entry.grid(row=0, column=3, sticky="nsew")
        qty_var.trace_add("write", lambda *_: self.update_row_total(row_index - 1))

        rate_var = tk.StringVar(value="0")
        rate_entry = ttk.Entry(row_frame, textvariable=rate_var, width=14)
        rate_entry.grid(row=0, column=4, sticky="nsew")
        rate_var.trace_add("write", lambda *_: self.update_row_total(row_index - 1))

        total_var = tk.StringVar(value="0.00")
        total_label = ttk.Label(row_frame, textvariable=total_var, width=14, anchor="e", relief="ridge")
        total_label.grid(row=0, column=5, sticky="nsew")

        remove_button = ttk.Button(row_frame, text="X", width=3, command=lambda: self.remove_item_row(row_index - 1))
        remove_button.grid(row=0, column=6, sticky="nsew", padx=2)

        self.quote_rows.append({
            "frame": row_frame,
            "sr": sr_label,
            "item_name": item_name_var,
            "hsn": hsn_var,
            "qty": qty_var,
            "rate": rate_var,
            "total": total_var,
            "item_widget": item_combobox,
            "hsn_widget": hsn_entry,
        })
        self.update_row_total(row_index - 1)

    def remove_item_row(self, index):
        if index < 0 or index >= len(self.quote_rows):
            return
        entry = self.quote_rows.pop(index)
        entry["frame"].destroy()
        for i, row in enumerate(self.quote_rows, start=1):
            row["sr"].config(text=str(i))
            row["frame"].grid(row=i, column=0, sticky="nsew", pady=1)
        self.update_totals()

    def fill_hsn_from_items(self, item_name_var, row_index):
        name = item_name_var.get()
        match = next((item for item in self.items if item["name"] == name), None)
        if match and row_index < len(self.quote_rows):
            self.quote_rows[row_index]["hsn"].set(match.get("hsn", ""))
        self.update_row_total(row_index)

    def update_row_total(self, index):
        if index < 0 or index >= len(self.quote_rows):
            return
        row = self.quote_rows[index]
        try:
            qty = float(row["qty"].get() or 0)
        except ValueError:
            qty = 0
        try:
            rate = float(row["rate"].get() or 0)
        except ValueError:
            rate = 0
        total = qty * rate
        row["total"].set(f"{total:.2f}")
        self.update_totals()

    def get_rows_data(self):
        rows = []
        for row in self.quote_rows:
            name = row["item_name"].get().strip()
            hsn = row["hsn"].get().strip()
            if not name:
                continue
            try:
                qty = float(row["qty"].get() or 0)
            except ValueError:
                qty = 0
            try:
                rate = float(row["rate"].get() or 0)
            except ValueError:
                rate = 0
            amount = qty * rate
            rows.append({
                "name": name,
                "hsn": hsn,
                "qty": qty,
                "rate": rate,
                "amount": amount,
            })
        return rows

    def update_totals(self):
        rows = self.get_rows_data()
        subtotal = sum(item["amount"] for item in rows)
        try:
            gst_rate = float(self.gst_rate_var.get() or 0)
        except ValueError:
            gst_rate = 0
        cgst = subtotal * gst_rate / 200
        sgst = subtotal * gst_rate / 200
        try:
            transport = float(self.transport_var.get() or 0)
        except ValueError:
            transport = 0
        grand_total = subtotal + cgst + sgst + transport
        self.subtotal_var.set(f"{subtotal:.2f}")
        self.cgst_var.set(f"{cgst:.2f}")
        self.sgst_var.set(f"{sgst:.2f}")
        self.grand_total_var.set(f"{grand_total:.2f}")

    def import_items(self):
        path = filedialog.askopenfilename(title="Select item Excel file", filetypes=[("Excel files", "*.xlsx;*.xls"), ("All files", "*")])
        if not path:
            return
        try:
            try:
                df = pd.read_excel(path, dtype=str, engine="openpyxl")
            except PermissionError:
                temp_path = os.path.join(DATA_DIR, "temp_item_import.xlsx")
                shutil.copy2(path, temp_path)
                df = pd.read_excel(temp_path, dtype=str, engine="openpyxl")
                os.remove(temp_path)
            df.columns = [c.strip().lower() for c in df.columns]
            name_col = None
            hsn_col = None
            for col in df.columns:
                if col.replace(" ", "") in ["item", "itemname", "name", "nameofitem", "item name"]:
                    name_col = col
                if col.replace(" ", "") in ["hsn", "hsncode", "hsn code"]:
                    hsn_col = col
            if not name_col or not hsn_col:
                messagebox.showerror("Import Error", "Excel must include Item Name and HSN Code columns.")
                return
            imported = 0
            for _, row in df.iterrows():
                name = str(row.get(name_col, "")).strip()
                hsn = str(row.get(hsn_col, "")).strip()
                if not name:
                    continue
                existing = next((item for item in self.items if item["name"] == name), None)
                if existing:
                    existing["hsn"] = hsn
                else:
                    self.items.append({"name": name, "hsn": hsn})
                    imported += 1
            save_json(ITEMS_FILE, self.items)
            self.item_count_label.config(text=f"Items loaded: {len(self.items)}")
            messagebox.showinfo("Import Complete", f"Imported {imported} new items. Total items: {len(self.items)}.")
            self.refresh_item_combos()
        except PermissionError as exc:
            messagebox.showerror(
                "Import Error",
                "Unable to import items because the Excel file is locked or open.\n"
                "Please close the file in Excel and try again.\n\n"
                f"Error: {exc}",
            )
        except Exception as exc:
            messagebox.showerror("Import Error", f"Unable to import items:\n{exc}")

    def refresh_item_combos(self):
        values = [item["name"] for item in self.items]
        for row in self.quote_rows:
            row["item_widget"].config(values=values)

    def add_new_item_popup(self):
        popup = tk.Toplevel(self)
        popup.title("Add New Item")
        popup.geometry("380x140")
        popup.resizable(False, False)

        ttk.Label(popup, text="Item Name:").grid(row=0, column=0, sticky="e", padx=8, pady=8)
        name_var = tk.StringVar()
        ttk.Entry(popup, textvariable=name_var, width=40).grid(row=0, column=1, padx=8, pady=8)

        ttk.Label(popup, text="HSN Code:").grid(row=1, column=0, sticky="e", padx=8, pady=8)
        hsn_var = tk.StringVar()
        ttk.Entry(popup, textvariable=hsn_var, width=20).grid(row=1, column=1, padx=8, pady=8)

        def save_new_item():
            name = name_var.get().strip()
            hsn = hsn_var.get().strip()
            if not name:
                messagebox.showwarning("Validation", "Please enter an item name.")
                return
            existing = next((item for item in self.items if item["name"] == name), None)
            if existing:
                existing["hsn"] = hsn
                messagebox.showinfo("Updated", "Item HSN updated.")
            else:
                self.items.append({"name": name, "hsn": hsn})
                messagebox.showinfo("Added", "New item added to master list.")
            save_json(ITEMS_FILE, self.items)
            self.item_count_label.config(text=f"Items loaded: {len(self.items)}")
            self.refresh_item_combos()
            popup.destroy()

        ttk.Button(popup, text="Save Item", command=save_new_item).grid(row=2, column=0, columnspan=2, pady=10)

    def set_default_quote_number(self):
        existing = [q.get("quote_no", "") for q in self.quotes if q.get("quote_no")]
        next_num = 1
        if existing:
            def number_from_quote(qn):
                qn = qn.replace("Q.NO", "").replace("QNO", "").strip().lstrip("0")
                try:
                    return int(qn)
                except Exception:
                    return 0
            next_num = max((number_from_quote(q) for q in existing), default=0) + 1
        self.quote_number_var.set(f"Q.NO {next_num:02d}")

    def gather_quote_data(self):
        rows = self.get_rows_data()
        if not rows:
            messagebox.showerror("Validation", "Add at least one item to the quotation.")
            return None
        quote_no = self.quote_number_var.get().strip()
        if not quote_no:
            messagebox.showerror("Validation", "Quotation number is required.")
            return None
        try:
            gst_rate = float(self.gst_rate_var.get() or 0)
        except ValueError:
            messagebox.showerror("Validation", "GST % must be a number.")
            return None
        try:
            transport = float(self.transport_var.get() or 0)
        except ValueError:
            messagebox.showerror("Validation", "Transport charges must be a number.")
            return None
        subtotal = sum(item["amount"] for item in rows)
        cgst = subtotal * gst_rate / 200
        sgst = subtotal * gst_rate / 200
        grand_total = subtotal + cgst + sgst + transport
        return {
            "id": self.current_quote_id or str(uuid.uuid4()),
            "quote_no": quote_no,
            "date": self.quote_date_var.get().strip() or datetime.date.today().isoformat(),
            "customer_name": self.customer_name_var.get().strip(),
            "customer_address": self.customer_address_text.get("1.0", "end").strip(),
            "customer_mobile": self.customer_mobile_var.get().strip(),
            "gst_rate": gst_rate,
            "transport": transport,
            "payment_terms": self.payment_text.get("1.0", "end").strip(),
            "conditions": self.conditions_text.get("1.0", "end").strip(),
            "items": rows,
            "subtotal": subtotal,
            "cgst": cgst,
            "sgst": sgst,
            "grand_total": grand_total,
            "updated": datetime.datetime.now().isoformat(),
        }

    def save_quote(self):
        quote = self.gather_quote_data()
        if quote is None:
            return
        existing = next((q for q in self.quotes if q.get("id") == quote["id"]), None)
        if existing:
            existing.update(quote)
        else:
            self.quotes.append(quote)
        save_json(QUOTES_FILE, self.quotes)
        messagebox.showinfo("Saved", "Quotation saved successfully.")
        self.refresh_quote_list()
        self.current_quote_id = quote["id"]

    def refresh_quote_list(self):
        for item in self.quote_tree.get_children():
            self.quote_tree.delete(item)
        for quote in sorted(self.quotes, key=lambda q: q.get("quote_no", "")):
            self.quote_tree.insert("", "end", iid=quote["id"], values=(quote["quote_no"], quote["date"], quote.get("customer_name", "")))

    def load_quote(self, quote_id):
        quote = next((q for q in self.quotes if q.get("id") == quote_id), None)
        if not quote:
            messagebox.showerror("Not Found", "Quotation not found.")
            return
        self.current_quote_id = quote_id
        self.quote_number_var.set(quote.get("quote_no", ""))
        self.quote_date_var.set(quote.get("date", datetime.date.today().isoformat()))
        self.customer_name_var.set(quote.get("customer_name", ""))
        self.customer_address_text.delete("1.0", "end")
        self.customer_address_text.insert("1.0", quote.get("customer_address", ""))
        self.customer_mobile_var.set(quote.get("customer_mobile", ""))
        self.gst_rate_var.set(str(quote.get("gst_rate", "18")))
        self.transport_var.set(str(quote.get("transport", "0")))
        self.payment_text.delete("1.0", "end")
        self.payment_text.insert("1.0", quote.get("payment_terms", ""))
        self.conditions_text.delete("1.0", "end")
        self.conditions_text.insert("1.0", quote.get("conditions", ""))
        for row in self.quote_rows:
            row["frame"].destroy()
        self.quote_rows.clear()
        for item in quote.get("items", []):
            self.add_item_row()
            row = self.quote_rows[-1]
            row["item_name"].set(item.get("name", ""))
            row["hsn"].set(item.get("hsn", ""))
            row["qty"].set(str(item.get("qty", "0")))
            row["rate"].set(str(item.get("rate", "0")))
        self.update_totals()
        self.tabs.select(self.create_tab)

    def get_selected_quote_id(self):
        selected = self.quote_tree.selection()
        if not selected:
            messagebox.showwarning("Select Quote", "Please select a quotation from the list.")
            return None
        return selected[0]

    def edit_selected_quote(self):
        quote_id = self.get_selected_quote_id()
        if quote_id:
            self.load_quote(quote_id)

    def delete_selected_quote(self):
        quote_id = self.get_selected_quote_id()
        if not quote_id:
            return
        if messagebox.askyesno("Delete", "Delete this quotation permanently?"):
            self.quotes = [q for q in self.quotes if q.get("id") != quote_id]
            save_json(QUOTES_FILE, self.quotes)
            self.refresh_quote_list()
            messagebox.showinfo("Deleted", "Quotation deleted.")

    def view_selected_pdf(self):
        quote_id = self.get_selected_quote_id()
        if quote_id:
            quote = next((q for q in self.quotes if q.get("id") == quote_id), None)
            if quote:
                path = self.export_pdf(quote)
                os.startfile(path)

    def export_selected_pdf(self):
        quote_id = self.get_selected_quote_id()
        if quote_id:
            quote = next((q for q in self.quotes if q.get("id") == quote_id), None)
            if quote:
                self.export_pdf(quote)
                messagebox.showinfo("Exported", "PDF exported to exports folder.")

    def export_selected_word(self):
        quote_id = self.get_selected_quote_id()
        if quote_id:
            quote = next((q for q in self.quotes if q.get("id") == quote_id), None)
            if quote:
                self.export_word(quote)
                messagebox.showinfo("Exported", "Word file exported to exports folder.")

    def export_selected_excel(self):
        quote_id = self.get_selected_quote_id()
        if quote_id:
            quote = next((q for q in self.quotes if q.get("id") == quote_id), None)
            if quote:
                self.export_excel(quote)
                messagebox.showinfo("Exported", "Excel file exported to exports folder.")

    def export_current_pdf(self):
        quote = self.gather_quote_data()
        if quote:
            if self.current_quote_id is None:
                self.current_quote_id = quote["id"]
            self.export_pdf(quote)
            messagebox.showinfo("Exported", "PDF exported to exports folder.")

    def export_current_word(self):
        quote = self.gather_quote_data()
        if quote:
            if self.current_quote_id is None:
                self.current_quote_id = quote["id"]
            self.export_word(quote)
            messagebox.showinfo("Exported", "Word exported to exports folder.")

    def export_current_excel(self):
        quote = self.gather_quote_data()
        if quote:
            if self.current_quote_id is None:
                self.current_quote_id = quote["id"]
            self.export_excel(quote)
            messagebox.showinfo("Exported", "Excel exported to exports folder.")

    def export_pdf(self, quote):
        filename = f"{quote['quote_no'].replace(' ', '_')}.pdf"
        path = os.path.join(EXPORT_DIR, filename)
        pdf = FPDF(orientation="P", unit="mm", format="A4")
        pdf.set_auto_page_break(auto=True, margin=15)
        pdf.add_page()
        pdf.set_font("Arial", "B", 14)
        pdf.cell(0, 7, COMPANY_NAME, ln=True, align="C")
        pdf.set_font("Arial", "", 10)
        for line in COMPANY_DETAILS.split("\n"):
            pdf.cell(0, 5, line, ln=True, align="C")
        pdf.ln(2)
        pdf.set_font("Arial", "B", 11)
        pdf.cell(0, 6, f"GSTN {GSTN}", ln=True, align="C")
        pdf.ln(4)
        pdf.set_font("Arial", "B", 12)
        pdf.cell(0, 8, "QUOTATION", ln=True, align="C")
        pdf.ln(4)
        pdf.set_font("Arial", "", 10)
        left_width = 110
        right_width = 70
        y_start = pdf.get_y()
        pdf.multi_cell(left_width, 5, f"To:\n{quote.get('customer_name','')}\n{quote.get('customer_address','')}\nMob: {quote.get('customer_mobile','')}", border=1)
        pdf.set_xy(left_width + 15, y_start)
        pdf.multi_cell(right_width, 5, f"Quotation no.: {quote.get('quote_no','')}\nDate: {quote.get('date','')}\nGST %: {quote.get('gst_rate', 0)}\nTransport: {quote.get('transport', 0):.2f}", border=1)
        pdf.ln(4)
        pdf.set_font("Arial", "B", 10)
        pdf.cell(10, 8, "Sr.", border=1, align="C")
        pdf.cell(80, 8, "Name of Item", border=1, align="C")
        pdf.cell(30, 8, "HSN Code", border=1, align="C")
        pdf.cell(20, 8, "Qty", border=1, align="C")
        pdf.cell(25, 8, "Rate", border=1, align="C")
        pdf.cell(30, 8, "Total", border=1, align="C")
        pdf.ln()
        pdf.set_font("Arial", "", 10)
        for idx, item in enumerate(quote.get("items", []), start=1):
            pdf.cell(10, 7, str(idx), border=1, align="C")
            pdf.cell(80, 7, item["name"], border=1)
            pdf.cell(30, 7, item.get("hsn", ""), border=1, align="C")
            pdf.cell(20, 7, str(item.get("qty", 0)), border=1, align="C")
            pdf.cell(25, 7, f"{item.get('rate', 0):.2f}", border=1, align="R")
            pdf.cell(30, 7, f"{item.get('amount', 0):.2f}", border=1, align="R")
            pdf.ln()
        pdf.ln(2)
        pdf.cell(165, 7, "Sub Total", border=1)
        pdf.cell(30, 7, f"{quote.get('subtotal', 0):.2f}", border=1, align="R")
        pdf.ln()
        pdf.cell(165, 7, f"CGST @ {quote.get('gst_rate', 0)/2:.2f}%", border=1)
        pdf.cell(30, 7, f"{quote.get('cgst', 0):.2f}", border=1, align="R")
        pdf.ln()
        pdf.cell(165, 7, f"SGST @ {quote.get('gst_rate', 0)/2:.2f}%", border=1)
        pdf.cell(30, 7, f"{quote.get('sgst', 0):.2f}", border=1, align="R")
        pdf.ln()
        pdf.cell(165, 7, "Transport Charges", border=1)
        pdf.cell(30, 7, f"{quote.get('transport', 0):.2f}", border=1, align="R")
        pdf.ln()
        pdf.set_font("Arial", "B", 11)
        pdf.cell(165, 9, "Grand Total", border=1)
        pdf.cell(30, 9, f"{quote.get('grand_total', 0):.2f}", border=1, align="R")
        pdf.ln(12)
        if quote.get("payment_terms"):
            pdf.set_font("Arial", "B", 10)
            pdf.cell(0, 6, "Payment Terms:", ln=True)
            pdf.set_font("Arial", "", 10)
            pdf.multi_cell(0, 5, quote.get("payment_terms"))
            pdf.ln(2)
        if quote.get("conditions"):
            pdf.set_font("Arial", "B", 10)
            pdf.cell(0, 6, "Conditions:", ln=True)
            pdf.set_font("Arial", "", 10)
            pdf.multi_cell(0, 5, quote.get("conditions"))
        pdf.output(path)
        return path

    def export_word(self, quote):
        filename = f"{quote['quote_no'].replace(' ', '_')}.docx"
        path = os.path.join(EXPORT_DIR, filename)
        doc = Document()
        doc.add_heading(COMPANY_NAME, level=0)
        for line in COMPANY_DETAILS.split("\n"):
            doc.add_paragraph(line)
        doc.add_paragraph(f"GSTN {GSTN}")
        doc.add_paragraph("\nQUOTATION\n")
        table = doc.add_table(rows=4, cols=2)
        table.style = "Table Grid"
        table.cell(0, 0).text = "To"
        table.cell(0, 1).text = f"Quotation no.: {quote.get('quote_no','')}"
        table.cell(1, 0).text = f"{quote.get('customer_name','')}\n{quote.get('customer_address','')}\nMob: {quote.get('customer_mobile','')}"
        table.cell(1, 1).text = f"Date: {quote.get('date','')}\nGST %: {quote.get('gst_rate',0)}\nTransport: {quote.get('transport',0):.2f}"
        table.cell(2, 0).text = ""
        table.cell(2, 1).text = ""
        table.cell(3, 0).text = ""
        table.cell(3, 1).text = ""
        doc.add_paragraph()
        items_table = doc.add_table(rows=1, cols=6)
        items_table.style = "Table Grid"
        hdr_cells = items_table.rows[0].cells
        hdr_cells[0].text = "Sr. No."
        hdr_cells[1].text = "Name of Item"
        hdr_cells[2].text = "HSN Code"
        hdr_cells[3].text = "Qty"
        hdr_cells[4].text = "Rate"
        hdr_cells[5].text = "Total Amount"
        for idx, item in enumerate(quote.get("items", []), start=1):
            row = items_table.add_row().cells
            row[0].text = str(idx)
            row[1].text = item["name"]
            row[2].text = item.get("hsn", "")
            row[3].text = str(item.get("qty", 0))
            row[4].text = f"{item.get('rate', 0):.2f}"
            row[5].text = f"{item.get('amount', 0):.2f}"
        doc.add_paragraph(f"Sub Total: {quote.get('subtotal', 0):.2f}")
        doc.add_paragraph(f"CGST @ {quote.get('gst_rate', 0)/2:.2f}%: {quote.get('cgst', 0):.2f}")
        doc.add_paragraph(f"SGST @ {quote.get('gst_rate', 0)/2:.2f}%: {quote.get('sgst', 0):.2f}")
        doc.add_paragraph(f"Transport Charges: {quote.get('transport', 0):.2f}")
        doc.add_paragraph(f"Grand Total: {quote.get('grand_total', 0):.2f}")
        if quote.get("payment_terms"):
            doc.add_paragraph("Payment Terms:")
            doc.add_paragraph(quote.get("payment_terms", ""))
        if quote.get("conditions"):
            doc.add_paragraph("Conditions:")
            doc.add_paragraph(quote.get("conditions", ""))
        doc.save(path)
        return path

    def export_excel(self, quote):
        filename = f"{quote['quote_no'].replace(' ', '_')}.xlsx"
        path = os.path.join(EXPORT_DIR, filename)
        rows = [
            {
                "Sr. No.": idx,
                "Name of Item": item["name"],
                "HSN Code": item.get("hsn", ""),
                "Qty": item.get("qty", 0),
                "Rate": item.get("rate", 0),
                "Total Amount": item.get("amount", 0),
            }
            for idx, item in enumerate(quote.get("items", []), start=1)
        ]
        df = pd.DataFrame(rows)
        with pd.ExcelWriter(path, engine="openpyxl") as writer:
            df.to_excel(writer, index=False, sheet_name="Quotation")
            workbook = writer.book
            worksheet = writer.sheets["Quotation"]
            worksheet.cell(row=1, column=8, value="Quotation No:")
            worksheet.cell(row=1, column=9, value=quote.get("quote_no", ""))
            worksheet.cell(row=2, column=8, value="Date:")
            worksheet.cell(row=2, column=9, value=quote.get("date", ""))
            worksheet.cell(row=3, column=8, value="GST %:")
            worksheet.cell(row=3, column=9, value=quote.get("gst_rate", 0))
            worksheet.cell(row=4, column=8, value="Transport:")
            worksheet.cell(row=4, column=9, value=quote.get("transport", 0))
            worksheet.cell(row=6, column=8, value="Sub Total")
            worksheet.cell(row=6, column=9, value=quote.get("subtotal", 0))
            worksheet.cell(row=7, column=8, value="CGST")
            worksheet.cell(row=7, column=9, value=quote.get("cgst", 0))
            worksheet.cell(row=8, column=8, value="SGST")
            worksheet.cell(row=8, column=9, value=quote.get("sgst", 0))
            worksheet.cell(row=9, column=8, value="Grand Total")
            worksheet.cell(row=9, column=9, value=quote.get("grand_total", 0))
            if quote.get("payment_terms"):
                worksheet.cell(row=11, column=8, value="Payment Terms")
                worksheet.cell(row=12, column=8, value=quote.get("payment_terms"))
            if quote.get("conditions"):
                worksheet.cell(row=14, column=8, value="Conditions")
                worksheet.cell(row=15, column=8, value=quote.get("conditions"))
        return path


if __name__ == "__main__":
    app = QuoteApp()
    app.mainloop()
