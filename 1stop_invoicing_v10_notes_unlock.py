import os, csv, json, datetime, traceback, sys, time
import tkinter as tk
from tkinter import ttk, messagebox, filedialog

# ------------------------------ Version ------------------------------
VERSION   = "v9.6 — Ad‑hoc => CASH SALE + bugfix"
APP_TITLE = f"1 STOP PLUMBING — Invoicing ({VERSION})"

# ---------- Startup guard ----------
def _fatal_popup(msg: str):
    try:
        root = tk.Tk(); root.withdraw()
        messagebox.showerror("Startup Error", msg)
    except Exception:
        pass
    sys.exit(1)

try:
    from reportlab.lib.pagesizes import A4, A7
    from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle
    from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle as RLParagraphStyle
    from reportlab.lib.units import mm
    from reportlab.lib import colors
    from openpyxl import Workbook, load_workbook
    from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
    from openpyxl.utils import get_column_letter
except Exception as e:
    _fatal_popup(
        "Missing libraries.\n\nRun this once in Command Prompt:\n\n"
        "  py -m pip install reportlab openpyxl pywin32\n\nDetails:\n" + str(e)
    )

# ------------------------------ Constants ------------------------------
START_ROWS  = 20
VAT_RATE    = 0.20

SETTINGS_FN = "settings.json"
INDEX_CSV   = "invoices.csv"
INDEX_XLSX  = os.path.join("data", "invoices_index.xlsx")
REPORT_XLSX = os.path.join("data", "invoices_report.xlsx")
PDF_ROOT    = os.path.join("data", "invoices")
PAYMENTS_CSV= os.path.join("data", "account_payments.csv")

DEFAULT_SETTINGS = {
    "customers_file": "",
    "pricelist_file": "",
    "invoice_start": 1,
    "smtp": {
        "enabled": False,
        "host": "smtp.gmail.com",
        "port": 587,
        "use_ssl": False,
        "username": "",
        "app_password": "",
        "from_name": "1 Stop Plumbing",
        "from_email": ""
    }
}

ACCOUNT_TYPES   = ["ACCOUNT", "CASH ACCOUNT", "CASH SALE", "BATHROOM CUSTOMER"]
ACCOUNTS_ORDER  = ["ACCOUNT", "CASH ACCOUNT", "CASH SALE", "BATHROOM CUSTOMER"]
PAYMENT_METHODS = ["", "BACS", "Credit Card", "Cash", "Cheque"]

EMAIL_MODE = "silent_then_preview"

# ------------------------------ Helpers -------------------------------
def ensure_dir_for(path):
    d = os.path.dirname(path)
    if d: os.makedirs(d, exist_ok=True)

def load_json(fn, default):
    if os.path.exists(fn):
        try:
            with open(fn, "r", encoding="utf-8") as f:
                return json.load(f)
        except Exception:
            pass
    return default

def save_json(fn, obj):
    ensure_dir_for(fn)
    with open(fn, "w", encoding="utf-8") as f:
        json.dump(obj, f, indent=2)

def money_to_float(s):
    try: return float(str(s).replace("£","").replace(",","").strip())
    except: return 0.0

def month_key_from_date_str(date_s: str):
    try:
        d = datetime.date.fromisoformat(date_s)
    except Exception:
        try:
            d = datetime.datetime.strptime(date_s, "%d/%m/%Y").date()
        except Exception:
            d = datetime.date.today()
    return d.strftime("%Y-%m"), d

def is_current_month(date_obj: datetime.date):
    today = datetime.date.today()
    return (date_obj.year == today.year) and (date_obj.month == today.month)

# ---------------------- Excel index + numbering -----------------------
def ensure_index_workbook():
    ensure_dir_for(INDEX_XLSX)
    if not os.path.exists(INDEX_XLSX):
        wb = Workbook()
        ws = wb.active
        ws.title = "Invoices"
        ws.append(["Inv No","Name","Date","Reference","Account Type","Total","JSON Path","PDF Path"])
        wb.save(INDEX_XLSX)

def read_existing_invoice_numbers():
    ensure_index_workbook()
    wb = load_workbook(INDEX_XLSX)
    ws = wb.active
    nums = set()
    for row in ws.iter_rows(min_row=2, values_only=True):
        try:
            n = int(str(row[0]).strip()); nums.add(n)
        except Exception:
            pass
    wb.close()
    return nums

def next_available_number(used, start):
    try: n = int(start)
    except Exception: n = 1
    n = max(n, 1)
    while n in used:
        n += 1
    return n

def upsert_invoice_in_excel(inv_no, name, date_str, ref, acc_type, total, json_path, pdf_path):
    ensure_index_workbook()
    wb = load_workbook(INDEX_XLSX)
    ws = wb.active
    found = None
    for r in range(2, ws.max_row + 1):
        v = ws.cell(row=r, column=1).value
        try:
            if int(str(v).strip()) == int(inv_no):
                found = r; break
        except Exception:
            continue
    rowvals = [int(inv_no), name, date_str, ref, acc_type, f"{float(total):.2f}", json_path, pdf_path]
    if found:
        for c, val in enumerate(rowvals, start=1):
            ws.cell(row=found, column=c, value=val)
    else:
        ws.append(rowvals)
    wb.save(INDEX_XLSX); wb.close()

# --------------------------- CSV log (upsert) -------------------------
def upsert_index_row_csv(row):
    ensure_dir_for(INDEX_CSV)
    rows = []
    fieldnames = [
        "invoice_no","date","customer","acctype","reference","subtotal","vat","total","emailed",
        "delivery_note","pdf_path","json_path",
        "payment_method","payment_amount","balance_due","payment_status"
    ]
    if os.path.exists(INDEX_CSV):
        with open(INDEX_CSV, "r", encoding="utf-8", newline="") as f:
            rows = list(csv.DictReader(f))
    inv_no_str = str(row["invoice_no"])
    updated = False
    for r in rows:
        if str(r.get("invoice_no","")).strip() == inv_no_str:
            r.update({k: str(v) for k,v in row.items()})
            updated = True
            break
    if not updated:
        rows.append({k: str(v) for k,v in row.items()})
    for attempt in range(6):
        try:
            with open(INDEX_CSV, "w", encoding="utf-8", newline="") as f:
                w = csv.DictWriter(f, fieldnames=fieldnames)
                w.writeheader(); w.writerows(rows)
            break
        except PermissionError:
            if attempt == 5:
                try:
                    messagebox.showwarning("CSV locked",
                        "Couldn't update invoices.csv (likely open in Excel).\n"
                        "The invoice was still processed and added to the Excel index.")
                except Exception:
                    pass
                break
            time.sleep(0.5)

# ------------------------ Data source helpers -------------------------
def _ensure_csv_exists(path, headers):
    if not path: return
    if not os.path.exists(path):
        ensure_dir_for(path)
        with open(path, "w", encoding="utf-8", newline="") as f:
            csv.writer(f).writerow(headers)

def read_customers(path):
    out = []
    if not path or not os.path.exists(path): return out
    with open(path, "r", encoding="utf-8-sig", newline="") as f:
        r = csv.DictReader(f)
        for row in r:
            name = (row.get("Name") or "").strip()
            if not name: continue
            out.append({
                "Name": name,
                "Email": (row.get("Email") or "").strip(),
                "Phone": (row.get("Phone") or "").strip(),
                "Address": (row.get("Address") or "").replace("\\n","\n").strip(),
                "Postcode": (row.get("Postcode") or "").strip(),
                "AccType": (row.get("AccType") or "ACCOUNT").strip()
            })
    return out

def append_or_update_customer(path, data):
    rows = []
    if os.path.exists(path):
        with open(path, "r", encoding="utf-8-sig", newline="") as f:
            rows = list(csv.DictReader(f))
        for r in rows:
            if r.get("Name","").strip().lower() == data["Name"].strip().lower():
                r.update(data); break
        else:
            rows.append(data)
    else:
        rows.append(data)
    ensure_dir_for(path)
    with open(path, "w", encoding="utf-8", newline="") as f:
        w = csv.DictWriter(f, fieldnames=["Name","Email","Phone","Address","Postcode","AccType"])
        w.writeheader(); w.writerows(rows)

def read_pricelist(path):
    out = []
    if not path or not os.path.exists(path): return out
    with open(path, "r", encoding="utf-8-sig", newline="") as f:
        r = csv.DictReader(f)
        for row in r:
            d = (row.get("Description") or "").strip()
            if not d: continue
            out.append({"Description": d, "Price": money_to_float(row.get("Price",""))})
    return out

def append_item_to_pricelist(path, data):
    exists = os.path.exists(path)
    ensure_dir_for(path)
    with open(path, "a", encoding="utf-8", newline="") as f:
        w = csv.DictWriter(f, fieldnames=["Description","Price"])
        if not exists: w.writeheader()
        w.writerow(data)

# ============================== App ===================================
class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title(APP_TITLE)
        try:
            self.state("zoomed")
        except Exception:
            try: self.attributes("-zoomed", True)
            except Exception: pass
        self.minsize(1200, 740)

        ensure_index_workbook()
        settings = load_json(SETTINGS_FN, DEFAULT_SETTINGS.copy()); changed = False
        if not settings.get("customers_file"):
            settings["customers_file"] = os.path.abspath("customers.csv"); changed = True
        if not settings.get("pricelist_file"):
            settings["pricelist_file"] = os.path.abspath("pricelist.csv"); changed = True
        if "smtp" not in settings:
            settings["smtp"] = DEFAULT_SETTINGS["smtp"].copy(); changed = True
        if "invoice_start" not in settings:
            settings["invoice_start"] = DEFAULT_SETTINGS["invoice_start"]; changed = True
        if changed: save_json(SETTINGS_FN, settings)
        self.settings = settings

        _ensure_csv_exists(self.settings["customers_file"],
                           ["Name","Email","Phone","Address","Postcode","AccType"])
        _ensure_csv_exists(self.settings["pricelist_file"],
                           ["Description","Price"])
        _ensure_csv_exists(PAYMENTS_CSV, ["Date","Customer","Method","Amount","Notes","Printed"])

        self.customers = read_customers(self.settings.get("customers_file",""))
        self.customer_by_name = {c["Name"]: c for c in self.customers}
        self.pricelist = read_pricelist(self.settings.get("pricelist_file",""))

        self.is_existing_invoice = False
        self.readonly_mode = False
        self._auto_readonly = False
        self._manual_unlock = False

        self._build_menu()
        self._build_layout()
        self._recalc_all()
        self._update_lock_button()
        self.report_callback_exception = self._err_popup

    # ------------------------- UI Build --------------------------------
    def _build_menu(self):
        m = tk.Menu(self); self.config(menu=m)
        f = tk.Menu(m, tearoff=0)
        f.add_command(label="Settings…", command=self._open_settings)
        f.add_separator()
        f.add_command(label="Open Invoice (JSON)…", command=self._open_invoice_json)
        f.add_separator()
        f.add_command(label="Generate Report", command=self._generate_report)
        f.add_command(label="Open Report", command=self._open_report)
        f.add_separator()
        f.add_command(label="Exit", command=self.destroy)
        m.add_cascade(label="File", menu=f)

        t = tk.Menu(m, tearoff=0)
        t.add_command(label="Account Slip…", command=self._account_slip_popup)
        m.add_cascade(label="Tools", menu=t)

    def _build_layout(self):
        paned = ttk.PanedWindow(self, orient="horizontal"); paned.pack(fill="both", expand=True, padx=10, pady=8)
        left = ttk.Frame(paned); right = ttk.Frame(paned, width=560)
        paned.add(left, weight=3); paned.add(right, weight=2)

        # Header
        self.lock_banner = tk.StringVar(value="")
        banner = ttk.Label(left, textvariable=self.lock_banner, foreground="#b71c1c")
        banner.pack(fill="x")

        hdr = ttk.LabelFrame(left, text="Invoice Header", padding=10); hdr.pack(fill="x")
        ttk.Label(hdr, text="Invoice No:").grid(row=0, column=0, sticky="w")
        initial_no = next_available_number(read_existing_invoice_numbers(), self.settings.get("invoice_start", 1))
        self.inv_no_var = tk.StringVar(value=str(initial_no))
        self.inv_no_entry = ttk.Entry(hdr, textvariable=self.inv_no_var, width=10)
        self.inv_no_entry.grid(row=0, column=1, sticky="w", padx=(0,15))
        ttk.Label(hdr, text="Date:").grid(row=0, column=2, sticky="w")
        self.date_var = tk.StringVar(value=datetime.date.today().strftime("%Y-%m-%d"))
        self.date_entry = ttk.Entry(hdr, textvariable=self.date_var, width=14)
        self.date_entry.grid(row=0, column=3, sticky="w", padx=(0,15))
        ttk.Label(hdr, text="Reference:").grid(row=0, column=4, sticky="w")
        self.ref_var = tk.StringVar()
        self.ref_entry = ttk.Entry(hdr, textvariable=self.ref_var, width=28)
        self.ref_entry.grid(row=0, column=5, sticky="w")
        # Lock/Unlock toggle
        self.lock_btn = ttk.Button(hdr, text="🔒 Locked", command=self._toggle_lock)
        self.lock_btn.grid(row=0, column=6, padx=(10,0), sticky="e")

        # Customer
        cust = ttk.LabelFrame(left, text="Customer", padding=10); cust.pack(fill="x", pady=(8,0))
        ttk.Label(cust, text="Name:").grid(row=0, column=0, sticky="w")
        self.cust_name = tk.StringVar()
        self.cust_name_cb = ttk.Combobox(cust, textvariable=self.cust_name, width=35,
                                         values=[c["Name"] for c in self.customers])
        self.cust_name_cb.grid(row=0, column=1, sticky="w", padx=(0,15))
        self.cust_name_cb.bind("<<ComboboxSelected>>", lambda e: self._apply_customer())

        ttk.Label(cust, text="Email:").grid(row=0, column=2, sticky="w")
        self.cust_email = tk.StringVar()
        self.cust_email_entry = ttk.Entry(cust, textvariable=self.cust_email, width=35)
        self.cust_email_entry.grid(row=0, column=3, sticky="w")

        ttk.Label(cust, text="Address:").grid(row=1, column=0, sticky="nw", pady=(6,0))
        self.cust_address = tk.Text(cust, width=78, height=3)
        self.cust_address.grid(row=1, column=1, columnspan=3, sticky="we", pady=(6,0))

        ttk.Label(cust, text="Phone:").grid(row=2, column=0, sticky="w", pady=(6,0))
        self.cust_phone = tk.StringVar()
        self.cust_phone_entry = ttk.Entry(cust, textvariable=self.cust_phone, width=20)
        self.cust_phone_entry.grid(row=2, column=1, sticky="w", pady=(6,0))
        ttk.Label(cust, text="Postcode:").grid(row=2, column=2, sticky="w", pady=(6,0))
        self.cust_postcode = tk.StringVar()
        self.cust_postcode_entry = ttk.Entry(cust, textvariable=self.cust_postcode, width=20)
        self.cust_postcode_entry.grid(row=2, column=3, sticky="w", pady=(6,0))

        ttk.Button(cust, text="Add New Customer", command=self._add_customer_popup).grid(row=0, column=4, padx=(15,0))

        # Line items
        items = ttk.LabelFrame(left, text="Line Items", padding=10); items.pack(fill="both", expand=True, pady=(8,0))
        hdrrow = ttk.Frame(items); hdrrow.pack(fill="x")
        for i, col in enumerate(("Qty","Description","Unit Price","Line Total","")):
            ttk.Label(hdrrow, text=col).grid(row=0, column=i, sticky="w", padx=(0,8))
        ttk.Button(hdrrow, text="Clear All", command=self._clear_all_rows).grid(row=0, column=5, sticky="e", padx=(6,0))
        ttk.Button(hdrrow, text="Paste Rows", command=self._paste_rows_from_clipboard).grid(row=0, column=6, sticky="e", padx=(6,0))

        canvas = tk.Canvas(items, highlightthickness=0); canvas.pack(side="left", fill="both", expand=True)
        vsb = ttk.Scrollbar(items, orient="vertical", command=canvas.yview); vsb.pack(side="right", fill="y")
        canvas.configure(yscrollcommand=vsb.set)
        self.table_frame = ttk.Frame(canvas); win = canvas.create_window((0,0), window=self.table_frame, anchor="nw")
        self.table_frame.bind("<Configure>", lambda e: (canvas.configure(scrollregion=canvas.bbox("all")),
                                                       canvas.itemconfigure(win, width=canvas.winfo_width())))
        self.item_rows = []; self._reset_rows(START_ROWS)

        # Totals + Payment
        bottom = ttk.Frame(left); bottom.pack(fill="x", pady=(8,0))

        # Totals (right)
        totals = ttk.Frame(bottom); totals.pack(side="right")
        self.subtotal_var = tk.StringVar(value="0.00")
        self.vat_var      = tk.StringVar(value="0.00")
        self.total_var    = tk.StringVar(value="0.00")
        def trow(lbl, var):
            r = ttk.Frame(totals); r.pack(fill="x")
            ttk.Label(r, text=lbl, width=16).pack(side="left")
            ttk.Label(r, textvariable=var, width=12, anchor="e").pack(side="right")
        trow("Subtotal:", self.subtotal_var)
        trow(f"VAT ({int(VAT_RATE*100)}%):", self.vat_var)
        trow("Grand Total:", self.total_var)

        # Big BALANCE banner just under totals
        self.balance_var = tk.StringVar(value="0.00")
        self.balance_banner = tk.Label(
            totals, text="BALANCE £0.00", font=("Segoe UI", 12, "bold"),
            bd=1, relief="solid", padx=8, pady=4
        )
        self.balance_banner.pack(fill="x", pady=(8,0))

        # Payment (left of totals)
        pay = ttk.LabelFrame(bottom, text="Payment", padding=8); pay.pack(side="left")
        ttk.Label(pay, text="Method:").grid(row=0, column=0, sticky="w")
        self.pay_method = tk.StringVar(value=PAYMENT_METHODS[0])
        self.pay_method_cb = ttk.Combobox(pay, values=PAYMENT_METHODS, textvariable=self.pay_method, width=14, state="readonly")
        self.pay_method_cb.grid(row=0, column=1, sticky="w", padx=(4,12))

        ttk.Label(pay, text="Amount (£):").grid(row=0, column=2, sticky="w")
        self.pay_amount = tk.StringVar(value="0.00")
        self.pay_amount_entry = ttk.Entry(pay, textvariable=self.pay_amount, width=12)
        self.pay_amount_entry.grid(row=0, column=3, sticky="w", padx=(4,8))
        ttk.Button(pay, text="Full Amount", command=self._payment_full_amount).grid(row=0, column=4, sticky="w")

        self.pay_amount.trace_add("write", lambda *_: self._recalc_balance())
        self.total_var.trace_add("write", lambda *_: self._recalc_balance())

        # Notes (below payment, left side)
        notes = ttk.LabelFrame(bottom, text="Notes (prints on invoice)", padding=8)
        notes.pack(side="left", padx=(12,0))
        self.notes_txt = tk.Text(notes, width=46, height=5, wrap="word")
        self.notes_txt.grid(row=0, column=0)
        
        # Process buttons
        act = ttk.Frame(left); act.pack(fill="x", pady=(8,0))
        self.btn_process      = ttk.Button(act, text="Process", command=lambda: self._process(email=True, print_copies=0, delivery=False))
        self.btn_processprint = ttk.Button(act, text="Process / Print", command=lambda: self._process(email=True, print_copies=1, delivery=False))
        self.btn_processdel   = ttk.Button(act, text="Process / Delivery", command=lambda: self._process(email=True, print_copies=1, delivery=True))
        self.btn_process.pack(side="left"); self.btn_processprint.pack(side="left", padx=6); self.btn_processdel.pack(side="left")

        # RIGHT SIDE: Notebook (Price List + Invoice Log + Payments Log)
        nb_right = ttk.Notebook(right); nb_right.pack(fill="both", expand=True)

        # Price list tab
        pr = ttk.Frame(nb_right, padding=10); nb_right.add(pr, text="Price List")
        top = ttk.Frame(pr); top.pack(fill="x")
        ttk.Button(top, text="Reload", command=self._reload_pricelist).pack(side="left")
        ttk.Label(top, text="  Search:").pack(side="left")
        self.search_var = tk.StringVar(); ttk.Entry(top, textvariable=self.search_var, width=28).pack(side="left")
        ttk.Button(top, text="Add New Item", command=self._add_item_popup).pack(side="right")
        self.search_var.trace_add("write", lambda *_: self._refresh_pricelist_view())

        self.pl_tree = ttk.Treeview(pr, columns=("Description","Price"), show="headings", height=22)
        self.pl_tree.heading("Description", text="Description"); self.pl_tree.column("Description", width=360, anchor="w")
        self.pl_tree.heading("Price", text="Price"); self.pl_tree.column("Price", width=110, anchor="e")
        self.pl_tree.pack(fill="both", expand=True, pady=(8,0))
        self.pl_tree.bind("<Double-1>", lambda e: self._add_selected_pricelist())
        self._refresh_pricelist_view()

        # Invoice Log tab
        log = ttk.Frame(nb_right, padding=10); nb_right.add(log, text="Invoice Log")
        ltop = ttk.Frame(log); ltop.pack(fill="x")
        ttk.Button(ltop, text="Refresh", command=self._load_invoice_log).pack(side="left")
        ttk.Label(ltop, text="  Search:").pack(side="left")
        self.log_search = tk.StringVar(); ttk.Entry(ltop, textvariable=self.log_search, width=28).pack(side="left")
        self.log_search.trace_add("write", lambda *_: self._filter_invoice_log())

        cols = ("Inv","Date","Customer","Reference","TotalInc","Balance","OpenPDF")
        self.log_tree = ttk.Treeview(log, columns=cols, show="headings", height=22)
        for c, w, anchor in (
            ("Inv",80,"center"),
            ("Date",100,"center"),
            ("Customer",220,"w"),
            ("Reference",180,"w"),
            ("TotalInc",100,"e"),
            ("Balance",100,"e"),
            ("OpenPDF",90,"center"),
        ):
            self.log_tree.heading(c, text=c); self.log_tree.column(c, width=w, anchor=anchor)
        self.log_tree.pack(fill="both", expand=True, pady=(8,0))
        self.log_tree.bind("<Double-1>", self._open_from_log)  # opens JSON on double‑click
        self.log_tree.bind("<Button-1>", self._log_click_open_pdf)  # single click on 'Open' cell
        self._log_paths = {}  # iid -> {"json": path, "pdf": path}
        self._load_invoice_log()

        # Payments Log tab
        paytab = ttk.Frame(nb_right, padding=10); nb_right.add(paytab, text="Payments Log")
        ptop = ttk.Frame(paytab); ptop.pack(fill="x")
        ttk.Button(ptop, text="Refresh", command=self._load_payments_log).pack(side="left")
        ttk.Label(ptop, text="  Search:").pack(side="left")
        self.pay_search = tk.StringVar(); ttk.Entry(ptop, textvariable=self.pay_search, width=28).pack(side="left")
        self.pay_search.trace_add("write", lambda *_: self._filter_payments_log())

        pcols = ("Date","Customer","Method","Amount","Notes")
        self.pay_tree = ttk.Treeview(paytab, columns=pcols, show="headings", height=22)
        for c, w, anchor in (("Date",100,"center"),("Customer",200,"w"),("Method",100,"center"),
                             ("Amount",100,"e"),("Notes",240,"w")):
            self.pay_tree.heading(c, text=c); self.pay_tree.column(c, width=w, anchor=anchor)
        self.pay_tree.pack(fill="both", expand=True, pady=(8,0))
        self._load_payments_log()

    # --------------------------- Rows & maths --------------------------
    def _reset_rows(self, n):
        for w in self.table_frame.winfo_children(): w.destroy()
        self.item_rows.clear()
        for _ in range(n):
            self._add_blank_row()

    def _bind_paste(self, entry_widget, start_index):
        # Intercept Ctrl+V and <<Paste>> to support multi‑row paste from Excel
        def handler(event):
            try:
                txt = self.clipboard_get()
            except Exception:
                return
            if ("\n" in txt) or ("\t" in txt):
                self._paste_rows_from_clipboard(start_index)
                return "break"  # stop default paste
            # otherwise default paste allowed
        entry_widget.bind("<<Paste>>", handler, add="+")
        entry_widget.bind("<Control-v>", handler, add="+")
        entry_widget.bind("<Control-V>", handler, add="+")

    def _add_blank_row(self):
        r = len(self.item_rows)
        qv = tk.StringVar(); upv = tk.StringVar(); dv = tk.StringVar()
        e_qty  = ttk.Entry(self.table_frame, textvariable=qv, width=6);  e_qty.grid(row=r, column=0, padx=(0,8), pady=2, sticky="w")
        e_desc = ttk.Entry(self.table_frame, textvariable=dv, width=72); e_desc.grid(row=r, column=1, padx=(0,8), pady=2, sticky="we")
        e_unit = ttk.Entry(self.table_frame, textvariable=upv, width=12); e_unit.grid(row=r, column=2, padx=(0,8), pady=2, sticky="w")
        l_tot  = ttk.Label(self.table_frame, text="0.00", width=14, anchor="e"); l_tot.grid(row=r, column=3, padx=(0,8), pady=2, sticky="w")
        btn = ttk.Button(self.table_frame, text="–", width=2, command=lambda idx=r: self._clear_row(idx))
        btn.grid(row=r, column=4, padx=(0,8), pady=2, sticky="w")
        for var in (qv, upv, dv):
            var.trace_add("write", lambda *_: (self._recalc_all(), self._maybe_add_more_rows()))
        self._bind_paste(e_desc, r)
        self.item_rows.append({"qty":qv, "desc_var":dv, "desc":e_desc, "unit":upv, "total_lbl":l_tot, "btn":btn})

    def _clear_row(self, idx: int):
        if 0 <= idx < len(self.item_rows):
            row = self.item_rows[idx]
            row["qty"].set(""); row["desc_var"].set("")
            try: row["desc"].delete(0, "end")
            except Exception: pass
            row["unit"].set(""); row["total_lbl"].configure(text="0.00")
            self._recalc_all()

    def _clear_all_rows(self):
        for i in range(len(self.item_rows)): self._clear_row(i)

    def _row_is_filled(self, row):
        return bool((row["desc_var"].get() or "").strip() or money_to_float(row["qty"].get()) or money_to_float(row["unit"].get()))

    def _maybe_add_more_rows(self):
        if self.item_rows and self._row_is_filled(self.item_rows[-1]):
            self._add_blank_row()

    def _recalc_all(self):
        subtotal = 0.0
        for row in self.item_rows:
            try: qty = float(row["qty"].get() or 0)
            except: qty = 0.0
            unit = money_to_float(row["unit"].get())
            line = qty * unit; subtotal += line
            row["total_lbl"].configure(text=f"{line:,.2f}")
        vat = subtotal * VAT_RATE; total = subtotal + vat
        self.subtotal_var.set(f"{subtotal:,.2f}"); self.vat_var.set(f"{vat:,.2f}"); self.total_var.set(f"{total:,.2f}")
        self._recalc_balance()

    # ----------------------- Payment helpers ---------------------------
    def _payment_full_amount(self):
        total = money_to_float(self.total_var.get())
        self.pay_amount.set(f"{total:.2f}"); self._recalc_balance()

    def _recalc_balance(self):
        total = money_to_float(self.total_var.get())
        paid  = money_to_float(self.pay_amount.get())
        bal   = total - paid
        self.balance_var.set(f"{bal:,.2f}")

        # Update big banner styling
        if abs(bal) < 0.005:
            text = "PAID IN FULL"
            bg, fg = "#C8E6C9", "#1B5E20"
        elif bal > 0:
            text = f"BALANCE DUE £{bal:,.2f}"
            bg, fg = "#FFF59D", "#000000"
        else:
            text = f"CREDIT £{abs(bal):,.2f}"
            bg, fg = "#B3E5FC", "#01579B"
        self.balance_banner.configure(text=text, bg=bg, fg=fg)

    # ----------------------- Multi‑paste -------------------------------
    def _paste_rows_from_clipboard(self, start_index=None):
        # Pull clipboard; parse Excel-like text (rows separated by \n, cells by \t)
        try:
            raw = self.clipboard_get()
        except Exception:
            messagebox.showwarning("Paste", "Clipboard is empty or not accessible."); return
        lines = [ln.strip() for ln in raw.splitlines() if ln.strip()]
        if not lines:
            return

        # If called from button, start at first empty row
        if start_index is None:
            start_index = 0
            for i, r in enumerate(self.item_rows):
                if not self._row_is_filled(r):
                    start_index = i; break

        def try_float(x):
            try:
                return float(str(x).replace("£","").strip())
            except Exception:
                return None

        i = start_index
        for ln in lines:
            cells = [c.strip() for c in ln.split("\t")]
            qty, desc, price = "", "", ""

            if len(cells) >= 3:
                # qty | description | price
                q = try_float(cells[0]); p = try_float(cells[-1])
                if q is not None: qty = str(q)
                if p is not None: price = f"{p:.2f}"
                desc = " ".join(cells[1:-1]) if len(cells) > 2 else ""
            elif len(cells) == 2:
                # either desc | price  OR  qty | desc
                q = try_float(cells[0]); p = try_float(cells[1])
                if q is not None and p is None:
                    qty = str(q); desc = cells[1]
                elif q is None and p is not None:
                    desc = cells[0]; price = f"{p:.2f}"
                else:
                    # fallback: treat both as description parts
                    desc = " ".join(cells)
            else:
                desc = cells[0]

            if i >= len(self.item_rows):
                self._add_blank_row()
            row = self.item_rows[i]
            if qty:  row["qty"].set(qty)
            if desc: row["desc"].delete(0,"end"); row["desc"].insert(0, desc); row["desc_var"].set(desc)
            if price:row["unit"].set(price)
            i += 1

        self._recalc_all()

    # ----------------------- Pricelist interactions --------------------
    def _reload_pricelist(self):
        self.pricelist = read_pricelist(self.settings.get("pricelist_file",""))
        self._refresh_pricelist_view()
        messagebox.showinfo("Price List", f"Loaded {len(self.pricelist)} items.")

    def _refresh_pricelist_view(self):
        q = self.search_var.get().strip().lower()
        self.pl_tree.delete(*self.pl_tree.get_children())
        for it in self.pricelist:
            if q and (q not in it["Description"].lower() and q not in f"{it['Price']:.2f}"):
                continue
            self.pl_tree.insert("", "end", values=(it["Description"], f"{it['Price']:.2f}"))

    def _add_selected_pricelist(self):
        sel = self.pl_tree.selection()
        if not sel: return
        desc, price_str = self.pl_tree.item(sel[0], "values")
        price = money_to_float(price_str)
        self._add_item_next_row(desc, price)

    def _add_item_next_row(self, desc, price):
        for row in self.item_rows:
            if not self._row_is_filled(row):
                row["qty"].set("1")
                row["desc"].delete(0,"end"); row["desc"].insert(0, desc); row["desc_var"].set(desc)
                row["unit"].set(f"{price:.2f}"); self._recalc_all(); return
        self._add_blank_row()
        self.item_rows[-1]["qty"].set("1")
        self.item_rows[-1]["desc"].delete(0,"end"); self.item_rows[-1]["desc"].insert(0, desc); self.item_rows[-1]["desc_var"].set(desc)
        self.item_rows[-1]["unit"].set(f"{price:.2f}"); self._recalc_all()

    # ---------- Add new item popup ----------
    def _add_item_popup(self):
        if not self.settings.get("pricelist_file"):
            messagebox.showwarning("No price list CSV", "Pick a pricelist.csv in Settings first."); return
        win = tk.Toplevel(self); win.title("Add New Item")
        frm = ttk.Frame(win, padding=10); frm.pack(fill="both", expand=True)
        ttk.Label(frm, text="Description:").grid(row=0, column=0, sticky="w", padx=(0,6), pady=2)
        desc_var = tk.StringVar(); ttk.Entry(frm, textvariable=desc_var, width=42).grid(row=0, column=1, pady=2)
        ttk.Label(frm, text="Price:").grid(row=1, column=0, sticky="w", padx=(0,6), pady=2)
        price_var = tk.StringVar(); ttk.Entry(frm, textvariable=price_var, width=18).grid(row=1, column=1, sticky="w", pady=2)
        def save_item():
            desc = (desc_var.get() or "").strip()
            if not desc: messagebox.showerror("Missing", "Description is required."); return
            try: price = float(str(price_var.get()).replace("£","").strip() or 0)
            except ValueError: messagebox.showerror("Invalid", "Price must be a number."); return
            append_item_to_pricelist(self.settings["pricelist_file"], {"Description": desc, "Price": f"{price:.2f}"})
            self.pricelist = read_pricelist(self.settings["pricelist_file"]); self._refresh_pricelist_view()
            win.destroy(); messagebox.showinfo("Saved", f"Added item: {desc} (£{price:.2f})")
        btns = ttk.Frame(frm); btns.grid(row=2, column=0, columnspan=2, pady=(8,0))
        ttk.Button(btns, text="Save", command=save_item).pack(side="left")
        ttk.Button(btns, text="Cancel", command=win.destroy).pack(side="left", padx=6)
        win.transient(self); win.grab_set(); win.focus()

    # ------------------------- Customers -------------------------------
    def _apply_customer(self):
        c = self.customer_by_name.get(self.cust_name.get().strip())
        if not c: return
        self.cust_email.set(c["Email"]); self.cust_phone.set(c["Phone"]); self.cust_postcode.set(c["Postcode"])
        self.cust_address.delete("1.0","end"); self.cust_address.insert("1.0", c["Address"])

    def _add_customer_popup(self):
        if not self.settings.get("customers_file"):
            messagebox.showwarning("No customers CSV", "Pick a customers.csv in Settings first."); return
        win = tk.Toplevel(self); win.title("Add New Customer"); frm = ttk.Frame(win, padding=10); frm.pack()
        fields = ["Name","Email","Phone","Address","Postcode","AccType"]
        vars_ = {f: tk.StringVar() for f in fields}
        for i,f in enumerate(fields):
            ttk.Label(frm, text=f+":").grid(row=i, column=0, sticky="w")
            if f=="Address":
                addr_txt = tk.Text(frm, width=40, height=3); addr_txt.grid(row=i, column=1, pady=2)
                vars_["AddressWidget"] = addr_txt
            elif f=="AccType":
                acc = ttk.Combobox(frm, state="readonly", values=ACCOUNT_TYPES, textvariable=vars_[f], width=38)
                acc.grid(row=i, column=1, pady=2); acc.set(ACCOUNT_TYPES[0])
            else:
                ttk.Entry(frm, textvariable=vars_[f], width=42).grid(row=i, column=1, pady=2)
        def save_it():
            name = vars_["Name"].get().strip()
            if not name: messagebox.showerror("Missing","Name is required."); return
            addr = vars_["AddressWidget"].get("1.0","end").strip()
            data = {"Name":name,"Email":vars_["Email"].get().strip(),"Phone":vars_["Phone"].get().strip(),
                    "Address":addr,"Postcode":vars_["Postcode"].get().strip(),
                    "AccType":vars_["AccType"].get().strip() or ACCOUNT_TYPES[0]}
            append_or_update_customer(self.settings["customers_file"], data)
            self.customers = read_customers(self.settings["customers_file"])
            self.customer_by_name = {c["Name"]: c for c in self.customers}
            self.cust_name_cb["values"] = [c["Name"] for c in self.customers]
            messagebox.showinfo("Saved", f"Saved customer: {name}"); win.destroy()
        ttk.Button(frm, text="Save", command=save_it).grid(row=len(fields), column=0, columnspan=2, pady=(6,0))

    # ---------------------------- PDF/Email/Print ----------------------
    def _invoice_paths(self, inv_no, stamp, delivery=False):
        subdir = os.path.join(PDF_ROOT, stamp); os.makedirs(subdir, exist_ok=True)
        base = os.path.join(subdir, f"INV-{str(inv_no).zfill(4)}")
        pdf = base + ("_delivery.pdf" if delivery else ".pdf")
        jsn = base + ".json"; return pdf, jsn

    def _make_pdf(self, inv_data, pdf_path, delivery=False):
        styles = getSampleStyleSheet()
        title = RLParagraphStyle("t", parent=styles["Heading1"], alignment=1, fontSize=16, spaceAfter=6)
        small = RLParagraphStyle("s", parent=styles["Normal"], fontSize=9, alignment=1)
        label = RLParagraphStyle("lbl", parent=styles["Normal"], fontSize=9, leading=11, spaceAfter=0, fontName="Helvetica-Bold")
        value = RLParagraphStyle("val", parent=styles["Normal"], fontSize=9, leading=11, spaceAfter=0)

        doc = SimpleDocTemplate(
            pdf_path, pagesize=A4, leftMargin=18*mm, rightMargin=18*mm, topMargin=16*mm, bottomMargin=16*mm
        )

        story = []

        is_credit = inv_data.get("is_credit", False)
        title_text = '<b>CREDIT NOTE</b>' if is_credit else '<b>1 Stop Plumbing</b> <font color="#39B54A"><b>& Green Energy Centre</b></font>'
        story.append(Paragraph(title_text, title))

        story.append(Paragraph("102 High Street West, Glossop, Derbyshire SK13 8BB", small))
        story.append(Paragraph("www.1stopplumbing.co.uk  Tel - 01457 858081", small))
        story.append(Paragraph("<b>DESIGN - SUPPLY - INSTALL... WE DO IT ALL!</b>", small))
        story.append(Spacer(1, 6*mm))

        if delivery:
            story.append(Paragraph('<font color="#cc0000"><b>DELIVERY NOTE</b></font>', title))
            story.append(Spacer(1, 3*mm))

        col_widths = [32*mm, 76*mm, 32*mm, 34*mm]
        addr_html = "<br/>".join(inv_data["customer"]["address"].splitlines())
        details_rows = [
            [Paragraph("CUSTOMER NAME", label), Paragraph(inv_data["customer"]["name"], value),
             Paragraph("INVOICE NUMBER", label), Paragraph(str(inv_data["invoice_no"]), value)],
            [Paragraph("ADDRESS", label), Paragraph(addr_html, value),
             Paragraph("TEL", label), Paragraph(inv_data["customer"]["phone"], value)],
            [Paragraph("POST CODE", label), Paragraph(inv_data["customer"]["postcode"], value),
             Paragraph("EMAIL", label), Paragraph(inv_data["customer"]["email"], value)],
            ["", "", Paragraph("DATE", label), Paragraph(inv_data["date"], value)],
            ["", "", Paragraph("REF", label), Paragraph(inv_data["reference"], value)],
        ]
        details = Table(details_rows, colWidths=col_widths, hAlign="LEFT")
        details.setStyle(TableStyle([
            ("LEFTPADDING",(0,0),(-1,-1),0), ("RIGHTPADDING",(0,0),(-1,-1),6),
            ("TOPPADDING",(0,0),(-1,-1),1), ("BOTTOMPADDING",(0,0),(-1,-1),1),
            ("VALIGN",(0,0),(-1,-1),"TOP"), ("ALIGN",(3,0),(3,0),"RIGHT")
        ]))
        story += [details, Spacer(1,6*mm)]

        rows = [["QTY","DESCRIPTION","EACH","PRICE"]]
        for it in inv_data["lines"]:
            qty, desc, unit = it["qty"], it["description"], it["unit_price"]
            line = qty*unit
            rows.append([qty, desc, "" if delivery else f"£{unit:,.2f}", "" if delivery else f"£{line:,.2f}"])
        items = Table(rows, colWidths=[15*mm, 118*mm, 22*mm, 25*mm])
        items.setStyle(TableStyle([
            ("GRID",(0,0),(-1,-1),0.6,colors.black),
            ("BACKGROUND",(0,0),(-1,0),colors.HexColor("#d9d9d9")),
            ("FONTNAME",(0,0),(-1,0),"Helvetica-Bold"),
            ("ALIGN",(0,1),(0,-1),"CENTER"), ("ALIGN",(2,1),(3,-1),"RIGHT"),
            ("LEFTPADDING",(0,0),(-1,-1),6), ("RIGHTPADDING",(0,0),(-1,-1),6),
        ]))
        story += [items, Spacer(1,6*mm)]

        if not delivery:
            totals = Table(
                [["SUB TOTAL", f"£{inv_data['subtotal']:,.2f}"],
                 ["VAT", f"£{inv_data['vat']:,.2f}"],
                 ["GRAND TOTAL", f"£{inv_data['total']:,.2f}"]],
                colWidths=[35*mm, 25*mm], hAlign="RIGHT"
            )
            totals.setStyle(TableStyle([
                ("ALIGN",(1,0),(1,-1),"RIGHT"),
                ("FONTNAME",(0,2),(1,2),"Helvetica-Bold"),
                ("LEFTPADDING",(0,0),(-1,-1),6), ("RIGHTPADDING",(0,0),(-1,-1),6),
            ]))
            story += [Spacer(1,8*mm), totals]

            pay = inv_data.get("payment", {})
            paid = float(pay.get("amount") or 0.0)
            if abs(paid) > 0.0001:
                bal = float(pay.get("balance_due") or (inv_data["total"] - paid))
                pm  = (pay.get("method") or "").strip()
                pay_rows = [
                    ["PAYMENT METHOD", pm],
                    ["PAID", f"£{paid:,.2f}"],
                    ["BALANCE", f"£{bal:,.2f}"] if abs(bal) > 0.0001 else ["STATUS","PAID IN FULL"],
                ]
                pay_tbl = Table(pay_rows, colWidths=[35*mm, 40*mm], hAlign="RIGHT")
                pay_tbl.setStyle(TableStyle([
                    ("GRID",(0,0),(-1,-1),0.6,colors.black),
                    ("BACKGROUND",(0,0),(-1,0),colors.whitesmoke),
                    ("ALIGN",(1,0),(1,-1),"RIGHT"),
                ]))
                story += [Spacer(1,6*mm), pay_tbl]


        # Notes section (if provided)
        note_txt = (inv_data.get("notes") or "").strip()
        if note_txt:
            story.append(Spacer(1,6*mm))
            story.append(Paragraph("<b>Notes</b>", styles["Normal"]))
            # Replace newlines with <br/>
            story.append(Paragraph(note_txt.replace("\n","<br/>"), styles["Normal"]))
            story.append(Spacer(1,6*mm))
        story.append(Paragraph("Company Reg: 7427527   |   VAT No: 107 3407 44",
                               RLParagraphStyle("foot", parent=styles["Normal"], fontSize=8, alignment=1, textColor=colors.grey)))
        story.append(Paragraph(f"<font size=7 color='#888888'>App {VERSION}</font>", styles["Normal"]))
        doc.build(story)

    # ---- Email senders (SMTP first, Outlook fallback) -----------------
    def _email_via_smtp(self, inv_data, pdf_path) -> bool:
        s = (self.settings or {}).get("smtp", {})
        if not s or not s.get("enabled"): return False
        host = s.get("host") or "smtp.gmail.com"
        port = int(s.get("port") or 587)
        use_ssl = bool(s.get("use_ssl"))
        user = (s.get("username") or "").strip()
        pwd  = (s.get("app_password") or "").strip()
        from_email = (s.get("from_email") or user).strip()
        from_name  = (s.get("from_name") or "1 Stop Plumbing").strip()
        to_email   = (inv_data["customer"]["email"] or "").strip()
        if not (host and port and user and pwd and from_email and to_email): return False
        try:
            from email.mime.multipart import MIMEMultipart
            from email.mime.text import MIMEText
            from email.mime.application import MIMEApplication
            import smtplib, ssl
            msg = MIMEMultipart()
            msg["From"] = f"{from_name} <{from_email}>"
            msg["To"] = to_email
            msg["Subject"] = f"1 Stop Plumbing | Invoice {inv_data['invoice_no']}"
            msg.attach(MIMEText("Please find attached your invoice.\n\nKind regards,\n1 Stop Plumbing", "plain", "utf-8"))
            with open(pdf_path, "rb") as f:
                part = MIMEApplication(f.read(), _subtype="pdf")
            part.add_header("Content-Disposition", "attachment", filename=os.path.basename(pdf_path))
            msg.attach(part)
            if use_ssl:
                import ssl as _ssl
                context = _ssl.create_default_context()
                with smtplib.SMTP_SSL(host, port, context=context) as server:
                    server.login(user, pwd); server.sendmail(from_email, [to_email], msg.as_string())
            else:
                with smtplib.SMTP(host, port, timeout=30) as server:
                    server.ehlo(); server.starttls(context=ssl.create_default_context()); server.ehlo()
                    server.login(user, pwd); server.sendmail(from_email, [to_email], msg.as_string())
            return True
        except Exception as e:
            try: messagebox.showwarning("Email (SMTP) failed", str(e))
            except Exception: pass
            return False

    def _email_via_outlook(self, inv_data, pdf_path) -> bool:
        try:
            import win32com.client
            outlook = win32com.client.Dispatch("Outlook.Application")
            mail = outlook.CreateItem(0)
            mail.To = inv_data["customer"]["email"] or ""
            mail.Subject = f"1 Stop Plumbing | Invoice {inv_data['invoice_no']}"
            mail.Body = "Please find attached your invoice.\n\nKind regards,\n1 Stop Plumbing"
            mail.Attachments.Add(Source=os.path.abspath(pdf_path))
            mode = (EMAIL_MODE or "silent_then_preview").lower()
            if mode == "preview":
                mail.Display(); return False
            elif mode == "silent":
                if not mail.To.strip(): return False
                mail.Send(); return True
            else:
                if mail.To.strip():
                    try: mail.Send(); return True
                    except Exception: pass
                try: mail.Display()
                except Exception: return False
                return False
        except Exception:
            return False

    def _print_pdf(self, path):
        try:
            os.startfile(path, "print"); return True
        except Exception:
            return False

    # ----------------------------- Process -----------------------------
    def _gather_invoice(self):
        lines = []
        for r in self.item_rows:
            desc = r["desc_var"].get().strip()
            qty = money_to_float(r["qty"].get())
            unit = money_to_float(r["unit"].get())
            if any([desc, qty, unit]):
                lines.append({"qty": qty, "description": desc, "unit_price": unit})
        subtotal = money_to_float(self.subtotal_var.get())
        vat = money_to_float(self.vat_var.get())
        total = money_to_float(self.total_var.get())
        paid = money_to_float(self.pay_amount.get())
        balance = total - paid
        method = (self.pay_method.get() or "").strip()
        if abs(total) < 0.0001 and abs(paid) < 0.0001:
            pay_status = "UNPAID"
        elif abs(balance) < 0.0001:
            pay_status = "PAID" if total >= 0 else "REFUNDED"
        elif abs(paid) < 0.0001:
            pay_status = "UNPAID"
        else:
            pay_status = "PARTIAL"
        inv = {
            "invoice_no": self.inv_no_var.get().strip(),
            "date": self.date_var.get().strip(),
            "reference": self.ref_var.get().strip(),
            "customer": {
                "name": self.cust_name.get().strip(),
                "email": self.cust_email.get().strip(),
                "phone": self.cust_phone.get().strip(),
                "address": self.cust_address.get("1.0","end").strip(),
                "postcode": self.cust_postcode.get().strip(),
            },
            "lines": lines,
            "subtotal": subtotal, "vat": vat, "total": total,
            "is_credit": (total < 0),
            "payment": {"method": method, "amount": paid, "balance_due": balance, "status": pay_status},
            "notes": self.notes_txt.get("1.0","end").strip()
        }
        return inv

    def _set_readonly(self, flag: bool):
        # Treat as 'auto' lock coming from date logic
        self._auto_readonly = bool(flag)
        self._apply_lock_state()


    def _apply_lock_state(self):
        # Effective readonly when auto lock is on AND manual unlock is False
        effective = self._auto_readonly and (not self._manual_unlock)
        self._set_readonly_real(effective)
        self._update_lock_button()

    def _toggle_lock(self):
        # User override
        self._manual_unlock = not self._manual_unlock
        self._apply_lock_state()

    def _update_lock_button(self):
        if self._auto_readonly and not self._manual_unlock:
            txt = "🔒 Locked"
        else:
            txt = "🔓 Unlocked"
        try:
            self.lock_btn.configure(text=txt)
        except Exception:
            pass

    def _set_readonly_real(self, flag: bool):
        # original body of _set_readonly moved here; _set_readonly becomes a setter for auto flag
        self.readonly_mode = flag
        self.lock_banner.set("READ‑ONLY: This invoice is not in the current calendar month." if flag else "")
        widgets = [
            self.inv_no_entry, self.date_entry, self.ref_entry,
            self.cust_name_cb, self.cust_email_entry, self.cust_phone_entry,
            self.cust_postcode_entry, self.pay_method_cb, self.pay_amount_entry
        ]
        for w in widgets:
            try: w.configure(state="disabled" if flag else "normal")
            except Exception: pass
        try: self.cust_address.configure(state="disabled" if flag else "normal")
        except Exception: pass
        for b in (self.btn_process, self.btn_processprint, self.btn_processdel):
            try: b.configure(state="disabled" if flag else "normal")
            except Exception: pass

    def _process(self, email: bool, print_copies: int, delivery: bool):
        if self.readonly_mode:
            messagebox.showwarning("Locked", "This invoice is read‑only (not in the current calendar month)."); return
        if not self.cust_name.get().strip():
            messagebox.showerror("No Customer", "NO CUSTOMER"); return
        inv = self._gather_invoice()
        if not inv["lines"]:
            messagebox.showwarning("Nothing to process", "Please add at least one line item."); return

        used = read_existing_invoice_numbers()
        if self.is_existing_invoice:
            try: inv_no = int(inv["invoice_no"])
            except: messagebox.showerror("Invalid number", "Loaded invoice has an invalid number."); return
        else:
            typed = inv["invoice_no"]
            inv_no = int(typed) if typed.isdigit() and int(typed) not in used else next_available_number(used, self.settings.get("invoice_start",1))
        inv["invoice_no"] = str(inv_no); self.inv_no_var.set(str(inv_no))

        try:
            stamp = datetime.date.fromisoformat(inv["date"]).strftime("%Y-%m")
        except Exception:
            stamp = datetime.date.today().strftime("%Y-%m")
            self.date_var.set(datetime.date.today().strftime("%Y-%m-%d"))
            inv["date"] = self.date_var.get()

        pdf_path, json_path = self._invoice_paths(inv_no, stamp, delivery=False)
        ensure_dir_for(pdf_path); ensure_dir_for(json_path)
        save_json(json_path, inv); self._make_pdf(inv, pdf_path, delivery=False)
        del_pdf = ""
        if delivery:
            del_pdf, _ = self._invoice_paths(inv_no, stamp, delivery=True)
            self._make_pdf(inv, del_pdf, delivery=True)

        emailed = False
        if email:
            emailed = self._email_via_smtp(inv, pdf_path) or self._email_via_outlook(inv, pdf_path)

        # ------------------ ACCOUNT TYPE DECISION ------------------
        # If the typed customer name isn't found in Customers CSV,
        # treat as CASH SALE for logging/reporting.
        cust_name = (inv["customer"]["name"] or "").strip()
        if cust_name in self.customer_by_name:
            acc_type = self.customer_by_name[cust_name].get("AccType", "ACCOUNT")
        else:
            acc_type = "CASH SALE"
        # -----------------------------------------------------------

        upsert_invoice_in_excel(inv_no, inv["customer"]["name"], inv["date"], inv["reference"],
                                acc_type, inv["total"], os.path.abspath(json_path), os.path.abspath(pdf_path))
        upsert_index_row_csv({
            "invoice_no": inv_no, "date": inv["date"], "customer": inv["customer"]["name"],
            "acctype": acc_type, "reference": inv["reference"],
            "subtotal": f"{inv['subtotal']:.2f}", "vat": f"{inv['vat']:.2f}",
            "total": f"{inv['total']:.2f}", "emailed": "Y" if emailed else "N",
            "delivery_note": "Y" if delivery else "N",
            "pdf_path": os.path.abspath(pdf_path), "json_path": os.path.abspath(json_path),
            "payment_method": inv["payment"]["method"],
            "payment_amount": f"{inv['payment']['amount']:.2f}",
            "balance_due": f"{inv['payment']['balance_due']:.2f}",
            "payment_status": inv["payment"]["status"],
        })

        # Actually print when requested
        try:
            if print_copies > 0:
                for _ in range(print_copies):
                    self._print_pdf(pdf_path)
                if delivery and del_pdf:
                    self._print_pdf(del_pdf)
        except Exception:
            pass

        next_no = next_available_number(read_existing_invoice_numbers(), self.settings.get("invoice_start",1))
        self.inv_no_var.set(str(next_no))
        self.is_existing_invoice = False
        self._clear_form()

        try: self._generate_report()
        except Exception: pass
        self._load_invoice_log()
        messagebox.showinfo("Processed", f"Invoice {inv_no} processed.")

    def _clear_form(self):
        self._set_readonly(False)
        self.ref_var.set("")
        self.cust_name.set(""); self.cust_email.set(""); self.cust_phone.set(""); self.cust_postcode.set("")
        self.cust_address.delete("1.0","end")
        self.pay_method.set(PAYMENT_METHODS[0]); self.pay_amount.set("0.00"); self.balance_var.set("0.00")
        self._reset_rows(START_ROWS); self._recalc_all()

    # ---------------------------- Open JSON ----------------------------
    def _open_invoice_json(self, path=None):
        p = path or filedialog.askopenfilename(title="Open Invoice JSON", filetypes=[("JSON","*.json")])
        if not p: return
        try:
            inv = load_json(p, {})
            self.inv_no_var.set(inv.get("invoice_no",""))
            self.date_var.set(inv.get("date",""))
            self.ref_var.set(inv.get("reference",""))
            c = inv.get("customer",{})
            self.cust_name.set(c.get("name","")); self.cust_email.set(c.get("email",""))
            self.cust_phone.set(c.get("phone","")); self.cust_postcode.set(c.get("postcode",""))
            self.cust_address.delete("1.0","end"); self.cust_address.insert("1.0", c.get("address",""))
            self._reset_rows(max(START_ROWS, len(inv.get("lines",[])) + 1))
            for i, line in enumerate(inv.get("lines",[])):
                r = self.item_rows[i]
                r["qty"].set(str(line.get("qty",0)))
                r["desc"].delete(0,"end"); r["desc"].insert(0, line.get("description",""))
                r["desc_var"].set(line.get("description",""))
                r["unit"].set(f"{float(line.get('unit_price',0)):.2f}")
            pay = inv.get("payment", {})
            self.pay_method.set(pay.get("method",""))
            try: self.pay_amount.set(f"{float(pay.get('amount',0.0)):.2f}")
            except Exception: self.pay_amount.set("0.00")
            self._recalc_all()
            self.is_existing_invoice = True

            _mk, d = month_key_from_date_str(inv.get("date",""))
            self._set_readonly(not is_current_month(d))

        except Exception as e:
            messagebox.showerror("Open failed", f"Could not open invoice:\n{e}")

    # ------------------------------ Settings ---------------------------
    def _open_settings(self):
        s = self.settings
        win = tk.Toplevel(self); win.title("Settings"); win.resizable(False, False)
        nb = ttk.Notebook(win); nb.pack(fill="both", expand=True, padx=10, pady=10)

        # Files
        files = ttk.Frame(nb, padding=10); nb.add(files, text="Files")
        ttk.Label(files, text="Customers CSV:").grid(row=0, column=0, sticky="w")
        cvar = tk.StringVar(value=s.get("customers_file",""))
        ttk.Entry(files, textvariable=cvar, width=60).grid(row=0, column=1, padx=6)
        ttk.Button(files, text="Browse…", command=lambda: self._choose_csv(cvar)).grid(row=0, column=2)
        ttk.Label(files, text="Price List CSV:").grid(row=1, column=0, sticky="w", pady=(6,0))
        pvar = tk.StringVar(value=s.get("pricelist_file",""))
        ttk.Entry(files, textvariable=pvar, width=60).grid(row=1, column=1, padx=6, pady=(6,0))
        ttk.Button(files, text="Browse…", command=lambda: self._choose_csv(pvar)).grid(row=1, column=2, pady=(6,0))
        ttk.Button(files, text="Open Report", command=self._open_report).grid(row=2, column=0, pady=(12,0), sticky="w")
        ttk.Button(files, text="Generate Report Now", command=self._generate_report).grid(row=2, column=1, pady=(12,0), sticky="w")

        # Numbers
        nums = ttk.Frame(nb, padding=10); nb.add(nums, text="Numbers")
        start_var = tk.StringVar(value=str(self.settings.get("invoice_start", 1)))
        ttk.Label(nums, text="Starting invoice number:").grid(row=0, column=0, sticky="w")
        ttk.Entry(nums, textvariable=start_var, width=12).grid(row=0, column=1, sticky="w", padx=(6,0))
        ttk.Label(nums, text="(Next free number will always be ≥ this value.)").grid(row=1, column=0, columnspan=2, sticky="w", pady=(4,0))

        # Email (SMTP)
        emailf = ttk.Frame(nb, padding=10); nb.add(emailf, text="Email")
        smtp = self.settings.get("smtp", DEFAULT_SETTINGS["smtp"]).copy()
        en_var  = tk.BooleanVar(value=bool(smtp.get("enabled")))
        host_v  = tk.StringVar(value=smtp.get("host","smtp.gmail.com"))
        port_v  = tk.StringVar(value=str(smtp.get("port",587)))
        ssl_v   = tk.BooleanVar(value=bool(smtp.get("use_ssl", False)))
        user_v  = tk.StringVar(value=smtp.get("username",""))
        pass_v  = tk.StringVar(value=smtp.get("app_password",""))
        fromn_v = tk.StringVar(value=smtp.get("from_name","1 Stop Plumbing"))
        frome_v = tk.StringVar(value=smtp.get("from_email", smtp.get("username","")))

        row = 0
        ttk.Checkbutton(emailf, text="Enable SMTP sending", variable=en_var).grid(row=row, column=0, sticky="w"); row+=1
        ttk.Label(emailf, text="SMTP Host:").grid(row=row, column=0, sticky="w"); ttk.Entry(emailf, textvariable=host_v, width=40).grid(row=row, column=1, sticky="w"); row+=1
        ttk.Label(emailf, text="Port:").grid(row=row, column=0, sticky="w"); ttk.Entry(emailf, textvariable=port_v, width=10).grid(row=row, column=1, sticky="w"); row+=1
        ttk.Checkbutton(emailf, text="Use SSL (OFF for Gmail 587)", variable=ssl_v).grid(row=row, column=1, sticky="w"); row+=1
        ttk.Label(emailf, text="Username (Gmail):").grid(row=row, column=0, sticky="w"); ttk.Entry(emailf, textvariable=user_v, width=40).grid(row=row, column=1, sticky="w"); row+=1
        ttk.Label(emailf, text="App Password:").grid(row=row, column=0, sticky="w"); ttk.Entry(emailf, textvariable=pass_v, width=40, show="●").grid(row=row, column=1, sticky="w"); row+=1
        ttk.Label(emailf, text="From Name:").grid(row=row, column=0, sticky="w"); ttk.Entry(emailf, textvariable=fromn_v, width=40).grid(row=row, column=1, sticky="w"); row+=1
        ttk.Label(emailf, text="From Email:").grid(row=row, column=0, sticky="w"); ttk.Entry(emailf, textvariable=frome_v, width=40).grid(row=row, column=1, sticky="w"); row+=1

        def _test_smtp():
            self.settings["smtp"] = {
                "enabled": en_var.get(),
                "host": host_v.get().strip(),
                "port": int(port_v.get().strip() or 587),
                "use_ssl": bool(ssl_v.get()),
                "username": user_v.get().strip(),
                "app_password": pass_v.get(),
                "from_name": fromn_v.get().strip(),
                "from_email": frome_v.get().strip(),
            }
            save_json(SETTINGS_FN, self.settings)
            dummy = {
                "invoice_no": "TEST",
                "customer": {"email": frome_v.get().strip(), "name":"SMTP Test", "phone":"", "address":"", "postcode":""},
                "reference":"", "date": datetime.date.today().strftime("%Y-%m-%d"),
                "subtotal":0.0,"vat":0.0,"total":0.0,"lines":[{"qty":0,"description":"SMTP test","unit_price":0}],
                "payment": {"method":"", "amount":0.0, "balance_due":0.0, "status":"PAID"}
            }
            test_txt = os.path.join(os.path.dirname(SETTINGS_FN), "smtp_test.txt")
            ensure_dir_for(test_txt)
            with open(test_txt,"w",encoding="utf-8") as f: f.write("SMTP test from 1 Stop Invoicing")
            ok = self._email_via_smtp(dummy, test_txt)
            try: os.remove(test_txt)
            except Exception: pass
            messagebox.showinfo("SMTP Test", "Success!" if ok else "Failed – check settings.")
        ttk.Button(emailf, text="Send Test Email", command=_test_smtp).grid(row=row, column=1, pady=(8,0), sticky="w")

        def save_close():
            try:
                self.settings["invoice_start"] = max(1, int(start_var.get().strip()))
            except Exception:
                self.settings["invoice_start"] = 1
            self.settings["customers_file"] = cvar.get().strip()
            self.settings["pricelist_file"] = pvar.get().strip()
            self.settings["smtp"] = {
                "enabled": en_var.get(),
                "host": host_v.get().strip(),
                "port": int(port_v.get().strip() or 587),
                "use_ssl": bool(ssl_v.get()),
                "username": user_v.get().strip(),
                "app_password": pass_v.get(),
                "from_name": fromn_v.get().strip(),
                "from_email": frome_v.get().strip(),
            }
            save_json(SETTINGS_FN, self.settings)
            _ensure_csv_exists(self.settings["customers_file"],
                               ["Name","Email","Phone","Address","Postcode","AccType"])
            _ensure_csv_exists(self.settings["pricelist_file"],
                               ["Description","Price"])
            self.customers = read_customers(self.settings["customers_file"])
            self.customer_by_name = {c["Name"]: c for c in self.customers}
            self.pricelist = read_pricelist(self.settings["pricelist_file"])
            self.cust_name_cb["values"] = [c["Name"] for c in self.customers]
            self._refresh_pricelist_view()
            try:
                self.inv_no_var.set(str(next_available_number(
                    read_existing_invoice_numbers(),
                    self.settings.get("invoice_start", 1)
                )))
            except Exception: pass
            win.destroy(); messagebox.showinfo("Saved", "Settings saved.")
        ttk.Button(win, text="Save Settings", command=save_close).pack(pady=(0,10))

    def _choose_csv(self, var):
        p = filedialog.askopenfilename(title="Choose CSV file", filetypes=[("CSV","*.csv"),("All files","*.*")])
        if p: var.set(p)

    def _open_report(self):
        if os.path.exists(REPORT_XLSX):
            os.startfile(REPORT_XLSX)
        else:
            messagebox.showwarning("Open Report", "No report found yet. Please generate a report first.")

    # ---------------------------- Invoice Log --------------------------
    def _load_invoice_log(self):
        self._log_rows = []
        self._log_paths.clear()
        if os.path.exists(INDEX_CSV):
            with open(INDEX_CSV, "r", encoding="utf-8", newline="") as f:
                for row in csv.DictReader(f):
                    self._log_rows.append({
                        "Inv": row.get("invoice_no",""),
                        "Date": row.get("date",""),
                        "Customer": row.get("customer",""),
                        "Ref": row.get("reference",""),
                        "TotalInc": row.get("total","0.00"),
                        "Balance": row.get("balance_due","0.00"),
                        "JsonPath": row.get("json_path",""),
                        "PdfPath": row.get("pdf_path",""),
                    })
        self._filter_invoice_log()

    def _filter_invoice_log(self):
        q = (self.log_search.get() or "").strip().lower()
        self.log_tree.delete(*self.log_tree.get_children())
        for r in self._log_rows:
            text = " ".join([str(v) for v in (r["Inv"], r["Date"], r["Customer"], r["Ref"], r["TotalInc"], r["Balance"])])
            if q and q not in text.lower(): continue
            iid = self.log_tree.insert(
                "", "end",
                values=(r["Inv"], r["Date"], r["Customer"], r["Ref"], r["TotalInc"], r["Balance"], "Open")
            )
            self._log_paths[iid] = {"json": r["JsonPath"], "pdf": r["PdfPath"]}

    def _open_from_log(self, event):
        sel = self.log_tree.selection()
        if not sel: return
        iid = sel[0]
        path = self._log_paths.get(iid, {}).get("json","")
        if not path or not os.path.exists(path):
            messagebox.showwarning("Open", "Saved JSON not found for this invoice."); return
        self._open_invoice_json(path)

    def _log_click_open_pdf(self, event):
        # Only act if the 'OpenPDF' column was clicked
        region = self.log_tree.identify("region", event.x, event.y)
        if region != "cell": return
        col = self.log_tree.identify_column(event.x)  # '#1'..'#n'
        if col != "#7": return  # 'OpenPDF' is the 7th column
        rowid = self.log_tree.identify_row(event.y)
        if not rowid: return
        pdf_path = self._log_paths.get(rowid, {}).get("pdf","")
        if not pdf_path or not os.path.exists(pdf_path):
            messagebox.showwarning("Open PDF", "PDF file not found for this invoice."); return
        try:
            os.startfile(pdf_path)
        except Exception as e:
            messagebox.showerror("Open PDF", f"Couldn't open PDF:\n{e}")

    # ------------------------ Payments Log tab -------------------------
    def _load_payments_log(self):
        self._payments_rows = []
        if os.path.exists(PAYMENTS_CSV):
            with open(PAYMENTS_CSV, "r", encoding="utf-8", newline="") as f:
                for row in csv.DictReader(f):
                    self._payments_rows.append({
                        "Date": row.get("Date",""),
                        "Customer": row.get("Customer",""),
                        "Method": row.get("Method",""),
                        "Amount": row.get("Amount","0.00"),
                        "Notes": row.get("Notes",""),
                    })
        self._filter_payments_log()

    def _filter_payments_log(self):
        q = (self.pay_search.get() or "").strip().lower()
        self.pay_tree.delete(*self.pay_tree.get_children())
        for r in self._payments_rows:
            text = " ".join([str(v) for v in (r["Date"], r["Customer"], r["Method"], r["Amount"], r["Notes"])])
            if q and q not in text.lower(): continue
            self.pay_tree.insert("", "end", values=(r["Date"], r["Customer"], r["Method"], r["Amount"], r["Notes"]))

    # ------------------------ Account Slip pop-up ----------------------
    def _account_slip_popup(self):
        win = tk.Toplevel(self); win.title("Account Slip"); win.resizable(False, False)
        frm = ttk.Frame(win, padding=10); frm.pack(fill="both", expand=True)

        ttk.Label(frm, text="Customer:").grid(row=0, column=0, sticky="w")
        name_var = tk.StringVar()
        cb = ttk.Combobox(frm, values=[c["Name"] for c in self.customers], textvariable=name_var, width=40)
        cb.grid(row=0, column=1, sticky="w")

        ttk.Label(frm, text="Date:").grid(row=1, column=0, sticky="w", pady=(6,0))
        date_var = tk.StringVar(value=datetime.date.today().strftime("%Y-%m-%d"))
        ttk.Entry(frm, textvariable=date_var, width=16).grid(row=1, column=1, sticky="w", pady=(6,0))

        ttk.Label(frm, text="Method:").grid(row=2, column=0, sticky="w", pady=(6,0))
        method_var = tk.StringVar(value=PAYMENT_METHODS[1])
        ttk.Combobox(frm, values=PAYMENT_METHODS[1:], textvariable=method_var, width=16, state="readonly").grid(row=2, column=1, sticky="w", pady=(6,0))

        ttk.Label(frm, text="Amount (£):").grid(row=3, column=0, sticky="w", pady=(6,0))
        amount_var = tk.StringVar()
        ttk.Entry(frm, textvariable=amount_var, width=16).grid(row=3, column=1, sticky="w", pady=(6,0))

        ttk.Label(frm, text="Notes:").grid(row=4, column=0, sticky="nw", pady=(6,0))
        notes_txt = tk.Text(frm, width=42, height=3)
        notes_txt.grid(row=4, column=1, sticky="w", pady=(6,0))

        def _log_payment(print_after: bool):
            name = (name_var.get() or "").strip()
            if not name:
                messagebox.showerror("Missing", "Please select a customer."); return
            try:
                amt = float(str(amount_var.get()).replace("£","").strip())
            except Exception:
                messagebox.showerror("Invalid", "Amount must be a number."); return
            date_str = (date_var.get() or "").strip()
            meth = (method_var.get() or "").strip()
            notes = notes_txt.get("1.0","end").strip()

            ensure_dir_for(PAYMENTS_CSV)
            exists = os.path.exists(PAYMENTS_CSV)
            with open(PAYMENTS_CSV, "a", encoding="utf-8", newline="") as f:
                w = csv.DictWriter(f, fieldnames=["Date","Customer","Method","Amount","Notes","Printed"])
                if not exists: w.writeheader()
                w.writerow({"Date":date_str,"Customer":name,"Method":meth,"Amount":f"{amt:.2f}","Notes":notes,"Printed":"Y" if print_after else "N"})
            self._load_payments_log()

            if print_after:
                try:
                    from reportlab.pdfgen import canvas as rlcanvas
                    recv_dir = os.path.join("data","receipts", datetime.date.today().strftime("%Y-%m"))
                    os.makedirs(recv_dir, exist_ok=True)
                    fn = os.path.join(recv_dir, f"SLIP_{date_str}_{name.replace(' ','_')}.pdf")
                    c = rlcanvas.Canvas(fn, pagesize=A7)
                    w,h = A7
                    c.setFont("Helvetica-Bold", 11)
                    c.drawCentredString(w/2, h-20, "ACCOUNT PAYMENT SLIP")
                    c.setFont("Helvetica", 9)
                    y = h-40
                    def line(lbl, val):
                        nonlocal y
                        c.drawString(10, y, f"{lbl}:"); c.drawRightString(w-10, y, str(val)); y -= 14
                    line("Date", date_str); line("Customer", name); line("Method", meth); line("Amount", f"£{amt:,.2f}")
                    c.setFont("Helvetica", 8); c.drawString(10, y-6, "Notes:")
                    c.setFont("Helvetica-Oblique", 8)
                    for chunk in (notes[:60], notes[60:120], notes[120:180]):
                        if chunk: y -= 12; c.drawString(18, y, chunk)
                    c.setFont("Helvetica", 7); c.drawCentredString(w/2, 10, "1 Stop Plumbing — Thank you")
                    c.showPage(); c.save()
                    os.startfile(fn, "print")
                except Exception as e:
                    messagebox.showwarning("Receipt", f"Saved log but printing failed:\n{e}")
            messagebox.showinfo("Saved", "Payment logged." + (" Receipt sent to printer." if print_after else ""))
            win.destroy()

        btns = ttk.Frame(frm); btns.grid(row=5, column=0, columnspan=2, pady=(10,0))
        ttk.Button(btns, text="Log Payment", command=lambda: _log_payment(False)).pack(side="left")
        ttk.Button(btns, text="Log & Print", command=lambda: _log_payment(True)).pack(side="left", padx=6)
        ttk.Button(btns, text="Cancel", command=win.destroy).pack(side="left", padx=6)
        win.transient(self); win.grab_set(); win.focus()

    # ---------------------------- REPORT -------------------------------
    def _generate_report(self):
        try:
            if not os.path.exists(INDEX_CSV):
                messagebox.showwarning("Report", "No invoices.csv yet. Process an invoice first.")
                return
            rows = []
            with open(INDEX_CSV, "r", encoding="utf-8", newline="") as f:
                rows = list(csv.DictReader(f))
            if not rows:
                messagebox.showwarning("Report", "No invoice rows found."); return

            def _month_key(s):
                try:
                    d = datetime.date.fromisoformat(s)
                except Exception:
                    try: d = datetime.datetime.strptime(s, "%d/%m/%Y").date()
                    except Exception: d = datetime.date.today()
                return d.strftime("%Y-%m")

            months = {}
            for r in rows:
                mk = _month_key(r.get("date",""))
                acc = r.get("acctype","ACCOUNT").strip() or "ACCOUNT"
                cust= r.get("customer","").strip()
                months.setdefault(mk, {}).setdefault(acc, {}).setdefault(cust, []).append(r)

            ensure_dir_for(REPORT_XLSX)
            if os.path.exists(REPORT_XLSX):
                os.remove(REPORT_XLSX)
            wb = Workbook(); ws = wb.active; ws.title = "Invoices"

            bold = Font(bold=True)
            center = Alignment(horizontal="center")
            right = Alignment(horizontal="right")
            header_fill = PatternFill("solid", fgColor="D9D9D9")
            total_fill  = PatternFill("solid", fgColor="FFF59D")
            thin = Side(style="thin", color="000000")
            border = Border(left=thin, right=thin, top=thin, bottom=thin)

            headers = ["NAME","INVOICE NUMBER","REFERENCE","TOTAL EXC VAT","TOTAL INC VAT","BALANCE EX VAT","BALANCE INC VAT"]

            r = 1
            def write_header_row(row_index):
                for c, text in enumerate(headers, start=1):
                    cell = ws.cell(row=row_index, column=c, value=text)
                    cell.font = bold; cell.alignment = center; cell.fill = header_fill; cell.border = border

            def money(v):
                try: return float(v)
                except: return 0.0

            for mk in sorted(months.keys()):
                year, month = mk.split("-")
                title = datetime.date(int(year), int(month), 1).strftime("%B %Y").upper()
                ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=len(headers))
                tcell = ws.cell(row=r, column=1, value=title); tcell.font = Font(bold=True, size=12); tcell.alignment = center
                r += 1

                month_tot_ex = month_tot_in = month_bal_ex = month_bal_in = 0.0

                for acc in [a for a in ACCOUNTS_ORDER if a in months[mk]]:
                    ws.cell(row=r, column=1, value=acc).font = bold; r += 1
                    write_header_row(r); r += 1

                    acc_tot_ex = acc_tot_in = acc_bal_ex = acc_bal_in = 0.0

                    for cust in sorted(months[mk][acc].keys(), key=lambda s: s.lower()):
                        invs = months[mk][acc][cust]

                        cust_tot_ex = cust_tot_in = cust_bal_ex = cust_bal_in = 0.0
                        first = True
                        for inv in sorted(invs, key=lambda x: int(x.get("invoice_no","0") or 0)):
                            name_col = cust if first else ""
                            first = False
                            inc = money(inv.get("total","0"))
                            exc = inc / (1.0 + VAT_RATE)
                            bal_in = money(inv.get("balance_due","0"))
                            bal_ex = bal_in / (1.0 + VAT_RATE)

                            ws.cell(row=r, column=1, value=name_col).border = border
                            ws.cell(row=r, column=2, value=int(inv.get("invoice_no","0") or 0)).alignment=center; ws.cell(row=r, column=2).border=border
                            ws.cell(row=r, column=3, value=inv.get("reference","")).border=border
                            ws.cell(row=r, column=4, value=round(exc,2)).number_format="£#,##0.00"; ws.cell(row=r, column=4).alignment=right; ws.cell(row=r, column=4).border=border
                            ws.cell(row=r, column=5, value=round(inc,2)).number_format="£#,##0.00"; ws.cell(row=r, column=5).alignment=right; ws.cell(row=r, column=5).border=border
                            ws.cell(row=r, column=6, value=round(bal_ex,2)).number_format="£#,##0.00"; ws.cell(row=r, column=6).alignment=right; ws.cell(row=r, column=6).border=border
                            ws.cell(row=r, column=7, value=round(bal_in,2)).number_format="£#,##0.00"; ws.cell(row=r, column=7).alignment=right; ws.cell(row=r, column=7).border=border
                            r += 1

                            cust_tot_ex += exc; cust_tot_in += inc
                            cust_bal_ex += bal_ex; cust_bal_in += bal_in

                        for c in range(1, len(headers)+1):
                            cell = ws.cell(row=r, column=c); cell.fill = total_fill; cell.border=border
                        ws.cell(row=r, column=1, value="total").font=bold
                        ws.cell(row=r, column=4, value=round(cust_tot_ex,2)).number_format="£#,##0.00"; ws.cell(row=r, column=4).alignment=right
                        ws.cell(row=r, column=5, value=round(cust_tot_in,2)).number_format="£#,##0.00"; ws.cell(row=r, column=5).alignment=right
                        ws.cell(row=r, column=6, value=round(cust_bal_ex,2)).number_format="£#,##0.00"; ws.cell(row=r, column=6).alignment=right
                        ws.cell(row=r, column=7, value=round(cust_bal_in,2)).number_format="£#,##0.00"; ws.cell(row=r, column=7).alignment=right
                        r += 1

                        acc_tot_ex += cust_tot_ex; acc_tot_in += cust_tot_in
                        acc_bal_ex += cust_bal_ex; acc_bal_in += cust_bal_in

                    for c in range(1, len(headers)+1):
                        cell = ws.cell(row=r, column=c); cell.fill = PatternFill("solid", fgColor="FFE082"); cell.border=border
                    ws.cell(row=r, column=1, value=f"{acc} TOTAL").font=bold
                    ws.cell(row=r, column=4, value=round(acc_tot_ex,2)).number_format="£#,##0.00"; ws.cell(row=r, column=4).alignment=right
                    ws.cell(row=r, column=5, value=round(acc_tot_in,2)).number_format="£#,##0.00"; ws.cell(row=r, column=5).alignment=right
                    ws.cell(row=r, column=6, value=round(acc_bal_ex,2)).number_format="£#,##0.00"; ws.cell(row=r, column=6).alignment=right
                    ws.cell(row=r, column=7, value=round(acc_bal_in,2)).number_format="£#,##0.00"; ws.cell(row=r, column=7).alignment=right
                    r += 2

                    month_tot_ex += acc_tot_ex; month_tot_in += acc_tot_in
                    month_bal_ex += acc_bal_ex; month_bal_in += acc_bal_in

                for c in range(1, len(headers)+1):
                    cell = ws.cell(row=r, column=c); cell.fill = PatternFill("solid", fgColor="FFD54F"); cell.border=border
                ws.cell(row=r, column=1, value="MONTH TOTAL").font=Font(bold=True)
                ws.cell(row=r, column=4, value=round(month_tot_ex,2)).number_format="£#,##0.00"; ws.cell(row=r, column=4).alignment=right
                ws.cell(row=r, column=5, value=round(month_tot_in,2)).number_format="£#,##0.00"; ws.cell(row=r, column=5).alignment=right
                ws.cell(row=r, column=6, value=round(month_bal_ex,2)).number_format="£#,##0.00"; ws.cell(row=r, column=6).alignment=right
                ws.cell(row=r, column=7, value=round(month_bal_in,2)).number_format="£#,##0.00"; ws.cell(row=r, column=7).alignment=right
                r += 3

            # Column widths
            for i, w in enumerate([28,16,28,16,16,16,16], start=1):
                ws.column_dimensions[get_column_letter(i)].width = w

            wb.save(REPORT_XLSX)
            messagebox.showinfo("Report", f"Wrote report:\n{os.path.abspath(REPORT_XLSX)}")
        except Exception as e:
            messagebox.showerror("Report error", str(e))

    # ----------------------------- Errors ------------------------------
    def _err_popup(self, exc, val, tb):
        messagebox.showerror("Unexpected error", "".join(traceback.format_exception(exc, val, tb)))

# ------------------------------ Run app -------------------------------
if __name__ == "__main__":
    try:
        ensure_index_workbook()
        app = App(); app.mainloop()
    except Exception:
        tk.Tk().withdraw(); messagebox.showerror("Startup Error", traceback.format_exc())
