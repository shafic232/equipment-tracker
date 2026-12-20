"""
Equipment Certificate Expiry Tracker  (Windows desktop app)
Equipment: Manlift, Crane, Scissor Lift, Tower Light

Requirements:  Python 3.9+   and   pip install openpyxl
Run:           python equipment_cert_tracker.py
Build EXE:     pip install pyinstaller
               pyinstaller --onefile --windowed equipment_cert_tracker.py
Data is stored in  %APPDATA%\\EquipmentCertTracker\\equipment.db
"""
import os
import sqlite3
import tkinter as tk
from datetime import date, datetime, timedelta
from tkinter import filedialog, messagebox, ttk

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

APP_DIR = os.path.join(os.environ.get("APPDATA", os.path.expanduser("~")), "EquipmentCertTracker")
os.makedirs(APP_DIR, exist_ok=True)
DB_PATH = os.path.join(APP_DIR, "equipment.db")

TYPES = ["Manlift", "Crane", "Scissor Lift", "Tower Light"]

# (db key, label shown in form / Excel header)
FIELDS = [
    ("tag_no", "Equipment ID"),
    ("equipment_type", "Equipment Type"),
    ("make", "Make"),
    ("model", "Model"),
    ("serial_no", "Serial No"),
    ("capacity", "Capacity"),
    ("year_mfg", "Year of Manufacture"),
    ("location", "Location / Site"),
    ("owner", "Owner / Contractor"),
    ("cert_type", "Certificate Type"),
    ("cert_no", "Certificate No"),
    ("inspection_date", "Inspection Date"),
    ("expiry_date", "Expiry Date"),
    ("inspection_body", "Inspection Body"),
    ("remarks", "Remarks"),
]
KEYS = [k for k, _ in FIELDS]
LABELS = dict(FIELDS)
DATE_KEYS = ("inspection_date", "expiry_date")

SAMPLE = [
    ("ML-001", "Manlift", "JLG", "600S", "JLG60S1234", "230 kg / 18 m", "2019", "Jeddah - Plant A",
     "ABC Contracting", "Third Party Inspection", "TPI-2026-0101", "2026-01-15", "2027-01-14", "Bureau Veritas", ""),
    ("ML-002", "Manlift", "Genie", "Z-45", "GZ45-55871", "227 kg / 14 m", "2020", "Jeddah - Port",
     "ABC Contracting", "Third Party Inspection", "TPI-2025-0780", "2025-12-30", "2026-12-29", "TUV", "Renew soon"),
    ("CR-001", "Crane", "Liebherr", "LTM 1100", "LB1100-7788", "100 ton", "2017", "Yanbu Site",
     "Gulf Lifting Co", "Load Test Certificate", "LT-2026-0045", "2026-03-10", "2027-03-09", "Lloyd's Register", ""),
    ("CR-002", "Crane", "Tadano", "GR-250N", "TD250-3321", "25 ton", "2016", "Jeddah - Plant B",
     "Gulf Lifting Co", "Load Test Certificate", "LT-2025-0310", "2025-11-20", "2026-11-19", "Bureau Veritas", "EXPIRED - stop use"),
    ("SL-001", "Scissor Lift", "Skyjack", "SJIII 4632", "SJ4632-9012", "350 kg / 5.7 m", "2021", "Jeddah - Warehouse",
     "ABC Contracting", "Third Party Inspection", "TPI-2026-0555", "2026-11-25", "2027-11-24", "TUV", ""),
    ("SL-002", "Scissor Lift", "Genie", "GS-1930", "GS1930-4410", "227 kg / 5.8 m", "2018", "Jeddah - Plant A",
     "Rapid Rentals", "Third Party Inspection", "TPI-2026-0600", "2026-01-12", "2027-01-11", "SGS", ""),
    ("TL-001", "Tower Light", "Atlas Copco", "HiLight H5+", "AC-H5-0099", "4 x 350 W LED", "2022", "Yanbu Site",
     "Rapid Rentals", "Electrical Safety Certificate", "ES-2026-0021", "2026-12-01", "2027-01-05", "SGS", ""),
    ("TL-002", "Tower Light", "Generac", "VT-Pro", "GN-VT-1155", "4 x 1000 W MH", "2015", "Jeddah - Port",
     "ABC Contracting", "Electrical Safety Certificate", "ES-2025-0110", "2025-12-28", "2026-12-27", "SGS", ""),
]

STATUS_COLORS = {"Expired": "#f8c9c9", "Expiring Soon": "#ffe2b8", "Valid": "#d5efd5", "No Date": "#e6e6e6"}


# ----------------------------------------------------------------- helpers
def parse_date(value):
    """Return a date from datetime/date/str, or None. Raises ValueError for bad text."""
    if value is None or value == "":
        return None
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    text = str(value).strip()
    if not text:
        return None
    for fmt in ("%Y-%m-%d", "%d-%m-%Y", "%d/%m/%Y", "%d.%m.%Y", "%d-%b-%Y", "%d %b %Y", "%d-%B-%Y", "%Y/%m/%d"):
        try:
            return datetime.strptime(text, fmt).date()
        except ValueError:
            pass
    raise ValueError(f"Unrecognised date: {text}")


def fmt_date(iso):
    d = parse_date(iso) if iso else None
    return d.strftime("%d-%m-%Y") if d else ""


def days_left(iso):
    d = parse_date(iso) if iso else None
    return (d - date.today()).days if d else None


def status_of(iso, warn_days):
    n = days_left(iso)
    if n is None:
        return "No Date"
    if n < 0:
        return "Expired"
    if n <= warn_days:
        return "Expiring Soon"
    return "Valid"


def normalize_type(text):
    t = str(text or "").strip()
    for known in TYPES:
        if t.lower().replace(" ", "") == known.lower().replace(" ", ""):
            return known
    return t.title()


# ---------------------------------------------------------------- database
class DB:
    def __init__(self):
        self.conn = sqlite3.connect(DB_PATH)
        self.conn.row_factory = sqlite3.Row
        cols = ", ".join(f"{k} TEXT" for k in KEYS if k != "tag_no")
        self.conn.execute(
            f"CREATE TABLE IF NOT EXISTS equipment (id INTEGER PRIMARY KEY AUTOINCREMENT, "
            f"tag_no TEXT UNIQUE NOT NULL, {cols})"
        )
        self.conn.commit()

    def all(self):
        return self.conn.execute("SELECT * FROM equipment ORDER BY expiry_date IS NULL, expiry_date").fetchall()

    def get(self, rid):
        return self.conn.execute("SELECT * FROM equipment WHERE id=?", (rid,)).fetchone()

    def find_tag(self, tag):
        return self.conn.execute("SELECT id FROM equipment WHERE tag_no=?", (tag,)).fetchone()

    def insert(self, rec):
        self.conn.execute(
            f"INSERT INTO equipment ({', '.join(KEYS)}) VALUES ({', '.join('?' * len(KEYS))})",
            [rec.get(k, "") for k in KEYS],
        )
        self.conn.commit()

    def update(self, rid, rec):
        sets = ", ".join(f"{k}=?" for k in KEYS)
        self.conn.execute(f"UPDATE equipment SET {sets} WHERE id=?", [rec.get(k, "") for k in KEYS] + [rid])
        self.conn.commit()

    def delete(self, rid):
        self.conn.execute("DELETE FROM equipment WHERE id=?", (rid,))
        self.conn.commit()

    def load_sample(self):
        added = 0
        for row in SAMPLE:
            rec = dict(zip(KEYS, row))
            if not self.find_tag(rec["tag_no"]):
                self.insert(rec)
                added += 1
        return added


# ------------------------------------------------------------- add/edit form
class EquipmentForm(tk.Toplevel):
    def __init__(self, parent, db, rid=None, on_save=None):
        super().__init__(parent)
        self.db, self.rid, self.on_save = db, rid, on_save
        self.title("Edit Equipment" if rid else "Add New Equipment")
        self.resizable(False, False)
        self.transient(parent)
        self.grab_set()
        existing = dict(db.get(rid)) if rid else {}
        self.vars = {}
        frame = ttk.Frame(self, padding=14)
        frame.pack()
        for i, (key, label) in enumerate(FIELDS):
            r, c = divmod(i, 2)
            ttk.Label(frame, text=label + (" *" if key in ("tag_no", "equipment_type") else "")).grid(
                row=r, column=c * 2, sticky="e", padx=(10, 6), pady=4)
            var = tk.StringVar(value=fmt_date(existing.get(key)) if key in DATE_KEYS else existing.get(key, "") or "")
            self.vars[key] = var
            if key == "equipment_type":
                w = ttk.Combobox(frame, textvariable=var, values=TYPES, width=27)
            else:
                w = ttk.Entry(frame, textvariable=var, width=30)
            w.grid(row=r, column=c * 2 + 1, sticky="w", pady=4)
        ttk.Label(frame, text="Dates: DD-MM-YYYY", foreground="#666").grid(
            row=len(FIELDS) // 2 + 1, column=0, columnspan=4, pady=(6, 0))
        btns = ttk.Frame(frame)
        btns.grid(row=len(FIELDS) // 2 + 2, column=0, columnspan=4, pady=(10, 0))
        ttk.Button(btns, text="Save", command=self.save).pack(side="left", padx=6)
        ttk.Button(btns, text="Cancel", command=self.destroy).pack(side="left", padx=6)

    def save(self):
        rec = {k: v.get().strip() for k, v in self.vars.items()}
        if not rec["tag_no"] or not rec["equipment_type"]:
            messagebox.showerror("Missing data", "Equipment ID and Equipment Type are required.", parent=self)
            return
        rec["equipment_type"] = normalize_type(rec["equipment_type"])
        try:
            dates = {}
            for k in DATE_KEYS:
                d = parse_date(rec[k])
                dates[k] = d
                rec[k] = d.isoformat() if d else ""
        except ValueError as e:
            messagebox.showerror("Invalid date", str(e), parent=self)
            return
        if dates["inspection_date"] and dates["expiry_date"] and dates["expiry_date"] < dates["inspection_date"]:
            messagebox.showerror("Invalid dates", "Expiry date is before the inspection date.", parent=self)
            return
        dup = self.db.find_tag(rec["tag_no"])
        if dup and dup["id"] != self.rid:
            messagebox.showerror("Duplicate", f"Equipment ID '{rec['tag_no']}' already exists.", parent=self)
            return
        if self.rid:
            self.db.update(self.rid, rec)
        else:
            self.db.insert(rec)
        if self.on_save:
            self.on_save()
        self.destroy()


# ---------------------------------------------------------------- main app
class App(tk.Tk):
    COLS = [
        ("tag_no", "Equipment ID", 90), ("equipment_type", "Type", 95), ("make", "Make", 90),
        ("model", "Model", 100), ("serial_no", "Serial No", 110), ("capacity", "Capacity", 120),
        ("location", "Location", 130), ("cert_no", "Certificate No", 120),
        ("expiry_date", "Expiry Date", 90), ("days", "Days Left", 70), ("status", "Status", 100),
    ]

    def __init__(self):
        super().__init__()
        self.title("Equipment Certificate Expiry Tracker")
        self.geometry("1300x640")
        self.db = DB()
        self.warn = tk.IntVar(value=30)
        self.f_type = tk.StringVar(value="All")
        self.f_status = tk.StringVar(value="All")
        self.f_search = tk.StringVar()
        self.build_ui()
        self.refresh()
        self.after(400, self.startup_alert)

    def build_ui(self):
        top = ttk.Frame(self, padding=8)
        top.pack(fill="x")
        self.lbl = {}
        for name, color in (("Total", "#333"), ("Valid", "#1b7a1b"), ("Expiring Soon", "#c77700"), ("Expired", "#b00020")):
            box = tk.Frame(top, bg="white", highlightbackground="#bbb", highlightthickness=1, padx=18, pady=6)
            box.pack(side="left", padx=6)
            n = tk.Label(box, text="0", font=("Segoe UI", 18, "bold"), fg=color, bg="white")
            n.pack()
            tk.Label(box, text=name, bg="white", fg="#555").pack()
            self.lbl[name] = n

        bar = ttk.Frame(self, padding=(8, 0))
        bar.pack(fill="x")
        for text, cmd in (("Add Equipment", self.add), ("Edit", self.edit), ("Delete", self.delete),
                          ("Import Excel", self.import_excel), ("Export Excel", self.export_excel),
                          ("Download Excel Template", self.template), ("Load Sample Data", self.sample)):
            ttk.Button(bar, text=text, command=cmd).pack(side="left", padx=3, pady=6)

        flt = ttk.Frame(self, padding=(8, 0))
        flt.pack(fill="x")
        ttk.Label(flt, text="Type:").pack(side="left")
        c = ttk.Combobox(flt, textvariable=self.f_type, values=["All"] + TYPES, width=14, state="readonly")
        c.pack(side="left", padx=4)
        ttk.Label(flt, text="Status:").pack(side="left", padx=(10, 0))
        s = ttk.Combobox(flt, textvariable=self.f_status, width=14, state="readonly",
                         values=["All", "Valid", "Expiring Soon", "Expired", "No Date"])
        s.pack(side="left", padx=4)
        ttk.Label(flt, text="Search:").pack(side="left", padx=(10, 0))
        e = ttk.Entry(flt, textvariable=self.f_search, width=26)
        e.pack(side="left", padx=4)
        ttk.Label(flt, text="Warn before (days):").pack(side="left", padx=(14, 0))
        sp = ttk.Spinbox(flt, from_=1, to=365, textvariable=self.warn, width=5, command=self.refresh)
        sp.pack(side="left", padx=4)
        for w in (c, s):
            w.bind("<<ComboboxSelected>>", lambda _e: self.refresh())
        e.bind("<KeyRelease>", lambda _e: self.refresh())
        sp.bind("<KeyRelease>", lambda _e: self.refresh())

        wrap = ttk.Frame(self, padding=8)
        wrap.pack(fill="both", expand=True)
        self.tree = ttk.Treeview(wrap, columns=[c[0] for c in self.COLS], show="headings", selectmode="browse")
        for key, label, width in self.COLS:
            self.tree.heading(key, text=label)
            self.tree.column(key, width=width, anchor="center" if key in ("days", "status", "expiry_date") else "w")
        for st, col in STATUS_COLORS.items():
            self.tree.tag_configure(st, background=col)
        vs = ttk.Scrollbar(wrap, orient="vertical", command=self.tree.yview)
        hs = ttk.Scrollbar(wrap, orient="horizontal", command=self.tree.xview)
        self.tree.configure(yscrollcommand=vs.set, xscrollcommand=hs.set)
        self.tree.grid(row=0, column=0, sticky="nsew")
        vs.grid(row=0, column=1, sticky="ns")
        hs.grid(row=1, column=0, sticky="ew")
        wrap.rowconfigure(0, weight=1)
        wrap.columnconfigure(0, weight=1)
        self.tree.bind("<Double-1>", lambda _e: self.edit())

    # ---- data
    def warn_days(self):
        try:
            return max(1, int(self.warn.get()))
        except (ValueError, tk.TclError):
            return 30

    def refresh(self):
        wd = self.warn_days()
        self.tree.delete(*self.tree.get_children())
        counts = {"Valid": 0, "Expiring Soon": 0, "Expired": 0, "No Date": 0}
        q = self.f_search.get().strip().lower()
        for row in self.db.all():
            st = status_of(row["expiry_date"], wd)
            counts[st] += 1
            if self.f_type.get() != "All" and row["equipment_type"] != self.f_type.get():
                continue
            if self.f_status.get() != "All" and st != self.f_status.get():
                continue
            if q and q not in " ".join(str(row[k] or "") for k in KEYS).lower():
                continue
            n = days_left(row["expiry_date"])
            vals = [fmt_date(row[k]) if k == "expiry_date" else (row[k] or "")
                    for k, _, _ in self.COLS if k not in ("days", "status")]
            vals.insert(9, "" if n is None else n)
            vals.insert(10, st)
            self.tree.insert("", "end", iid=str(row["id"]), values=vals, tags=(st,))
        self.lbl["Total"].config(text=str(sum(counts.values())))
        for k in ("Valid", "Expiring Soon", "Expired"):
            self.lbl[k].config(text=str(counts[k]))

    def selected(self):
        sel = self.tree.selection()
        return int(sel[0]) if sel else None

    # ---- actions
    def add(self):
        EquipmentForm(self, self.db, on_save=self.refresh)

    def edit(self):
        rid = self.selected()
        if rid is None:
            messagebox.showinfo("Select", "Select an equipment row first.")
            return
        EquipmentForm(self, self.db, rid=rid, on_save=self.refresh)

    def delete(self):
        rid = self.selected()
        if rid is None:
            messagebox.showinfo("Select", "Select an equipment row first.")
            return
        if messagebox.askyesno("Delete", "Delete the selected equipment record?"):
            self.db.delete(rid)
            self.refresh()

    def sample(self):
        n = self.db.load_sample()
        self.refresh()
        messagebox.showinfo("Sample data", f"{n} sample equipment record(s) added.")

    def startup_alert(self):
        wd = self.warn_days()
        exp = soon = 0
        for r in self.db.all():
            st = status_of(r["expiry_date"], wd)
            exp += st == "Expired"
            soon += st == "Expiring Soon"
        if exp or soon:
            messagebox.showwarning("Certificate alert", f"Expired certificates: {exp}\nExpiring within {wd} days: {soon}")

    # ---- Excel
    def template(self):
        path = filedialog.asksaveasfilename(defaultextension=".xlsx", initialfile="Equipment_Import_Template.xlsx",
                                            filetypes=[("Excel", "*.xlsx")])
        if not path:
            return
        wb = Workbook()
        ws = wb.active
        ws.title = "Equipment"
        ws.append([LABELS[k] for k in KEYS])
        for row in SAMPLE[:3]:
            ws.append([fmt_date(v) if k in DATE_KEYS else v for k, v in zip(KEYS, row)])
        self.style_sheet(ws)
        wb.save(path)
        messagebox.showinfo("Template", f"Template saved:\n{path}\n\nDates: DD-MM-YYYY. Equipment ID and Type are required.")

    @staticmethod
    def style_sheet(ws):
        for cell in ws[1]:
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = PatternFill("solid", fgColor="1F4E78")
            cell.alignment = Alignment(horizontal="center")
        for i, col in enumerate(ws.columns, 1):
            width = max(len(str(c.value or "")) for c in col) + 3
            ws.column_dimensions[get_column_letter(i)].width = min(max(width, 12), 40)
        ws.freeze_panes = "A2"

    def import_excel(self):
        path = filedialog.askopenfilename(filetypes=[("Excel", "*.xlsx *.xlsm")])
        if not path:
            return
        try:
            wb = load_workbook(path, data_only=True)
            ws = wb.active
            rows = list(ws.iter_rows(values_only=True))
        except Exception as e:  # noqa: BLE001
            messagebox.showerror("Import failed", f"Could not read the file:\n{e}")
            return
        if not rows:
            messagebox.showerror("Import failed", "The sheet is empty.")
            return
        lookup = {}
        for k, label in FIELDS:
            lookup[label.lower().strip()] = k
            lookup[k] = k
        colmap = {i: lookup[str(h).lower().strip()] for i, h in enumerate(rows[0]) if h and str(h).lower().strip() in lookup}
        if "tag_no" not in colmap.values() or "equipment_type" not in colmap.values():
            messagebox.showerror("Import failed", "Header row must contain 'Equipment ID' and 'Equipment Type'.\n"
                                                  "Use 'Download Excel Template' for the correct format.")
            return
        added = updated = 0
        problems = []
        for n, row in enumerate(rows[1:], start=2):
            if not any(c not in (None, "") for c in row):
                continue
            rec = {k: "" for k in KEYS}
            for i, key in colmap.items():
                v = row[i] if i < len(row) else None
                if key in DATE_KEYS:
                    try:
                        d = parse_date(v)
                    except ValueError as e:
                        problems.append(f"Row {n}: {e}")
                        d = None
                    rec[key] = d.isoformat() if d else ""
                else:
                    if isinstance(v, float) and v.is_integer():
                        v = int(v)
                    rec[key] = "" if v is None else str(v).strip()
            if not rec["tag_no"] or not rec["equipment_type"]:
                problems.append(f"Row {n}: skipped (Equipment ID / Type missing)")
                continue
            rec["equipment_type"] = normalize_type(rec["equipment_type"])
            existing = self.db.find_tag(rec["tag_no"])
            if existing:
                self.db.update(existing["id"], rec)
                updated += 1
            else:
                self.db.insert(rec)
                added += 1
        self.refresh()
        msg = f"Added: {added}\nUpdated (same Equipment ID): {updated}\nIssues: {len(problems)}"
        if problems:
            msg += "\n\n" + "\n".join(problems[:12]) + ("\n..." if len(problems) > 12 else "")
        messagebox.showinfo("Import complete", msg)

    def export_excel(self):
        path = filedialog.asksaveasfilename(defaultextension=".xlsx",
                                            initialfile=f"Equipment_Certificates_{date.today():%Y%m%d}.xlsx",
                                            filetypes=[("Excel", "*.xlsx")])
        if not path:
            return
        wd = self.warn_days()
        wb = Workbook()
        ws = wb.active
        ws.title = "Equipment"
        ws.append([LABELS[k] for k in KEYS] + ["Days Left", "Status"])
        fills = {k: PatternFill("solid", fgColor=v.lstrip("#")) for k, v in STATUS_COLORS.items()}
        for row in self.db.all():
            st = status_of(row["expiry_date"], wd)
            ws.append([fmt_date(row[k]) if k in DATE_KEYS else (row[k] or "") for k in KEYS]
                      + [days_left(row["expiry_date"]), st])
            for cell in ws[ws.max_row]:
                cell.fill = fills[st]
        self.style_sheet(ws)
        wb.save(path)
        messagebox.showinfo("Export", f"Exported to:\n{path}")


if __name__ == "__main__":
    App().mainloop()
