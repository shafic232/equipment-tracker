"""
Equipment Certificate Expiry Tracker v2 (modern look, Windows desktop)
Manlift | Crane | Scissor Lift | Tower Light
Needs: Python 3.9+, pip install openpyxl   (no other packages)
Data: %APPDATA%\\EquipmentCertTracker\\equipment.db  (old v1 data is upgraded automatically)
"""
import os, shutil, sqlite3, tkinter as tk
from datetime import date, datetime, timedelta
from tkinter import filedialog, messagebox, ttk
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

APP_DIR = os.path.join(os.environ.get("APPDATA", os.path.expanduser("~")), "EquipmentCertTracker")
os.makedirs(APP_DIR, exist_ok=True)
DB_PATH = os.path.join(APP_DIR, "equipment.db")
TYPES = ["Manlift", "Crane", "Scissor Lift", "Tower Light"]
OPS = ["Active", "Idle", "Under Maintenance", "Out of Service"]
STS = ["Valid", "Expiring Soon", "Expired", "No Date"]
FIELDS = [("tag_no", "Equipment ID"), ("equipment_type", "Equipment Type"), ("make", "Make"), ("model", "Model"),
          ("serial_no", "Serial No"), ("capacity", "Capacity"), ("year_mfg", "Year of Manufacture"),
          ("location", "Location / Site"), ("owner", "Owner / Contractor"), ("responsible", "Responsible Person"),
          ("op_status", "Operating Status"), ("cert_type", "Certificate Type"), ("cert_no", "Certificate No"),
          ("inspection_date", "Inspection Date"), ("expiry_date", "Expiry Date"), ("inspection_body", "Inspection Body"),
          ("cert_file", "Certificate File (path)"), ("remarks", "Remarks")]
KEYS = [k for k, _ in FIELDS]
LABELS = dict(FIELDS)
DK = ("inspection_date", "expiry_date")
SAMPLE = [("ML-001", "Manlift", "JLG", "600S", "JLG60S1234", "230 kg / 18 m", "2019", "Jeddah - Plant A", "ABC Contracting", "Ahmed", "Third Party Inspection", "TPI-0101", "Bureau Veritas", 200),
          ("ML-002", "Manlift", "Genie", "Z-45", "GZ45-55871", "227 kg / 14 m", "2020", "Jeddah - Port", "ABC Contracting", "Ahmed", "Third Party Inspection", "TPI-0780", "TUV", 15),
          ("CR-001", "Crane", "Liebherr", "LTM 1100", "LB1100-7788", "100 ton", "2017", "Yanbu Site", "Gulf Lifting Co", "Khalid", "Load Test Certificate", "LT-0045", "Lloyd's Register", 300),
          ("CR-002", "Crane", "Tadano", "GR-250N", "TD250-3321", "25 ton", "2016", "Jeddah - Plant B", "Gulf Lifting Co", "Khalid", "Load Test Certificate", "LT-0310", "Bureau Veritas", -10),
          ("SL-001", "Scissor Lift", "Skyjack", "SJIII 4632", "SJ4632-9012", "350 kg / 5.7 m", "2021", "Jeddah - Warehouse", "ABC Contracting", "Omar", "Third Party Inspection", "TPI-0555", "TUV", 90),
          ("SL-002", "Scissor Lift", "Genie", "GS-1930", "GS1930-4410", "227 kg / 5.8 m", "2018", "Jeddah - Plant A", "Rapid Rentals", "Omar", "Third Party Inspection", "TPI-0600", "SGS", 25),
          ("TL-001", "Tower Light", "Atlas Copco", "HiLight H5+", "AC-H5-0099", "4 x 350 W LED", "2022", "Yanbu Site", "Rapid Rentals", "Sami", "Electrical Safety Certificate", "ES-0021", "SGS", 180),
          ("TL-002", "Tower Light", "Generac", "VT-Pro", "GN-VT-1155", "4 x 1000 W MH", "2015", "Jeddah - Port", "ABC Contracting", "Sami", "Electrical Safety Certificate", "ES-0110", "SGS", -45)]
T = {"light": dict(bg="#f1f5f9", card="#ffffff", fg="#1e293b", mut="#64748b", pri="#2563eb", hd="#0f2744", bd="#e2e8f0",
                   Valid="#dcfce7", **{"Expiring Soon": "#fef3c7"}, Expired="#fee2e2", **{"No Date": "#eef0f3"}),
     "dark": dict(bg="#0f172a", card="#1e293b", fg="#e2e8f0", mut="#94a3b8", pri="#3b82f6", hd="#020617", bd="#334155",
                  Valid="#14532d", **{"Expiring Soon": "#713f12"}, Expired="#7f1d1d", **{"No Date": "#334155"})}
BAR = {"Valid": "#22c55e", "Expiring Soon": "#f59e0b", "Expired": "#ef4444", "No Date": "#9ca3af"}


def parse_date(v):
    if v is None or v == "": return None
    if isinstance(v, datetime): return v.date()
    if isinstance(v, date): return v
    s = str(v).strip()
    if not s: return None
    for f in ("%Y-%m-%d", "%d-%m-%Y", "%d/%m/%Y", "%d.%m.%Y", "%d-%b-%Y", "%d %b %Y", "%d-%B-%Y", "%Y/%m/%d"):
        try: return datetime.strptime(s, f).date()
        except ValueError: pass
    raise ValueError(f"Unrecognised date: {s}")

def fmt(iso):
    d = parse_date(iso) if iso else None
    return d.strftime("%d-%m-%Y") if d else ""

def dleft(iso):
    d = parse_date(iso) if iso else None
    return (d - date.today()).days if d else None

def status(iso, wd):
    n = dleft(iso)
    return "No Date" if n is None else "Expired" if n < 0 else "Expiring Soon" if n <= wd else "Valid"

def ntype(t):
    t = str(t or "").strip()
    for k in TYPES:
        if t.lower().replace(" ", "") == k.lower().replace(" ", ""): return k
    return t.title()


class DB:
    def __init__(self):
        self.open()
    def open(self):
        self.conn = sqlite3.connect(DB_PATH); self.conn.row_factory = sqlite3.Row
        c = self.conn
        c.execute("CREATE TABLE IF NOT EXISTS equipment (id INTEGER PRIMARY KEY AUTOINCREMENT, tag_no TEXT UNIQUE NOT NULL)")
        have = {r["name"] for r in c.execute("PRAGMA table_info(equipment)")}
        for k in KEYS:
            if k not in have: c.execute(f"ALTER TABLE equipment ADD COLUMN {k} TEXT")
        c.execute("CREATE TABLE IF NOT EXISTS cert_history (id INTEGER PRIMARY KEY AUTOINCREMENT, tag_no TEXT, cert_type TEXT, cert_no TEXT, inspection_date TEXT, expiry_date TEXT, inspection_body TEXT, archived_on TEXT)")
        c.execute("CREATE TABLE IF NOT EXISTS settings (k TEXT PRIMARY KEY, v TEXT)")
        c.commit()
    def setting(self, k, d=None):
        r = self.conn.execute("SELECT v FROM settings WHERE k=?", (k,)).fetchone()
        return r["v"] if r else d
    def put(self, k, v):
        self.conn.execute("INSERT OR REPLACE INTO settings VALUES (?,?)", (k, str(v))); self.conn.commit()
    def all(self): return [dict(r) for r in self.conn.execute("SELECT * FROM equipment")]
    def get(self, rid): return self.conn.execute("SELECT * FROM equipment WHERE id=?", (rid,)).fetchone()
    def find(self, tag): return self.conn.execute("SELECT id FROM equipment WHERE tag_no=?", (tag,)).fetchone()
    def insert(self, r):
        self.conn.execute(f"INSERT INTO equipment ({','.join(KEYS)}) VALUES ({','.join('?'*len(KEYS))})", [r.get(k, "") for k in KEYS]); self.conn.commit()
    def update(self, rid, r):
        self.conn.execute(f"UPDATE equipment SET {','.join(k+'=?' for k in KEYS)} WHERE id=?", [r.get(k, "") for k in KEYS] + [rid]); self.conn.commit()
    def delete(self, rid): self.conn.execute("DELETE FROM equipment WHERE id=?", (rid,)); self.conn.commit()
    def renew(self, rid, n):
        o = dict(self.get(rid))
        self.conn.execute("INSERT INTO cert_history (tag_no,cert_type,cert_no,inspection_date,expiry_date,inspection_body,archived_on) VALUES (?,?,?,?,?,?,?)",
                          (o["tag_no"], o["cert_type"], o["cert_no"], o["inspection_date"], o["expiry_date"], o["inspection_body"], date.today().isoformat()))
        self.conn.execute("UPDATE equipment SET cert_no=?,inspection_date=?,expiry_date=?,inspection_body=? WHERE id=?",
                          (n["cert_no"], n["inspection_date"], n["expiry_date"], n["inspection_body"], rid)); self.conn.commit()
    def history(self, tag): return self.conn.execute("SELECT * FROM cert_history WHERE tag_no=? ORDER BY expiry_date DESC", (tag,)).fetchall()
    def sample(self):
        n = 0
        for s in SAMPLE:
            if self.find(s[0]): continue
            exp = date.today() + timedelta(days=s[13])
            r = dict(zip(["tag_no", "equipment_type", "make", "model", "serial_no", "capacity", "year_mfg", "location", "owner", "responsible", "cert_type", "cert_no", "inspection_body"], s[:13]))
            r.update(expiry_date=exp.isoformat(), inspection_date=(exp - timedelta(days=365)).isoformat(),
                     op_status="Out of Service" if s[13] < 0 else "Active")
            self.insert(r); n += 1
        return n


class Form(tk.Toplevel):
    def __init__(self, app, rid=None, preset=None):
        super().__init__(app); self.app, self.rid = app, rid
        self.title("Edit Equipment" if rid else "Add New Equipment"); self.configure(bg=app.t["bg"]); self.transient(app); self.grab_set()
        ex = dict(app.db.get(rid)) if rid else dict(preset or {})
        f = ttk.Frame(self, padding=16); f.pack(); self.v = {}
        for i, (k, lab) in enumerate(FIELDS):
            r, c = divmod(i, 2)
            ttk.Label(f, text=lab + (" *" if k in ("tag_no", "equipment_type") else "")).grid(row=r, column=c*2, sticky="e", padx=(12, 6), pady=4)
            val = fmt(ex.get(k)) if k in DK else (ex.get(k) or ("Active" if k == "op_status" else ""))
            self.v[k] = tk.StringVar(value=val)
            if k in ("equipment_type", "op_status"):
                w = ttk.Combobox(f, textvariable=self.v[k], values=TYPES if k == "equipment_type" else OPS, width=27)
            elif k == "cert_file":
                w = ttk.Frame(f); ttk.Entry(w, textvariable=self.v[k], width=24).pack(side="left")
                ttk.Button(w, text="…", width=3, command=self.browse).pack(side="left", padx=2)
            else: w = ttk.Entry(f, textvariable=self.v[k], width=30)
            w.grid(row=r, column=c*2+1, sticky="w", pady=4)
        n = len(FIELDS) // 2 + 1
        ttk.Label(f, text="Dates: DD-MM-YYYY    * required", foreground=app.t["mut"]).grid(row=n, column=0, columnspan=4, pady=(8, 0))
        b = ttk.Frame(f); b.grid(row=n+1, column=0, columnspan=4, pady=10)
        ttk.Button(b, text="Save", style="Accent.TButton", command=self.save).pack(side="left", padx=6)
        ttk.Button(b, text="Cancel", command=self.destroy).pack(side="left", padx=6)
    def browse(self):
        p = filedialog.askopenfilename(parent=self)
        if p: self.v["cert_file"].set(p)
    def save(self):
        r = {k: v.get().strip() for k, v in self.v.items()}
        if not r["tag_no"] or not r["equipment_type"]:
            return messagebox.showerror("Missing", "Equipment ID and Type are required.", parent=self)
        r["equipment_type"] = ntype(r["equipment_type"]); r["op_status"] = r["op_status"] or "Active"
        try:
            d = {}
            for k in DK:
                d[k] = parse_date(r[k]); r[k] = d[k].isoformat() if d[k] else ""
        except ValueError as e: return messagebox.showerror("Invalid date", str(e), parent=self)
        if d["inspection_date"] and d["expiry_date"] and d["expiry_date"] < d["inspection_date"]:
            return messagebox.showerror("Invalid", "Expiry date is before inspection date.", parent=self)
        dup = self.app.db.find(r["tag_no"])
        if dup and dup["id"] != self.rid: return messagebox.showerror("Duplicate", "Equipment ID already exists.", parent=self)
        self.app.db.update(self.rid, r) if self.rid else self.app.db.insert(r)
        self.app.refresh(); self.destroy()


class Renew(tk.Toplevel):
    def __init__(self, app, rid):
        super().__init__(app); self.app, self.rid = app, rid
        o = app.db.get(rid); self.title(f"Renew certificate - {o['tag_no']}"); self.configure(bg=app.t["bg"]); self.transient(app); self.grab_set()
        f = ttk.Frame(self, padding=16); f.pack(); self.v = {}
        init = {"cert_no": "", "inspection_date": fmt(date.today().isoformat()), "expiry_date": fmt((date.today() + timedelta(days=365)).isoformat()), "inspection_body": o["inspection_body"] or ""}
        for i, k in enumerate(["cert_no", "inspection_date", "expiry_date", "inspection_body"]):
            ttk.Label(f, text=LABELS[k]).grid(row=i, column=0, sticky="e", padx=6, pady=5)
            self.v[k] = tk.StringVar(value=init[k]); ttk.Entry(f, textvariable=self.v[k], width=30).grid(row=i, column=1, pady=5)
        ttk.Label(f, text="The old certificate is saved in history.", foreground=app.t["mut"]).grid(row=4, column=0, columnspan=2, pady=4)
        b = ttk.Frame(f); b.grid(row=5, column=0, columnspan=2, pady=8)
        ttk.Button(b, text="Renew", style="Accent.TButton", command=self.save).pack(side="left", padx=6)
        ttk.Button(b, text="Cancel", command=self.destroy).pack(side="left")
    def save(self):
        r = {k: v.get().strip() for k, v in self.v.items()}
        try:
            for k in DK: d = parse_date(r[k]); r[k] = d.isoformat() if d else ""
        except ValueError as e: return messagebox.showerror("Invalid date", str(e), parent=self)
        if not r["expiry_date"]: return messagebox.showerror("Missing", "Expiry date is required.", parent=self)
        self.app.db.renew(self.rid, r); self.app.refresh(); self.destroy()


class App(tk.Tk):
    COLS = [("tag_no", "Equipment ID", 95), ("equipment_type", "Type", 100), ("mm", "Make / Model", 150), ("serial_no", "Serial No", 110),
            ("capacity", "Capacity", 115), ("location", "Location", 135), ("op_status", "Operating", 115), ("cert_no", "Certificate No", 110),
            ("expiry_date", "Expiry", 90), ("days", "Days Left", 70), ("status", "Status", 105)]

    def __init__(self):
        super().__init__(); self.title("Equipment Certificate Expiry Tracker"); self.geometry("1360x760"); self.minsize(1100, 600)
        self.db = DB(); self.theme = self.db.setting("theme", "light"); self.t = T[self.theme]
        self.warn = tk.IntVar(value=int(self.db.setting("warn", 30)))
        self.ft, self.fs, self.fq = tk.StringVar(value="All"), tk.StringVar(value="All"), tk.StringVar()
        self.sort, self.rev, self.shown, self.bytype = "expiry_date", False, [], {}
        self.style = ttk.Style(self); self.style.theme_use("clam"); self.build(); self.apply_theme(); self.refresh()
        self.bind("<Control-n>", lambda e: self.add()); self.bind("<Control-f>", lambda e: self.search.focus_set())
        self.after(500, self.alert)

    def build(self):
        h = ttk.Frame(self, style="Head.TFrame", padding=(18, 12)); h.pack(fill="x")
        ttk.Label(h, text="🏗  Equipment Certificate Expiry Tracker", style="Head.TLabel").pack(side="left")
        for txt, cmd in (("🌓 Theme", self.toggle), ("Restore", self.restore), ("Backup", self.backup)):
            ttk.Button(h, text=txt, command=cmd).pack(side="right", padx=3)
        top = ttk.Frame(self, padding=(14, 12, 14, 4)); top.pack(fill="x"); self.num = {}
        for name in ("Total", "Valid", "Expiring Soon", "Expired"):
            c = ttk.Frame(top, style="Card.TFrame", padding=(22, 10)); c.pack(side="left", padx=(0, 10))
            n = ttk.Label(c, text="0", style="Card.TLabel", font=("Segoe UI", 24, "bold")); n.pack()
            ttk.Label(c, text=name, style="Mut.TLabel").pack(); self.num[name] = n
        self.cv = tk.Canvas(top, height=100, highlightthickness=0); self.cv.pack(side="left", fill="x", expand=True)
        self.cv.bind("<Configure>", lambda e: self.chart())
        bar = ttk.Frame(self, padding=(14, 6)); bar.pack(fill="x")
        for txt, cmd, st in (("＋ Add", self.add, "Accent.TButton"), ("Edit", self.edit, "TButton"), ("Renew", self.renew, "TButton"), ("Duplicate", self.dup, "TButton"), ("Delete", self.delete, "TButton"),
                             ("Import Excel", self.imp, "TButton"), ("Export Excel", self.exp, "TButton"), ("Template", self.tpl, "TButton"), ("Sample Data", self.sample, "TButton")):
            ttk.Button(bar, text=txt, style=st, command=cmd).pack(side="left", padx=3)
        fl = ttk.Frame(self, padding=(14, 0, 14, 6)); fl.pack(fill="x")
        ttk.Label(fl, text="Type").pack(side="left")
        a = ttk.Combobox(fl, textvariable=self.ft, values=["All"] + TYPES, width=13, state="readonly"); a.pack(side="left", padx=5)
        ttk.Label(fl, text="Status").pack(side="left", padx=(8, 0))
        b = ttk.Combobox(fl, textvariable=self.fs, values=["All"] + STS, width=13, state="readonly"); b.pack(side="left", padx=5)
        ttk.Label(fl, text="Search").pack(side="left", padx=(8, 0))
        self.search = ttk.Entry(fl, textvariable=self.fq, width=26); self.search.pack(side="left", padx=5)
        ttk.Label(fl, text="Warn days").pack(side="left", padx=(12, 0))
        sp = ttk.Spinbox(fl, from_=1, to=365, textvariable=self.warn, width=5, command=self.warned); sp.pack(side="left", padx=5)
        for w in (a, b): w.bind("<<ComboboxSelected>>", lambda e: self.refresh())
        self.search.bind("<KeyRelease>", lambda e: self.refresh()); sp.bind("<KeyRelease>", lambda e: self.warned())
        w = ttk.Frame(self, padding=(14, 0)); w.pack(fill="both", expand=True)
        self.tree = ttk.Treeview(w, columns=[c[0] for c in self.COLS], show="headings", selectmode="browse")
        for k, l, wd in self.COLS:
            self.tree.heading(k, text=l, command=lambda k=k: self.sortby(k)); self.tree.column(k, width=wd, anchor="center" if k in ("days", "status", "expiry_date") else "w")
        vs = ttk.Scrollbar(w, command=self.tree.yview); self.tree.configure(yscrollcommand=vs.set)
        self.tree.pack(side="left", fill="both", expand=True); vs.pack(side="right", fill="y")
        self.tree.bind("<Double-1>", lambda e: self.edit()); self.tree.bind("<<TreeviewSelect>>", lambda e: self.detail())
        self.tree.bind("<Delete>", lambda e: self.delete()); self.tree.bind("<Button-3>", self.popup)
        self.menu = tk.Menu(self, tearoff=0)
        for txt, cmd in (("Edit", self.edit), ("Renew certificate", self.renew), ("Renewal history", self.hist), ("Open certificate file", self.openfile), ("Duplicate", self.dup), ("Delete", self.delete)):
            self.menu.add_command(label=txt, command=cmd)
        d = ttk.Frame(self, style="Card.TFrame", padding=(14, 8)); d.pack(fill="x", padx=14, pady=8)
        self.info = tk.StringVar(value="Select an equipment row to see full details.")
        ttk.Label(d, textvariable=self.info, style="Card.TLabel", justify="left").pack(side="left")
        ttk.Button(d, text="History", command=self.hist).pack(side="right", padx=3)
        ttk.Button(d, text="Open Certificate File", command=self.openfile).pack(side="right", padx=3)
        self.bar = tk.StringVar(); ttk.Label(self, textvariable=self.bar, style="Mut.TLabel", padding=(14, 0, 14, 6)).pack(fill="x")

    def apply_theme(self):
        t, s = self.t, self.style; self.configure(bg=t["bg"])
        s.configure(".", background=t["bg"], foreground=t["fg"], font=("Segoe UI", 10), bordercolor=t["bd"], lightcolor=t["bg"], darkcolor=t["bg"])
        s.configure("Card.TFrame", background=t["card"]); s.configure("Card.TLabel", background=t["card"], foreground=t["fg"])
        s.configure("Mut.TLabel", foreground=t["mut"]); s.configure("Head.TFrame", background=t["hd"])
        s.configure("Head.TLabel", background=t["hd"], foreground="#fff", font=("Segoe UI", 15, "bold"))
        s.configure("TButton", padding=(11, 6), relief="flat", background=t["card"], foreground=t["fg"], bordercolor=t["bd"])
        s.map("TButton", background=[("active", t["bd"])])
        s.configure("Accent.TButton", background=t["pri"], foreground="#fff"); s.map("Accent.TButton", background=[("active", "#1d4ed8")])
        s.configure("TEntry", fieldbackground=t["card"], foreground=t["fg"]); s.configure("TCombobox", fieldbackground=t["card"], foreground=t["fg"], background=t["card"])
        s.configure("TSpinbox", fieldbackground=t["card"], foreground=t["fg"])
        s.configure("Treeview", background=t["card"], fieldbackground=t["card"], foreground=t["fg"], rowheight=30, borderwidth=0)
        s.configure("Treeview.Heading", background=t["hd"], foreground="#fff", font=("Segoe UI", 10, "bold"), relief="flat")
        s.map("Treeview", background=[("selected", t["pri"])], foreground=[("selected", "#fff")])
        for k, c in (("Total", t["fg"]), ("Valid", "#16a34a"), ("Expiring Soon", "#d97706"), ("Expired", "#dc2626")): self.num[k].configure(foreground=c)
        for st in STS: self.tree.tag_configure(st, background=t[st], foreground=t["fg"])
        self.cv.configure(bg=t["bg"]); self.chart()

    def toggle(self):
        self.theme = "dark" if self.theme == "light" else "light"; self.t = T[self.theme]; self.db.put("theme", self.theme); self.apply_theme()

    def wd(self):
        try: return max(1, int(self.warn.get()))
        except (ValueError, tk.TclError): return 30
    def warned(self): self.db.put("warn", self.wd()); self.refresh()

    def sortby(self, k):
        self.rev = not self.rev if self.sort == k else False; self.sort = k; self.refresh()

    def refresh(self):
        wd, q = self.wd(), self.fq.get().strip().lower(); rows = []; cnt = dict.fromkeys(STS, 0); self.bytype = {t: dict.fromkeys(STS, 0) for t in TYPES}
        for r in self.db.all():
            r["_st"] = status(r["expiry_date"], wd); r["_n"] = dleft(r["expiry_date"]); cnt[r["_st"]] += 1
            self.bytype.setdefault(r["equipment_type"], dict.fromkeys(STS, 0))[r["_st"]] += 1
            if self.ft.get() != "All" and r["equipment_type"] != self.ft.get(): continue
            if self.fs.get() != "All" and r["_st"] != self.fs.get(): continue
            if q and q not in " ".join(str(r.get(k) or "") for k in KEYS).lower(): continue
            rows.append(r)
        key = {"days": lambda r: (r["_n"] is None, r["_n"] or 0), "status": lambda r: STS.index(r["_st"]), "mm": lambda r: f"{r['make']} {r['model']}".lower(),
               "expiry_date": lambda r: (not r["expiry_date"], r["expiry_date"] or "")}.get(self.sort, lambda r: str(r.get(self.sort) or "").lower())
        rows.sort(key=key, reverse=self.rev); self.shown = rows; self.tree.delete(*self.tree.get_children())
        for r in rows:
            v = [r["_st"] if k == "status" else ("" if r["_n"] is None else r["_n"]) if k == "days" else f"{r['make'] or ''} {r['model'] or ''}".strip() if k == "mm"
                 else fmt(r[k]) if k == "expiry_date" else (r.get(k) or "") for k, _, _ in self.COLS]
            self.tree.insert("", "end", iid=str(r["id"]), values=v, tags=(r["_st"],))
        self.num["Total"].config(text=str(sum(cnt.values())))
        for k in STS[:3]: self.num[k].config(text=str(cnt[k]))
        self.bar.set(f"Showing {len(rows)} of {sum(cnt.values())} records   |   Click a column heading to sort   |   Ctrl+N add, Ctrl+F search, right-click for more"); self.chart(); self.detail()

    def chart(self):
        c = self.cv; c.delete("all"); w = max(c.winfo_width(), 360); mx = max([sum(v.values()) for v in self.bytype.values()] + [1]); sc = (w - 150) / mx
        for i, (tp, v) in enumerate(self.bytype.items()):
            y = 8 + i * 22; x = 100; c.create_text(4, y + 8, text=tp, anchor="w", fill=self.t["fg"], font=("Segoe UI", 9))
            for s in STS:
                if v[s]: c.create_rectangle(x, y, x + v[s] * sc, y + 16, fill=BAR[s], outline=""); x += v[s] * sc
            c.create_text(x + 6, y + 8, text=str(sum(v.values())), anchor="w", fill=self.t["mut"], font=("Segoe UI", 9))

    def sel(self, warn=True):
        s = self.tree.selection()
        if not s and warn: messagebox.showinfo("Select", "Select an equipment row first.")
        return int(s[0]) if s else None

    def detail(self):
        i = self.sel(False)
        if i is None: return self.info.set("Select an equipment row to see full details.")
        r = next((x for x in self.shown if x["id"] == i), None)
        if r: self.info.set(f"{r['tag_no']}  •  {r['equipment_type']}  •  {r['make']} {r['model']}  •  S/N {r['serial_no']}  •  {r['capacity']}  •  Year {r['year_mfg']}\n"
                            f"Site: {r['location']}   Owner: {r['owner']}   Responsible: {r['responsible']}   Operating: {r['op_status']}\n"
                            f"Certificate: {r['cert_type']} {r['cert_no']}   Inspected: {fmt(r['inspection_date'])}   Expires: {fmt(r['expiry_date'])}   By: {r['inspection_body']}\nRemarks: {r['remarks'] or '-'}")

    def popup(self, e):
        i = self.tree.identify_row(e.y)
        if i: self.tree.selection_set(i); self.menu.tk_popup(e.x_root, e.y_root)

    def add(self): Form(self)
    def edit(self):
        i = self.sel(); i is not None and Form(self, rid=i)
    def dup(self):
        i = self.sel()
        if i is not None: r = dict(self.db.get(i)); r["tag_no"] = ""; Form(self, preset=r)
    def renew(self):
        i = self.sel(); i is not None and Renew(self, i)
    def delete(self):
        i = self.sel()
        if i is not None and messagebox.askyesno("Delete", "Delete the selected equipment?"): self.db.delete(i); self.refresh()
    def openfile(self):
        i = self.sel()
        if i is None: return
        p = self.db.get(i)["cert_file"]
        if p and os.path.exists(p): os.startfile(p)
        else: messagebox.showinfo("Certificate file", "No file attached, or the file was not found.\nAdd a path in Edit > Certificate File.")
    def hist(self):
        i = self.sel()
        if i is None: return
        r = self.db.get(i); w = tk.Toplevel(self); w.title(f"Certificate history - {r['tag_no']}"); w.geometry("700x300")
        tv = ttk.Treeview(w, columns=("c", "n", "i", "e", "b", "a"), show="headings")
        for k, l in zip(("c", "n", "i", "e", "b", "a"), ("Certificate Type", "Certificate No", "Inspected", "Expired", "Body", "Archived on")): tv.heading(k, text=l); tv.column(k, width=110)
        tv.insert("", "end", values=(r["cert_type"], r["cert_no"], fmt(r["inspection_date"]), fmt(r["expiry_date"]), r["inspection_body"], "CURRENT"))
        for h in self.db.history(r["tag_no"]): tv.insert("", "end", values=(h["cert_type"], h["cert_no"], fmt(h["inspection_date"]), fmt(h["expiry_date"]), h["inspection_body"], fmt(h["archived_on"])))
        tv.pack(fill="both", expand=True)
    def sample(self): n = self.db.sample(); self.refresh(); messagebox.showinfo("Sample data", f"{n} sample record(s) added.")
    def alert(self):
        e = sum(1 for r in self.db.all() if status(r["expiry_date"], self.wd()) == "Expired"); s = sum(1 for r in self.db.all() if status(r["expiry_date"], self.wd()) == "Expiring Soon")
        if e or s: messagebox.showwarning("Certificate alert", f"Expired: {e}\nExpiring within {self.wd()} days: {s}")

    def backup(self):
        p = filedialog.asksaveasfilename(defaultextension=".db", initialfile=f"equipment_backup_{date.today():%Y%m%d}.db", filetypes=[("Backup", "*.db")])
        if p: d = sqlite3.connect(p); self.db.conn.backup(d); d.close(); messagebox.showinfo("Backup", "Backup saved:\n" + p)
    def restore(self):
        p = filedialog.askopenfilename(filetypes=[("Backup", "*.db")])
        if p and messagebox.askyesno("Restore", "This replaces ALL current data with the backup. Continue?"):
            self.db.conn.close(); shutil.copy(p, DB_PATH); self.db.open(); self.refresh(); messagebox.showinfo("Restore", "Backup restored.")

    @staticmethod
    def style_sheet(ws):
        for c in ws[1]: c.font = Font(bold=True, color="FFFFFF"); c.fill = PatternFill("solid", fgColor="0F2744"); c.alignment = Alignment(horizontal="center")
        for i, col in enumerate(ws.columns, 1): ws.column_dimensions[get_column_letter(i)].width = min(max(max(len(str(c.value or "")) for c in col) + 3, 12), 40)
        ws.freeze_panes = "A2"
    def tpl(self):
        p = filedialog.asksaveasfilename(defaultextension=".xlsx", initialfile="Equipment_Import_Template.xlsx", filetypes=[("Excel", "*.xlsx")])
        if not p: return
        wb = Workbook(); ws = wb.active; ws.title = "Equipment"; ws.append([LABELS[k] for k in KEYS])
        for s in SAMPLE[:3]:
            e = date.today() + timedelta(days=s[13]); r = dict(zip(["tag_no", "equipment_type", "make", "model", "serial_no", "capacity", "year_mfg", "location", "owner", "responsible", "cert_type", "cert_no", "inspection_body"], s[:13]))
            r.update(expiry_date=fmt(e.isoformat()), inspection_date=fmt((e - timedelta(days=365)).isoformat()), op_status="Active"); ws.append([r.get(k, "") for k in KEYS])
        self.style_sheet(ws); wb.save(p); messagebox.showinfo("Template", "Template saved.\nDates: DD-MM-YYYY. Equipment ID and Type are required.")
    def imp(self):
        p = filedialog.askopenfilename(filetypes=[("Excel", "*.xlsx *.xlsm")])
        if not p: return
        try: rows = list(load_workbook(p, data_only=True).active.iter_rows(values_only=True))
        except Exception as e: return messagebox.showerror("Import failed", str(e))
        look = {}
        for k, l in FIELDS: look[l.lower()] = k; look[k] = k
        cm = {i: look[str(h).lower().strip()] for i, h in enumerate(rows[0] if rows else []) if h and str(h).lower().strip() in look}
        if "tag_no" not in cm.values() or "equipment_type" not in cm.values(): return messagebox.showerror("Import failed", "Header row needs 'Equipment ID' and 'Equipment Type'. Use the Template.")
        a = u = 0; pr = []
        for n, row in enumerate(rows[1:], 2):
            if not any(c not in (None, "") for c in row): continue
            r = dict.fromkeys(KEYS, "")
            for i, k in cm.items():
                v = row[i] if i < len(row) else None
                if k in DK:
                    try: d = parse_date(v)
                    except ValueError as e: pr.append(f"Row {n}: {e}"); d = None
                    r[k] = d.isoformat() if d else ""
                else:
                    if isinstance(v, float) and v.is_integer(): v = int(v)
                    r[k] = "" if v is None else str(v).strip()
            if not r["tag_no"] or not r["equipment_type"]: pr.append(f"Row {n}: skipped (ID / Type missing)"); continue
            r["equipment_type"] = ntype(r["equipment_type"]); r["op_status"] = r["op_status"] or "Active"; ex = self.db.find(r["tag_no"])
            if ex: self.db.update(ex["id"], r); u += 1
            else: self.db.insert(r); a += 1
        self.refresh(); messagebox.showinfo("Import complete", f"Added: {a}\nUpdated: {u}\nIssues: {len(pr)}" + ("\n\n" + "\n".join(pr[:12]) if pr else ""))
    def exp(self):
        p = filedialog.asksaveasfilename(defaultextension=".xlsx", initialfile=f"Equipment_Certificates_{date.today():%Y%m%d}.xlsx", filetypes=[("Excel", "*.xlsx")])
        if not p: return
        wb = Workbook(); ws = wb.active; ws.title = "Equipment"; ws.append([LABELS[k] for k in KEYS] + ["Days Left", "Status"])
        fl = {"Valid": "DCFCE7", "Expiring Soon": "FEF3C7", "Expired": "FEE2E2", "No Date": "EEF0F3"}
        for r in self.shown:
            ws.append([fmt(r[k]) if k in DK else (r.get(k) or "") for k in KEYS] + [r["_n"], r["_st"]])
            for c in ws[ws.max_row]: c.fill = PatternFill("solid", fgColor=fl[r["_st"]])
        self.style_sheet(ws); wb.save(p); messagebox.showinfo("Export", f"Exported {len(self.shown)} record(s) (current filter) to:\n{p}")


if __name__ == "__main__":
    App().mainloop()
