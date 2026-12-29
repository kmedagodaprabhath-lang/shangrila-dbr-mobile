import os
import re
import shutil
import datetime
import pandas as pd
import customtkinter as ctk
from tkinter import ttk, filedialog, messagebox

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

# Paths
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
EXCISE_MASTER_PATH = os.path.join(BASE_DIR, "Excise_Master_Mapping.xlsx")
REPORTS_DIR = os.path.join(BASE_DIR, "Excise_FL8_Reports")
os.makedirs(REPORTS_DIR, exist_ok=True)

# Try reusing project's existing data loader
try:
    from inventory_summary_manager import load_movements_df
except Exception:
    load_movements_df = None

# Official FL-8 Columns from S1.xlsx (Exact Order)
EXCISE_CATEGORIES = [
    "BEER", "SPARKLING WINE", "WINE", "WHI", "BRANDY",
    "GIN", "RUM", "VOD", "LIQ", "SHERRY",
    "CIDER", "TEQ", "SAKE", "TODDY", "ARRACK",
]

# Category Alias Mapping (Normalizes System Types / Aperitif -> FL-8 Columns)
CATEGORY_ALIASES = {
    "BEER": "BEER", "MALT": "BEER", "DRAUGHT": "BEER", "LAGER": "BEER",
    "SPARKLING WINE": "SPARKLING WINE", "SPARKLING": "SPARKLING WINE", "CHAMPAGNE": "SPARKLING WINE", "PROSECCO": "SPARKLING WINE",
    "WINE": "WINE", "RED WINE": "WINE", "WHITE WINE": "WINE", "ROSE WINE": "WINE",
    "APERITIF": "WINE", "APERITIFS": "WINE", "VERMOUTH": "WINE", "PORT": "WINE", "FORTIFIED WINE": "WINE",
    "WHI": "WHI", "WHISKY": "WHI", "WHISKEY": "WHI", "SCOTCH": "WHI", "BOURBON": "WHI", "SINGLE MALT": "WHI",
    "BRANDY": "BRANDY", "COGNAC": "BRANDY", "ARMAGNAC": "BRANDY",
    "GIN": "GIN",
    "RUM": "RUM",
    "VOD": "VOD", "VODKA": "VOD",
    "LIQ": "LIQ", "LIQUEUR": "LIQ", "LIQUEURS": "LIQ", "CORDIAL": "LIQ", "BITTERS": "LIQ",
    "SHERRY": "SHERRY",
    "CIDER": "CIDER",
    "TEQ": "TEQ", "TEQUILA": "TEQ", "MEZCAL": "TEQ",
    "SAKE": "SAKE",
    "TODDY": "TODDY",
    "ARRACK": "ARRACK", "LOCAL ARRACK": "ARRACK",
}

# Theme Colors
BG_DARK = "#060d13"
BG_CARD = "#0c1a24"
BG_PANEL = "#071118"
NEON_CYAN = "#00f0ff"
NEON_GREEN = "#06d6a0"
NEON_GOLD = "#ffb703"
TEXT_WHITE = "#ffffff"
TEXT_SILVER = "#cbd5e1"
BORDER_DIM = "#1e3a4c"


def normalize_excise_cat(raw_val: str) -> str:
    """Maps any product type / excise label to one of the 15 official FL-8 columns."""
    if not raw_val or str(raw_val).strip().lower() == "nan":
        return "OTHER"
    key = str(raw_val).strip().upper()
    if key in CATEGORY_ALIASES:
        return CATEGORY_ALIASES[key]
    for alias, target in CATEGORY_ALIASES.items():
        if alias in key:
            return target
    return "OTHER"


def parse_liters(val) -> float:
    """Converts bottle size (e.g. '750ml', '1L', 750, 0.75) to Liters."""
    if pd.isna(val):
        return 0.0
    s = str(val).strip().lower().replace(",", "")
    m = re.search(r"(\d+(\.\d+)?)\s*(ml|cl|l|ltr|litre|liter)?", s)
    if not m:
        return 0.0
    num = float(m.group(1))
    unit = m.group(3) or ""
    if unit == "ml":
        return num / 1000.0
    if unit == "cl":
        return num / 100.0
    if unit in ("l", "ltr", "litre", "liter"):
        return num
    return num / 1000.0 if num >= 10 else num


def _norm_col_name(s: str) -> str:
    return re.sub(r"[\s_\-/]+", "", str(s).strip().lower())


def _find_col(df: pd.DataFrame, candidates: list):
    norm_map = {_norm_col_name(c): c for c in df.columns}
    for cand in candidates:
        nc = _norm_col_name(cand)
        if nc in norm_map:
            return norm_map[nc]
    for col in df.columns:
        ncl = _norm_col_name(col)
        for cand in candidates:
            if _norm_col_name(cand) in ncl:
                return col
    return None


def _load_movements_data() -> pd.DataFrame:
    if load_movements_df is not None:
        try:
            df = load_movements_df()
            if isinstance(df, pd.DataFrame) and not df.empty:
                return df.copy()
        except Exception:
            pass
    for fname in ["Outlet_Movements.xlsx", "Transaction_Data.xlsx", "DBR_Data.xlsx"]:
        fpath = os.path.join(BASE_DIR, fname)
        if os.path.exists(fpath):
            try:
                return pd.read_excel(fpath)
            except Exception:
                continue
    return pd.DataFrame()


def _load_excise_master_map() -> dict:
    """
    Loads Excise_Master_Mapping.xlsx (if uploaded).
    Uses Column E (index 4) for bottle size in Liters if present, and maps item_code/name -> (excise_cat, liters).
    """
    mapping = {}
    if not os.path.exists(EXCISE_MASTER_PATH):
        return mapping
    try:
        mdf = pd.read_excel(EXCISE_MASTER_PATH)
        code_col = _find_col(mdf, ["item_code", "product_code", "code", "sku"])
        name_col = _find_col(mdf, ["item_name", "product_name", "description", "name"])
        cat_col = _find_col(mdf, ["excise_type", "excise_category", "fl8_type", "category", "type", "item_type"])
        size_col = mdf.columns[4] if len(mdf.columns) >= 5 else _find_col(mdf, ["size", "volume", "bottle_size", "ml", "liter", "liters", "uom"])

        for _, row in mdf.iterrows():
            cat = normalize_excise_cat(row[cat_col]) if cat_col else "OTHER"
            liters = parse_liters(row[size_col]) if size_col is not None else 0.0
            if code_col and pd.notna(row[code_col]):
                mapping[str(row[code_col]).strip().upper()] = (cat, liters)
            if name_col and pd.notna(row[name_col]):
                mapping[str(row[name_col]).strip().upper()] = (cat, liters)
    except Exception:
        pass
    return mapping


class ExciseFL8View(ctk.CTkFrame):
    def __init__(self, master, outlet_name: str = "ALL OUTLETS", user_info=None, **kwargs):
        super().__init__(master, fg_color=BG_DARK, **kwargs)
        self.pack(fill="both", expand=True)

        self.user_info = user_info
        today = datetime.date.today()
        first_day = today.replace(day=1)

        self.start_date_var = ctk.StringVar(value=first_day.strftime("%Y-%m-%d"))
        self.end_date_var = ctk.StringVar(value=today.strftime("%Y-%m-%d"))
        self.outlet_var = ctk.StringVar(value=outlet_name if outlet_name else "ALL OUTLETS")

        self.daily_rows = []
        self._build_ui()
        self.refresh_report()

    def _build_ui(self):
        # Header Bar
        hdr = ctk.CTkFrame(self, fg_color=BG_CARD, border_color=NEON_GOLD, border_width=1, corner_radius=12)
        hdr.pack(fill="x", padx=16, pady=(12, 8))

        outlet_title = f"  •  {self.outlet_var.get()}" if self.outlet_var.get() != "ALL OUTLETS" else ""
        ctk.CTkLabel(
            hdr,
            text=f"EXCISE SUMMARY REPORT — FL-8 STOCK BOOK (LITERS){outlet_title}",
            font=("Segoe UI", 16, "bold"),
            text_color=NEON_GOLD,
        ).pack(side="left", padx=16, pady=10)

        ctk.CTkButton(
            hdr,
            text="📤 EXPORT FL-8 EXCEL (.xlsx)",
            command=self.export_fl8_excel,
            fg_color="#133829",
            hover_color="#1e5941",
            border_color=NEON_GREEN,
            border_width=2,
            text_color=NEON_GREEN,
            font=("Segoe UI", 12, "bold"),
            height=34,
            corner_radius=8,
        ).pack(side="right", padx=(6, 14), pady=8)

        ctk.CTkButton(
            hdr,
            text="📁 UPLOAD EXCISE MASTER FILE",
            command=self.upload_excise_master,
            fg_color="#0e2a3b",
            hover_color="#16425c",
            border_color=NEON_CYAN,
            border_width=1,
            text_color=NEON_CYAN,
            font=("Segoe UI", 11, "bold"),
            height=34,
            corner_radius=8,
        ).pack(side="right", padx=6, pady=8)

        # Filter Bar
        flt = ctk.CTkFrame(self, fg_color=BG_PANEL, border_color=BORDER_DIM, border_width=1, corner_radius=10)
        flt.pack(fill="x", padx=16, pady=(0, 8))

        ctk.CTkLabel(flt, text="From Date:", font=("Segoe UI", 12, "bold"), text_color=TEXT_SILVER).pack(side="left", padx=(14, 6), pady=10)
        ctk.CTkEntry(flt, textvariable=self.start_date_var, width=115, height=30, fg_color=BG_CARD, border_color=NEON_CYAN, text_color=TEXT_WHITE).pack(side="left", padx=(0, 12))

        ctk.CTkLabel(flt, text="To Date:", font=("Segoe UI", 12, "bold"), text_color=TEXT_SILVER).pack(side="left", padx=(0, 6))
        ctk.CTkEntry(flt, textvariable=self.end_date_var, width=115, height=30, fg_color=BG_CARD, border_color=NEON_CYAN, text_color=TEXT_WHITE).pack(side="left", padx=(0, 12))

        ctk.CTkLabel(flt, text="Outlet:", font=("Segoe UI", 12, "bold"), text_color=TEXT_SILVER).pack(side="left", padx=(0, 6))
        self.outlet_menu = ctk.CTkOptionMenu(
            flt,
            variable=self.outlet_var,
            values=[self.outlet_var.get(), "ALL OUTLETS"] if self.outlet_var.get() != "ALL OUTLETS" else ["ALL OUTLETS"],
            width=185,
            height=30,
            fg_color=BG_CARD,
            button_color="#123044",
            text_color=NEON_CYAN,
        )
        self.outlet_menu.pack(side="left", padx=(0, 14))

        ctk.CTkButton(
            flt,
            text="🔄 GENERATE FL-8 LEDGER",
            command=self.refresh_report,
            fg_color="#2a220c",
            hover_color="#403312",
            border_color=NEON_GOLD,
            border_width=1,
            text_color=NEON_GOLD,
            font=("Segoe UI", 12, "bold"),
            height=30,
            corner_radius=8,
        ).pack(side="left", padx=6)

        self.status_lbl = ctk.CTkLabel(flt, text="", font=("Segoe UI", 11, "bold"), text_color=NEON_GREEN)
        self.status_lbl.pack(side="right", padx=14)

        # Color Legend Bar
        leg = ctk.CTkFrame(self, fg_color="transparent")
        leg.pack(fill="x", padx=20, pady=(0, 4))
        legend_items = [
            ("■ Opening Stock", "#90e0ef"),
            ("■ Purchases / Beverage Store", "#06d6a0"),
            ("■ Issues / Transfers", "#ffb703"),
            ("■ Sales & Breakage", "#ff5d73"),
            ("■ Closing Stock", "#ffffff"),
        ]
        for label_txt, clr in legend_items:
            ctk.CTkLabel(leg, text=label_txt, font=("Segoe UI", 10, "bold"), text_color=clr).pack(side="left", padx=(0, 16))

        # Table Frame (Scrollable horizontally & vertically)
        tbl_card = ctk.CTkFrame(self, fg_color=BG_CARD, border_color=BORDER_DIM, border_width=1, corner_radius=12)
        tbl_card.pack(fill="both", expand=True, padx=16, pady=(0, 12))

        style = ttk.Style()
        style.theme_use("clam")
        style.configure(
            "FL8.Treeview",
            background="#071118",
            foreground=TEXT_WHITE,
            fieldbackground="#071118",
            rowheight=26,
            font=("Segoe UI", 9),
        )
        style.configure(
            "FL8.Treeview.Heading",
            background="#123044",
            foreground=NEON_GOLD,
            font=("Segoe UI", 9, "bold"),
        )
        style.map("FL8.Treeview", background=[("selected", "#1c4c6b")])

        cols = ["Date", "Particulars"] + EXCISE_CATEGORIES
        self.tree = ttk.Treeview(tbl_card, columns=cols, show="headings", style="FL8.Treeview")

        # 5 Eye-Catching Dark-Mode Row Color Tags
        self.tree.tag_configure("opening", background="#0d2230", foreground="#90e0ef")
        self.tree.tag_configure("receipts", background="#0b261d", foreground="#06d6a0")
        self.tree.tag_configure("issues", background="#261d09", foreground="#ffb703")
        self.tree.tag_configure("sales", background="#290f15", foreground="#ff5d73")
        self.tree.tag_configure("closing", background="#132a3d", foreground="#ffffff", font=("Segoe UI", 9, "bold"))
        self.tree.tag_configure("sep", background="#060d13", foreground="#060d13")

        vsb = ttk.Scrollbar(tbl_card, orient="vertical", command=self.tree.yview)
        hsb = ttk.Scrollbar(tbl_card, orient="horizontal", command=self.tree.xview)
        self.tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)

        self.tree.heading("Date", text="Date")
        self.tree.column("Date", width=95, anchor="center", stretch=False)
        self.tree.heading("Particulars", text="Particulars (Liters)")
        self.tree.column("Particulars", width=225, anchor="w", stretch=False)

        for c in EXCISE_CATEGORIES:
            self.tree.heading(c, text=c)
            self.tree.column(c, width=85, anchor="e", stretch=False)

        vsb.pack(side="right", fill="y")
        hsb.pack(side="bottom", fill="x")
        self.tree.pack(fill="both", expand=True, padx=6, pady=6)

    def upload_excise_master(self):
        path = filedialog.askopenfilename(
            title="Select Excise Master Product File (with Column E Size)",
            filetypes=[("Excel Files", "*.xlsx *.xls")],
        )
        if not path:
            return
        shutil.copy(path, EXCISE_MASTER_PATH)
        messagebox.showinfo("Uploaded", "Excise Master Mapping File saved!\nAll categories & Column E bottle sizes will be auto-applied.")
        self.refresh_report()

    def refresh_report(self):
        try:
            start_dt = datetime.datetime.strptime(self.start_date_var.get().strip(), "%Y-%m-%d").date()
            end_dt = datetime.datetime.strptime(self.end_date_var.get().strip(), "%Y-%m-%d").date()
        except ValueError:
            messagebox.showerror("Invalid Date", "Please use YYYY-MM-DD format.")
            return

        if end_dt < start_dt:
            messagebox.showerror("Invalid Range", "End Date must be on or after Start Date.")
            return

        master_map = _load_excise_master_map()
        master_status = f"Master Linked: {len(master_map)} keys" if master_map else "⚠ Upload Excise Master File for exact mapping"
        self.status_lbl.configure(text=master_status, text_color=NEON_GREEN if master_map else NEON_GOLD)

        df = _load_movements_data()
        for item in self.tree.get_children():
            self.tree.delete(item)
        self.daily_rows = []

        if df.empty:
            self.tree.insert("", "end", values=["—", "No movement data found"] + ["0.00"] * len(EXCISE_CATEGORIES))
            return

        date_col = _find_col(df, ["date", "txn_date", "entry_date", "timestamp"])
        outlet_col = _find_col(df, ["outlet", "outlet_name", "bar"])
        code_col = _find_col(df, ["item_code", "product_code", "code", "sku"])
        name_col = _find_col(df, ["item_name", "product_name", "description", "name"])
        cat_col = _find_col(df, ["excise_type", "category", "type", "item_type"])
        size_col = _find_col(df, ["size", "volume", "bottle_size", "ml", "liter", "liters"])

        open_col = _find_col(df, ["opening_stock", "opening", "open_stock", "open_qty", "opening_qty"])
        store_col = _find_col(df, ["store_issues", "store_issue", "beverage_store", "from_beverage", "from_store", "store_receipt", "grn", "purchase", "received"])
        tr_in_col = _find_col(df, ["transfer_in", "in_qty", "receipt_qty"])
        issue_col = _find_col(df, ["transfer_out", "issued", "issue", "transfer", "out_qty"])
        btl_sales_col = _find_col(df, ["btl_sales", "sales", "sale_qty", "qty_sold", "total_sales", "pos_sales"])
        shot_sales_col = _find_col(df, ["shot_sales"])
        cocktail_sales_col = _find_col(df, ["cocktail_sales"])
        brk_col = _find_col(df, ["write_off", "breakage", "spoilage", "wastage", "damage"])

        outlets = ["ALL OUTLETS"]
        if outlet_col:
            outlets.extend(sorted({str(x).strip() for x in df[outlet_col].dropna().unique() if str(x).strip()}))
        if self.outlet_var.get() not in outlets and self.outlet_var.get() != "ALL OUTLETS":
            outlets.append(self.outlet_var.get())
        self.outlet_menu.configure(values=outlets)

        sel_outlet = self.outlet_var.get()

        work = df.copy()
        if outlet_col and sel_outlet != "ALL OUTLETS":
            work = work[work[outlet_col].astype(str).str.strip().str.lower() == sel_outlet.strip().lower()]

        if date_col:
            work["_dt"] = pd.to_datetime(work[date_col], errors="coerce").dt.date
            work = work.dropna(subset=["_dt"])
        else:
            work["_dt"] = start_dt

        # Map each row to Excise Category & Bottle Volume (Liters)
        def _resolve_row(r):
            c_key = str(r[code_col]).strip().upper() if code_col and pd.notna(r[code_col]) else ""
            n_key = str(r[name_col]).strip().upper() if name_col and pd.notna(r[name_col]) else ""
            if c_key in master_map:
                cat, ltr = master_map[c_key]
            elif n_key in master_map:
                cat, ltr = master_map[n_key]
            else:
                cat = normalize_excise_cat(r[cat_col]) if cat_col else "OTHER"
                ltr = parse_liters(r[size_col]) if size_col else 0.0
            if ltr <= 0 and name_col:
                ltr = parse_liters(r[name_col])
            return pd.Series([cat, ltr if ltr > 0 else 1.0])

        if not work.empty:
            work[["_excise_cat", "_unit_l"]] = work.apply(_resolve_row, axis=1)

        def _num(series_col):
            if series_col and series_col in work.columns:
                return pd.to_numeric(work[series_col], errors="coerce").fillna(0.0)
            return pd.Series(0.0, index=work.index)

        work["_open_l"] = _num(open_col) * work["_unit_l"] if not work.empty else 0.0
        work["_recv_l"] = (_num(store_col) + _num(tr_in_col)) * work["_unit_l"] if not work.empty else 0.0
        work["_issue_l"] = _num(issue_col) * work["_unit_l"] if not work.empty else 0.0
        work["_sales_l"] = (_num(btl_sales_col) + _num(shot_sales_col) + _num(cocktail_sales_col) + _num(brk_col)) * work["_unit_l"] if not work.empty else 0.0

        # Calculate Carry-Forward Opening Balance for start_dt from ALL prior dates
        running_open = {c: 0.0 for c in EXCISE_CATEGORIES}
        if not work.empty:
            prior_df = work[work["_dt"] < start_dt]
            if not prior_df.empty:
                for c in EXCISE_CATEGORIES:
                    sub = prior_df[prior_df["_excise_cat"] == c]
                    if not sub.empty:
                        p_open = float(sub["_open_l"].sum())
                        p_recv = float(sub["_recv_l"].sum())
                        p_issue = float(sub["_issue_l"].sum())
                        p_sales = float(sub["_sales_l"].sum())
                        running_open[c] = round(p_open + p_recv - abs(p_issue) - abs(p_sales), 3)

        # Daily Running Ledger from start_dt to end_dt
        cur_dt = start_dt
        while cur_dt <= end_dt:
            day_df = work[work["_dt"] == cur_dt] if not work.empty else pd.DataFrame()
            recv_map = {c: 0.0 for c in EXCISE_CATEGORIES}
            issue_map = {c: 0.0 for c in EXCISE_CATEGORIES}
            sales_map = {c: 0.0 for c in EXCISE_CATEGORIES}

            if not day_df.empty:
                for c in EXCISE_CATEGORIES:
                    sub = day_df[day_df["_excise_cat"] == c]
                    if not sub.empty:
                        # Use explicit opening on start_dt only if prior history was 0
                        if cur_dt == start_dt and running_open[c] == 0.0 and sub["_open_l"].sum() != 0:
                            running_open[c] = float(sub["_open_l"].sum())
                        recv_map[c] = float(sub["_recv_l"].sum())
                        issue_map[c] = float(sub["_issue_l"].sum())
                        sales_map[c] = float(sub["_sales_l"].sum())

            close_map = {
                c: round(running_open[c] + recv_map[c] - abs(issue_map[c]) - abs(sales_map[c]), 3)
                for c in EXCISE_CATEGORIES
            }

            dt_str = cur_dt.strftime("%Y-%m-%d")
            day_block = [
                (dt_str, "Opening Stock (L)", running_open, "opening"),
                ("", "Purchases / Beverage Store (L)", recv_map, "receipts"),
                ("", "Issues / Transfers (L)", issue_map, "issues"),
                ("", "Sales & Breakage (L)", sales_map, "sales"),
                ("", "Closing Stock On Hand (L)", close_map, "closing"),
            ]
            for d_lbl, part, val_map, tag in day_block:
                row_vals = [d_lbl, part] + [f"{val_map[c]:.2f}" for c in EXCISE_CATEGORIES]
                self.tree.insert("", "end", values=row_vals, tags=(tag,))
                self.daily_rows.append(row_vals)

            # Subtle blank separator between days
            self.tree.insert("", "end", values=[""] * (2 + len(EXCISE_CATEGORIES)), tags=("sep",))

            running_open = close_map.copy()
            cur_dt += datetime.timedelta(days=1)

    def export_fl8_excel(self):
        if not self.daily_rows:
            messagebox.showwarning("No Data", "No FL-8 ledger rows to export.")
            return

        default_name = f"FL8_Excise_Summary_{self.outlet_var.get().replace(' ', '_')}_{self.start_date_var.get()}_to_{self.end_date_var.get()}.xlsx"
        save_path = filedialog.asksaveasfilename(
            title="Save Official FL-8 Excise Summary Report",
            initialdir=REPORTS_DIR,
            initialfile=default_name,
            defaultextension=".xlsx",
            filetypes=[("Excel Workbook", "*.xlsx")],
        )
        if not save_path:
            return

        wb = Workbook()
        ws = wb.active
        ws.title = self.outlet_var.get()[:28]

        thin = Border(
            left=Side(style="thin", color="888888"),
            right=Side(style="thin", color="888888"),
            top=Side(style="thin", color="888888"),
            bottom=Side(style="thin", color="888888"),
        )

        # Official Header Metadata matching S1.xlsx
        ws.merge_cells("A1:Q1")
        ws["A1"] = "Monthly Excise Summary Report (FL-8 Stock Book)"
        ws["A1"].font = Font(size=14, bold=True)
        ws["A1"].alignment = Alignment(horizontal="center")

        ws["A3"] = "Name Of Licence Place:"
        ws["B3"] = "Shangri-la Invesments Lanka (Pvt) Ltd"
        ws["F3"] = "Outlet:"
        ws["G3"] = self.outlet_var.get()
        ws["K3"] = "License No:"
        ws["L3"] = "09/112/B63/3503"

        ws["A4"] = "Address Of Licence Place:"
        ws["B4"] = "Shangri-la Hambantota Resort & Spa"
        ws["F4"] = "Period:"
        ws["G4"] = f"{self.start_date_var.get()} to {self.end_date_var.get()}"
        ws["K4"] = "District:"
        ws["L4"] = "Hambantota"

        # Group Header Row
        ws["A6"] = "Date"
        ws["B6"] = "Particulars"
        ws["C6"] = "Malt Liquors"
        ws.merge_cells("D6:E6")
        ws["D6"] = "Wine"
        ws.merge_cells("F6:Q6")
        ws["F6"] = "Spirits"

        for col_idx in range(1, 18):
            cell = ws.cell(row=6, column=col_idx)
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = PatternFill("solid", fgColor="123044")
            cell.alignment = Alignment(horizontal="center")
            cell.border = thin

        # Sub-Header Row (15 exact categories)
        sub_headers = ["", ""] + EXCISE_CATEGORIES
        for col_idx, h in enumerate(sub_headers, start=1):
            cell = ws.cell(row=7, column=col_idx, value=h)
            cell.font = Font(bold=True)
            cell.fill = PatternFill("solid", fgColor="D9E1F2")
            cell.alignment = Alignment(horizontal="center")
            cell.border = thin

        # Soft print-friendly matching fills for Excel
        excel_fills = {
            "Opening Stock": PatternFill("solid", fgColor="EBF5FB"),
            "Purchases / Beverage Store": PatternFill("solid", fgColor="E8F8F5"),
            "Issues / Transfers": PatternFill("solid", fgColor="FEF9E7"),
            "Sales & Breakage": PatternFill("solid", fgColor="FDEDEC"),
            "Closing Stock": PatternFill("solid", fgColor="EAEDED"),
        }

        for r_idx, r_vals in enumerate(self.daily_rows, start=8):
            part_txt = str(r_vals[1])
            is_closing = "Closing Stock" in part_txt
            row_fill = None
            for k, f in excel_fills.items():
                if k in part_txt:
                    row_fill = f
                    break
            for c_idx, val in enumerate(r_vals, start=1):
                cell = ws.cell(row=r_idx, column=c_idx, value=float(val) if c_idx >= 3 else val)
                cell.border = thin
                if row_fill:
                    cell.fill = row_fill
                if is_closing:
                    cell.font = Font(bold=True)
                if c_idx >= 3:
                    cell.number_format = "0.00"
                    cell.alignment = Alignment(horizontal="right")

        ws.column_dimensions["A"].width = 13
        ws.column_dimensions["B"].width = 30
        for col_idx in range(3, 18):
            ws.column_dimensions[chr(64 + col_idx)].width = 12

        wb.save(save_path)
        messagebox.showinfo("Exported", f"Official FL-8 Excel Report saved!\n\n{save_path}")