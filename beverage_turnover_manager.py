import os
import re
import datetime
import pandas as pd
import customtkinter as ctk
from tkinter import ttk, filedialog, messagebox

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.chart import BarChart, Reference
from openpyxl.chart.label import DataLabelList
from openpyxl.chart.shapes import GraphicalProperties
from openpyxl.chart.text import RichText
from openpyxl.drawing.text import Paragraph, ParagraphProperties, CharacterProperties
from openpyxl.drawing.fill import ColorChoice
from openpyxl.drawing.line import LineProperties
from openpyxl.drawing.spreadsheet_drawing import TwoCellAnchor, AnchorMarker
from openpyxl.utils import get_column_letter

# Optional Matplotlib for Executive Charts in App UI
try:
    from matplotlib.figure import Figure
    from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg
    HAS_MPL = True
except Exception:
    HAS_MPL = False

# Paths
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
REPORTS_DIR = os.path.join(BASE_DIR, "Turnover_Reports")
os.makedirs(REPORTS_DIR, exist_ok=True)

MONTH_NAMES = ["JAN", "FEB", "MAR", "APR", "MAY", "JUN", "JUL", "AUG", "SEP", "OCT", "NOV", "DEC"]

# Default Target Par Residence Days by Category (Customizable)
CATEGORY_PAR_DAYS = {
    "BEER": 15,
    "BBEER": 15,
    "BJUICE": 12,
    "BNONALCO": 15,
    "BSDRINK": 15,
    "BWATER": 15,
    "CIGARETTE": 20,
    "CIGAR": 30,
    "SPIRITS": 45,
    "BSPIRIT": 45,
    "WINE": 45,
    "BJAPWINE": 45,
    "WWINECOK": 45,
    "WWINEDES": 45,
    "WWINERED": 45,
    "WWINERSE": 45,
    "WWINESPK": 45,
    "WWINEWHT": 45,
    "BMISC": 30,
    "MISC": 30,
}

# Dark Neon Executive Theme (UI)
BG_DARK = "#060d13"
BG_CARD = "#0c1a24"
BG_PANEL = "#071118"
NEON_CYAN = "#00f0ff"
NEON_GREEN = "#06d6a0"
NEON_GOLD = "#ffb703"
NEON_RED = "#ff5d73"
TEXT_WHITE = "#ffffff"
TEXT_SILVER = "#cbd5e1"
BORDER_DIM = "#1e3a4c"


def _norm(s: str) -> str:
    return re.sub(r"[\s_\-/]+", "", str(s).strip().lower())


def _find_col(df: pd.DataFrame, candidates: list):
    norm_map = {_norm(c): c for c in df.columns}
    for cand in candidates:
        nc = _norm(cand)
        if nc in norm_map:
            return norm_map[nc]
    for col in df.columns:
        ncl = _norm(col)
        for cand in candidates:
            if _norm(cand) in ncl:
                return col
    return None


def _load_master_product_map() -> dict:
    """
    Loads Item_Code, Item_Name, Category, and Unit_Cost_LKR directly from
    the 'Beverage_Master' sheet of Master_Data.xlsx (with fallback to other sheets).
    """
    mapping = {}
    fpath = os.path.join(BASE_DIR, "Master_Data.xlsx")
    if not os.path.exists(fpath):
        return mapping

    try:
        xls = pd.ExcelFile(fpath)
        sheet_name = "Beverage_Master" if "Beverage_Master" in xls.sheet_names else xls.sheet_names[0]
        df = pd.read_excel(fpath, sheet_name=sheet_name)
    except Exception:
        return mapping

    if df is None or df.empty:
        return mapping

    for _, row in df.iterrows():
        code_val = row.get("Item_Code")
        if pd.isna(code_val):
            continue
        code_key = str(code_val).strip().upper()
        if not code_key or code_key == "NAN":
            continue

        raw_cat = str(row.get("Category", "")).strip().upper()
        if not raw_cat or raw_cat == "NAN":
            raw_cat = "MISC"

        raw_name = str(row.get("Item_Name", "")).strip()
        if raw_name.upper() == "NAN":
            raw_name = ""

        try:
            cost = float(row.get("Unit_Cost_LKR", 0.0)) if pd.notna(row.get("Unit_Cost_LKR")) else 0.0
        except Exception:
            cost = 0.0

        mapping[code_key] = {
            "cost": cost,
            "category": raw_cat,
            "name": raw_name,
        }

    return mapping


def _load_transaction_data():
    """
    Loads Outlet_Movements and Transaction_Logs from Transaction_Data.xlsx.
    """
    fpath = os.path.join(BASE_DIR, "Transaction_Data.xlsx")
    om_df = pd.DataFrame()
    tl_df = pd.DataFrame()
    if os.path.exists(fpath):
        try:
            xls = pd.ExcelFile(fpath)
            if "Outlet_Movements" in xls.sheet_names:
                om_df = pd.read_excel(fpath, sheet_name="Outlet_Movements")
            if "Transaction_Logs" in xls.sheet_names:
                tl_df = pd.read_excel(fpath, sheet_name="Transaction_Logs")
        except Exception:
            pass
    return om_df, tl_df


def _rich_text(color_hex: str, size_pt: int = 8, bold: bool = False) -> RichText:
    cp = CharacterProperties(sz=size_pt * 100, b=bold, solidFill=ColorChoice(srgbClr=color_hex))
    return RichText(p=[Paragraph(pPr=ParagraphProperties(defRPr=cp), endParaRPr=cp)])


def _add_dark_residence_chart(ws, title, cat_col, val_col, first_r, last_r, start_r, end_r, start_c, end_c):
    if last_r < first_r:
        return
    chart = BarChart()
    chart.type = "col"
    chart.grouping = "clustered"
    chart.title = title
    chart.y_axis.title = None
    chart.x_axis.title = None
    chart.legend = None
    chart.gapWidth = 70

    cats = Reference(ws, min_col=cat_col, max_col=cat_col, min_row=first_r, max_row=last_r)
    data = Reference(ws, min_col=val_col, max_col=val_col, min_row=first_r, max_row=last_r)
    chart.add_data(data, titles_from_data=False)
    chart.set_categories(cats)

    dark_bg = "1F2933"
    chart.graphical_properties = GraphicalProperties(solidFill=dark_bg, ln=LineProperties(solidFill="334E68"))
    chart.plot_area.graphicalProperties = GraphicalProperties(solidFill=dark_bg, ln=LineProperties(solidFill=dark_bg))

    if chart.series:
        s = chart.series[0]
        s.graphicalProperties.solidFill = "ED7D31"
        s.graphicalProperties.line.solidFill = "C55A11"
        s.dLbls = DataLabelList()
        s.dLbls.showVal = True
        s.dLbls.showCatName = False
        s.dLbls.showSerName = False
        s.dLbls.showLegendKey = False
        s.dLbls.numFmt = '0.0"d"'
        s.dLbls.dLblPos = "outEnd"
        try:
            s.dLbls.txPr = _rich_text("FFFFFF", size_pt=8, bold=True)
        except Exception:
            pass

    try:
        chart.x_axis.txPr = _rich_text("FFFFFF", size_pt=8, bold=True)
        chart.y_axis.txPr = _rich_text("CBD5E1", size_pt=8, bold=False)
        chart.y_axis.majorGridlines.spPr = GraphicalProperties(ln=LineProperties(solidFill="334E68"))
        chart.y_axis.delete = False
        chart.x_axis.delete = False
        if chart.title is not None:
            chart.title.tx.rich.p[0].pPr = ParagraphProperties(
                defRPr=CharacterProperties(sz=1200, b=True, solidFill=ColorChoice(srgbClr="FFFFFF"))
            )
    except Exception:
        pass

    chart.anchor = TwoCellAnchor(
        editAs="twoCell",
        _from=AnchorMarker(col=start_c, colOff=0, row=start_r - 1, rowOff=0),
        to=AnchorMarker(col=end_c, colOff=0, row=end_r, rowOff=0),
    )
    ws.add_chart(chart)


class BeverageTurnoverManagerView(ctk.CTkFrame):
    def __init__(self, master, user_info=None, **kwargs):
        super().__init__(master, fg_color=BG_DARK, **kwargs)
        self.pack(fill="both", expand=True)

        self.user_info = user_info
        today = datetime.date.today()
        self.year_var = ctk.StringVar(value=str(today.year))
        self.month_var = ctk.StringVar(value=MONTH_NAMES[today.month - 1])
        self.outlet_var = ctk.StringVar(value="ALL OUTLETS")
        self.days_var = ctk.StringVar(value="30")

        self.cat_df = pd.DataFrame()
        self.out_df = pd.DataFrame()
        self.item_df = pd.DataFrame()

        self._build_ui()
        self.refresh_dashboard()

    def _build_ui(self):
        # Header Bar
        hdr = ctk.CTkFrame(self, fg_color=BG_CARD, border_color=NEON_CYAN, border_width=1, corner_radius=12)
        hdr.pack(fill="x", padx=16, pady=(10, 6))

        ctk.CTkLabel(
            hdr,
            text="08. BEVERAGE TURNOVER & STOCK RESIDENCE PERIOD (BY VALUE)",
            font=("Segoe UI", 16, "bold"),
            text_color=NEON_CYAN,
        ).pack(side="left", padx=16, pady=10)

        ctk.CTkButton(
            hdr,
            text="📤 EXPORT MANAGEMENT EXCEL",
            command=self.export_turnover_excel,
            fg_color="#133829",
            hover_color="#1e5941",
            border_color=NEON_GREEN,
            border_width=2,
            text_color=NEON_GREEN,
            font=("Segoe UI", 11, "bold"),
            height=34,
            corner_radius=8,
        ).pack(side="right", padx=(6, 14), pady=8)

        # Filter Bar
        flt = ctk.CTkFrame(self, fg_color=BG_PANEL, border_color=BORDER_DIM, border_width=1, corner_radius=10)
        flt.pack(fill="x", padx=16, pady=(0, 8))

        ctk.CTkLabel(flt, text="Year:", font=("Segoe UI", 12, "bold"), text_color=TEXT_SILVER).pack(side="left", padx=(14, 6), pady=8)
        ctk.CTkEntry(flt, textvariable=self.year_var, width=75, height=30, fg_color=BG_CARD, border_color=NEON_CYAN, text_color=TEXT_WHITE).pack(side="left", padx=(0, 12))

        ctk.CTkLabel(flt, text="Month:", font=("Segoe UI", 12, "bold"), text_color=TEXT_SILVER).pack(side="left", padx=(0, 6))
        ctk.CTkOptionMenu(
            flt, variable=self.month_var, values=MONTH_NAMES, width=90, height=30,
            fg_color=BG_CARD, button_color="#123044", text_color=NEON_CYAN,
        ).pack(side="left", padx=(0, 12))

        ctk.CTkLabel(flt, text="Days:", font=("Segoe UI", 12, "bold"), text_color=TEXT_SILVER).pack(side="left", padx=(0, 6))
        ctk.CTkEntry(flt, textvariable=self.days_var, width=55, height=30, fg_color=BG_CARD, border_color=NEON_CYAN, text_color=TEXT_WHITE).pack(side="left", padx=(0, 12))

        ctk.CTkLabel(flt, text="Outlet:", font=("Segoe UI", 12, "bold"), text_color=TEXT_SILVER).pack(side="left", padx=(0, 6))
        self.outlet_menu = ctk.CTkOptionMenu(
            flt, variable=self.outlet_var, values=["ALL OUTLETS"], width=180, height=30,
            fg_color=BG_CARD, button_color="#123044", text_color=NEON_GOLD,
        )
        self.outlet_menu.pack(side="left", padx=(0, 12))

        ctk.CTkButton(
            flt,
            text="🔄 CALCULATE TURNOVER",
            command=self.refresh_dashboard,
            fg_color="#0e2a3b",
            hover_color="#16425c",
            border_color=NEON_CYAN,
            border_width=1,
            text_color=NEON_CYAN,
            font=("Segoe UI", 12, "bold"),
            height=30,
            corner_radius=8,
        ).pack(side="left", padx=6)

        self.status_lbl = ctk.CTkLabel(flt, text="", font=("Segoe UI", 11, "bold"), text_color=NEON_GREEN)
        self.status_lbl.pack(side="right", padx=14)

        # KPI Cards Row
        kpi_row = ctk.CTkFrame(self, fg_color="transparent")
        kpi_row.pack(fill="x", padx=16, pady=(0, 8))
        for i in range(4):
            kpi_row.columnconfigure(i, weight=1)

        self.kpi_cogs = self._make_kpi(kpi_row, 0, "TOTAL COGS (SALES COST)", "LKR 0.00", NEON_CYAN)
        self.kpi_closing = self._make_kpi(kpi_row, 1, "CLOSING STOCK VALUE", "LKR 0.00", NEON_GOLD)
        self.kpi_turnover = self._make_kpi(kpi_row, 2, "TURNOVER RATIO (MONTH)", "0.00x", NEON_GREEN)
        self.kpi_residence = self._make_kpi(kpi_row, 3, "AVG RESIDENCE PERIOD", "0.0 Days", TEXT_SILVER)

        # Main Split: Left Table | Right Chart
        main_split = ctk.CTkFrame(self, fg_color="transparent")
        main_split.pack(fill="both", expand=True, padx=16, pady=(0, 12))
        main_split.columnconfigure(0, weight=6)
        main_split.columnconfigure(1, weight=4)
        main_split.rowconfigure(0, weight=1)

        tbl_card = ctk.CTkFrame(main_split, fg_color=BG_CARD, border_color=BORDER_DIM, border_width=1, corner_radius=12)
        tbl_card.grid(row=0, column=0, sticky="nsew", padx=(0, 8))

        ctk.CTkLabel(
            tbl_card,
            text="CATEGORY TURNOVER & RESIDENCE PERIOD (BTL + SHOT + COCKTAIL COGS)",
            font=("Segoe UI", 12, "bold"),
            text_color=NEON_GOLD,
        ).pack(anchor="w", padx=12, pady=(10, 4))

        style = ttk.Style()
        style.theme_use("clam")
        style.configure("TRN.Treeview", background="#071118", foreground=TEXT_WHITE, fieldbackground="#071118", rowheight=26, font=("Segoe UI", 9))
        style.configure("TRN.Treeview.Heading", background="#123044", foreground=NEON_CYAN, font=("Segoe UI", 9, "bold"))

        cols = ("Category", "Issues", "COGS", "Closing", "Turnover", "Residence", "Par", "Status")
        self.tree = ttk.Treeview(tbl_card, columns=cols, show="headings", style="TRN.Treeview")
        self.tree.tag_configure("slow", background="#290f15", foreground=NEON_RED)
        self.tree.tag_configure("fast", background="#08241b", foreground=NEON_GREEN)
        self.tree.tag_configure("ok", background="#261d09", foreground=NEON_GOLD)
        self.tree.tag_configure("total", background="#132a3d", foreground=NEON_CYAN, font=("Segoe UI", 9, "bold"))

        headers = {
            "Category": ("Category", 95, "w"),
            "Issues": ("Issues (LKR)", 105, "e"),
            "COGS": ("COGS (LKR)", 105, "e"),
            "Closing": ("Closing (LKR)", 105, "e"),
            "Turnover": ("Turn", 65, "center"),
            "Residence": ("Days", 65, "center"),
            "Par": ("Par", 50, "center"),
            "Status": ("Status", 125, "center"),
        }
        for c, (txt, w, anc) in headers.items():
            self.tree.heading(c, text=txt)
            self.tree.column(c, width=w, anchor=anc)

        vsb = ttk.Scrollbar(tbl_card, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=vsb.set)
        vsb.pack(side="right", fill="y", pady=6)
        self.tree.pack(fill="both", expand=True, padx=8, pady=(0, 10))

        self.chart_card = ctk.CTkFrame(main_split, fg_color=BG_CARD, border_color=BORDER_DIM, border_width=1, corner_radius=12)
        self.chart_card.grid(row=0, column=1, sticky="nsew", padx=(8, 0))
        self.chart_canvas = None

    def _make_kpi(self, parent, col, title, val, color):
        card = ctk.CTkFrame(parent, fg_color=BG_CARD, border_color=color, border_width=1, corner_radius=10)
        card.grid(row=0, column=col, sticky="ew", padx=5)
        ctk.CTkLabel(card, text=title, font=("Segoe UI", 10, "bold"), text_color=TEXT_SILVER).pack(pady=(8, 2))
        lbl = ctk.CTkLabel(card, text=val, font=("Segoe UI", 18, "bold"), text_color=color)
        lbl.pack(pady=(0, 8))
        return lbl

    def refresh_dashboard(self):
        try:
            year = int(self.year_var.get().strip())
        except ValueError:
            messagebox.showerror("Invalid Year", "Please enter a valid year (e.g. 2026).")
            return
        try:
            period_days = max(1, int(self.days_var.get().strip()))
        except ValueError:
            period_days = 30
            self.days_var.set("30")

        month_str = self.month_var.get()
        month_idx = MONTH_NAMES.index(month_str) + 1
        selected_outlet = self.outlet_var.get()

        master_map = _load_master_product_map()
        om_df, tl_df = _load_transaction_data()

        if om_df.empty:
            self.status_lbl.configure(text="⚠ Transaction_Data.xlsx not found / empty", text_color=NEON_RED)
            return

        # Populate Outlet filter dynamically
        all_outlets = sorted(om_df["Outlet"].dropna().astype(str).str.strip().unique().tolist())
        self.outlet_menu.configure(values=["ALL OUTLETS"] + all_outlets)

        # Fallback cost & name lookup from Transaction_Logs
        tl_cost_map = {}
        if not tl_df.empty and "Item_Code" in tl_df.columns and "Unit_Cost_LKR" in tl_df.columns:
            tl_valid = tl_df[pd.to_numeric(tl_df["Unit_Cost_LKR"], errors="coerce").fillna(0) > 0].copy()
            if "Date" in tl_valid.columns:
                tl_valid["_dt"] = pd.to_datetime(tl_valid["Date"], errors="coerce")
                tl_valid = tl_valid.sort_values("_dt")
            tl_valid = tl_valid.drop_duplicates(subset=["Item_Code"], keep="last")
            for _, r in tl_valid.iterrows():
                tl_cost_map[str(r["Item_Code"]).strip().upper()] = {
                    "cost": float(r["Unit_Cost_LKR"]),
                    "name": str(r.get("Item_Name", "")).strip(),
                }

        work = om_df.copy()
        work["_dt"] = pd.to_datetime(work["Date"], errors="coerce")
        work = work[(work["_dt"].dt.year == year) & (work["_dt"].dt.month == month_idx)]
        if selected_outlet != "ALL OUTLETS":
            work = work[work["Outlet"].astype(str).str.strip() == selected_outlet]

        # Numeric cleanup
        for c in ("Store_Issues", "Transfer_In", "Transfer_Out", "BTL_Sales", "Shot_Sales", "Cocktail_Sales", "Physical_Closing"):
            if c in work.columns:
                work[c] = pd.to_numeric(work[c], errors="coerce").fillna(0.0)
            else:
                work[c] = 0.0

        # Enrich with Unit_Cost, Category, Item_Name
        def _get_info(code):
            k = str(code).strip().upper()
            m = master_map.get(k, {})
            t = tl_cost_map.get(k, {})
            cost = float(m.get("cost") or t.get("cost") or 0.0)
            cat = str(m.get("category") or "MISC").upper()
            name = str(m.get("name") or t.get("name") or k)
            return cost, cat, name

        # Compute per-(Outlet, Item_Code)
        rows = []
        if not work.empty:
            work = work.sort_values("_dt")
            for (out, code), gdf in work.groupby(["Outlet", "Item_Code"]):
                cost, cat, name = _get_info(code)
                issues_qty = float(gdf["Store_Issues"].sum())
                btl_qty = float(gdf["BTL_Sales"].sum())
                shot_qty = float(gdf["Shot_Sales"].sum())
                ckt_qty = float(gdf["Cocktail_Sales"].sum())
                # Latest physical closing for the month
                closing_qty = float(gdf["Physical_Closing"].iloc[-1])

                issues_val = issues_qty * cost
                btl_val = btl_qty * cost
                shot_val = shot_qty * cost
                ckt_val = ckt_qty * cost
                cogs_val = btl_val + shot_val + ckt_val
                closing_val = closing_qty * cost

                if issues_val == 0 and cogs_val == 0 and closing_val == 0:
                    continue

                rows.append({
                    "Outlet": str(out).strip(),
                    "Item_Code": str(code).strip(),
                    "Item_Name": name,
                    "Category": cat,
                    "Unit_Cost_LKR": round(cost, 2),
                    "Issues_Val": round(issues_val, 2),
                    "BTL_Val": round(btl_val, 2),
                    "Shot_Val": round(shot_val, 2),
                    "Cocktail_Val": round(ckt_val, 2),
                    "COGS_Val": round(cogs_val, 2),
                    "Closing_Val": round(closing_val, 2),
                })

        self.item_df = pd.DataFrame(rows)

        # Clear Treeview
        for item in self.tree.get_children():
            self.tree.delete(item)

        if self.item_df.empty:
            self.cat_df = pd.DataFrame()
            self.out_df = pd.DataFrame()
            self.kpi_cogs.configure(text="LKR 0.00")
            self.kpi_closing.configure(text="LKR 0.00")
            self.kpi_turnover.configure(text="0.00x")
            self.kpi_residence.configure(text="0.0 Days")
            self.status_lbl.configure(text=f"No activity for {month_str} {year}", text_color=NEON_GOLD)
            return

        # Aggregate by Category
        self.cat_df = (
            self.item_df.groupby("Category", as_index=False)[
                ["Issues_Val", "BTL_Val", "Shot_Val", "Cocktail_Val", "COGS_Val", "Closing_Val"]
            ].sum()
        )
        self.cat_df["Turnover"] = self.cat_df.apply(
            lambda r: (r["COGS_Val"] / r["Closing_Val"]) if r["Closing_Val"] > 0 else 0.0, axis=1
        )
        self.cat_df["Residence_Days"] = self.cat_df.apply(
            lambda r: (r["Closing_Val"] / r["COGS_Val"] * period_days) if r["COGS_Val"] > 0 else 0.0, axis=1
        )
        self.cat_df["Par_Days"] = self.cat_df["Category"].map(lambda c: CATEGORY_PAR_DAYS.get(c, 30))

        # Aggregate by Outlet
        self.out_df = (
            self.item_df.groupby("Outlet", as_index=False)[
                ["Issues_Val", "BTL_Val", "Shot_Val", "Cocktail_Val", "COGS_Val", "Closing_Val"]
            ].sum()
        )
        self.out_df["Turnover"] = self.out_df.apply(
            lambda r: (r["COGS_Val"] / r["Closing_Val"]) if r["Closing_Val"] > 0 else 0.0, axis=1
        )
        self.out_df["Residence_Days"] = self.out_df.apply(
            lambda r: (r["Closing_Val"] / r["COGS_Val"] * period_days) if r["COGS_Val"] > 0 else 0.0, axis=1
        )

        # Populate Table
        for _, r in self.cat_df.sort_values("Residence_Days", ascending=False).iterrows():
            cogs_v = r["COGS_Val"]
            cls_v = r["Closing_Val"]
            res_d = r["Residence_Days"]
            par_d = r["Par_Days"]

            if cogs_v == 0 and cls_v > 0:
                status, tag = "⚠ DEAD STOCK", "slow"
            elif res_d > par_d:
                status, tag = "▲ OVERSTOCK / SLOW", "slow"
            elif cogs_v > 0 and res_d < (par_d * 0.5):
                status, tag = "⚡ FAST MOVING", "fast"
            else:
                status, tag = "● OPTIMAL", "ok"

            self.tree.insert(
                "", "end",
                values=(
                    r["Category"],
                    f"{r['Issues_Val']:,.2f}",
                    f"{cogs_v:,.2f}",
                    f"{cls_v:,.2f}",
                    f"{r['Turnover']:.2f}x",
                    f"{res_d:.1f}",
                    f"{int(par_d)}",
                    status,
                ),
                tags=(tag,),
            )

        tot_iss = float(self.cat_df["Issues_Val"].sum())
        tot_cogs = float(self.cat_df["COGS_Val"].sum())
        tot_cls = float(self.cat_df["Closing_Val"].sum())
        tot_trn = (tot_cogs / tot_cls) if tot_cls > 0 else 0.0
        tot_res = (tot_cls / tot_cogs * period_days) if tot_cogs > 0 else 0.0

        self.tree.insert(
            "", "end",
            values=("TOTAL", f"{tot_iss:,.2f}", f"{tot_cogs:,.2f}", f"{tot_cls:,.2f}", f"{tot_trn:.2f}x", f"{tot_res:.1f}", "-", "CONSOLIDATED"),
            tags=("total",),
        )

        self.kpi_cogs.configure(text=f"LKR {tot_cogs:,.2f}")
        self.kpi_closing.configure(text=f"LKR {tot_cls:,.2f}")
        self.kpi_turnover.configure(text=f"{tot_trn:.2f}x")
        self.kpi_residence.configure(
            text=f"{tot_res:.1f} Days",
            text_color=NEON_RED if tot_res > 45 else (NEON_GREEN if tot_res > 0 else TEXT_SILVER),
        )

        m_msg = f"Master Costs Linked: {len(master_map)}" if master_map else "Using Transaction_Logs Costs"
        self.status_lbl.configure(text=m_msg, text_color=NEON_GREEN if master_map else NEON_GOLD)

        self._render_chart()

    def _render_chart(self):
        if not HAS_MPL or self.cat_df.empty:
            return
        if self.chart_canvas is not None:
            self.chart_canvas.get_tk_widget().destroy()

        fig = Figure(figsize=(4.8, 4.4), dpi=100, facecolor=BG_CARD)
        ax = fig.add_subplot(111)
        ax.set_facecolor(BG_PANEL)

        plot_df = self.cat_df.sort_values("Residence_Days", ascending=True)
        colors = [
            NEON_RED if (r["COGS_Val"] == 0 and r["Closing_Val"] > 0) or r["Residence_Days"] > r["Par_Days"]
            else (NEON_GREEN if r["Residence_Days"] < r["Par_Days"] * 0.5 else NEON_GOLD)
            for _, r in plot_df.iterrows()
        ]
        ax.barh(plot_df["Category"], plot_df["Residence_Days"], color=colors, edgecolor="#0f172a", height=0.6)
        ax.set_title("Stock Residence Period (Days on Hand)", color=TEXT_WHITE, fontsize=10, fontweight="bold")
        ax.set_xlabel("Days", color=TEXT_SILVER, fontsize=8)
        ax.tick_params(colors=TEXT_SILVER, labelsize=8)
        ax.grid(True, axis="x", color="#1e3a4c", linestyle="--", linewidth=0.5)
        fig.tight_layout(pad=1.4)

        self.chart_canvas = FigureCanvasTkAgg(fig, master=self.chart_card)
        self.chart_canvas.draw()
        self.chart_canvas.get_tk_widget().pack(fill="both", expand=True, padx=6, pady=6)

    def export_turnover_excel(self):
        if self.cat_df.empty:
            messagebox.showwarning("No Data", "No turnover data available to export.")
            return

        year_str = self.year_var.get().strip()
        month_str = self.month_var.get()
        try:
            period_days = max(1, int(self.days_var.get().strip()))
        except ValueError:
            period_days = 30

        default_name = f"Beverage_Turnover_Residence_Report_{month_str}_{year_str}.xlsx"
        save_path = filedialog.asksaveasfilename(
            title="Save Beverage Turnover & Residence Report",
            initialdir=REPORTS_DIR,
            initialfile=default_name,
            defaultextension=".xlsx",
            filetypes=[("Excel Workbook", "*.xlsx")],
        )
        if not save_path:
            return

        wb = Workbook()

        # Executive Styles
        navy_fill = PatternFill("solid", fgColor="0F2439")
        slate_fill = PatternFill("solid", fgColor="E2E8F0")
        section_fill = PatternFill("solid", fgColor="1F4E78")
        hdr_blue = PatternFill("solid", fgColor="9BC2E6")
        row_blue = PatternFill("solid", fgColor="E8F1FA")
        white_fill = PatternFill("solid", fgColor="FFFFFF")
        tot_fill = PatternFill("solid", fgColor="D9E1F2")
        ok_fill = PatternFill("solid", fgColor="DCFCE7")
        warn_fill = PatternFill("solid", fgColor="FEF3C7")
        alert_fill = PatternFill("solid", fgColor="FEE2E2")

        thin = Border(
            left=Side(style="thin", color="94A3B8"),
            right=Side(style="thin", color="94A3B8"),
            top=Side(style="thin", color="94A3B8"),
            bottom=Side(style="thin", color="94A3B8"),
        )
        med_bottom = Border(
            left=Side(style="thin", color="475569"),
            right=Side(style="thin", color="475569"),
            top=Side(style="thin", color="475569"),
            bottom=Side(style="medium", color="0F2439"),
        )

        f_title = Font(name="Calibri", size=14, bold=True, color="FFFFFF")
        f_sub = Font(name="Calibri", size=10, bold=True, italic=True, color="334155")
        f_sec = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
        f_hdr = Font(name="Calibri", size=9, bold=True, color="0F172A")
        f_bold = Font(name="Calibri", size=9, bold=True, color="0F172A")
        f_reg = Font(name="Calibri", size=9, color="1E293B")
        f_ok = Font(name="Calibri", size=9, bold=True, color="166534")
        f_warn = Font(name="Calibri", size=9, bold=True, color="92400E")
        f_alert = Font(name="Calibri", size=9, bold=True, color="991B1B")

        def setup_banner(ws, last_col, title, subtitle):
            ws.views.sheetView[0].showGridLines = False
            last_ltr = get_column_letter(last_col)
            ws.merge_cells(f"A1:{last_ltr}1")
            c1 = ws["A1"]
            c1.value = title
            c1.font = f_title
            c1.fill = navy_fill
            c1.alignment = Alignment(horizontal="center", vertical="center")
            ws.row_dimensions[1].height = 28

            ws.merge_cells(f"A2:{last_ltr}2")
            c2 = ws["A2"]
            c2.value = subtitle
            c2.font = f_sub
            c2.fill = slate_fill
            c2.alignment = Alignment(horizontal="center", vertical="center")
            ws.row_dimensions[2].height = 20

            ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
            ws.page_setup.paperSize = ws.PAPERSIZE_A4
            ws.sheet_properties.pageSetUpPr.fitToPage = True
            ws.page_setup.fitToWidth = 1
            ws.page_setup.fitToHeight = 0

        # ------------------------------------------------------------------
        # SHEET 1: TURNOVER SUMMARY (CATEGORY-WISE)
        # ------------------------------------------------------------------
        ws1 = wb.active
        ws1.title = "Turnover Summary"
        setup_banner(
            ws1, 11,
            f"SHANGRI-LA HAMBANTOTA — BEVERAGE TURNOVER & STOCK RESIDENCE REPORT ({month_str} {year_str})",
            f"COGS Source: Outlet_Movements (BTL + Shot + Cocktail) × Unit Cost  |  Residence Days = (Closing ÷ Total COGS) × {period_days}",
        )
        for idx, w in enumerate([14, 15, 14, 14, 14, 15, 15, 12, 14, 12, 18], start=1):
            ws1.column_dimensions[get_column_letter(idx)].width = w
        for rr in range(4, 19):
            ws1.row_dimensions[rr].height = 15

        ws1.merge_cells("A19:K19")
        sc1 = ws1["A19"]
        sc1.value = "  CONSOLIDATED BEVERAGE & TOBACCO — TURNOVER & RESIDENCE PERIOD BY CATEGORY (LKR)"
        sc1.font = f_sec
        sc1.fill = section_fill
        sc1.alignment = Alignment(horizontal="left", vertical="center")
        ws1.row_dimensions[19].height = 21
        for c_i in range(1, 12):
            ws1.cell(row=19, column=c_i).border = thin

        hdrs1 = [
            "CATEGORY", "STORE ISSUES\n(LKR)", "BTL SALES\nCOGS (LKR)", "SHOT SALES\nCOGS (LKR)",
            "COCKTAIL\nCOGS (LKR)", "TOTAL COGS\n(LKR)", "CLOSING STOCK\n(LKR)",
            "TURNOVER\n(TIMES/MO)", "RESIDENCE\n(DAYS)", "TARGET PAR\n(DAYS)", "CONTROL\nSTATUS",
        ]
        for c_i, h in enumerate(hdrs1, start=1):
            cell = ws1.cell(row=20, column=c_i, value=h)
            cell.font = f_hdr
            cell.fill = hdr_blue if c_i not in (1, 11) else white_fill
            cell.border = med_bottom
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        ws1.row_dimensions[20].height = 30

        r = 21
        for _, row in self.cat_df.sort_values("Category").iterrows():
            ws1.cell(row=r, column=1, value=row["Category"]).font = f_bold
            ws1.cell(row=r, column=1).fill = white_fill
            ws1.cell(row=r, column=1).border = thin

            for col_i, val in [
                (2, row["Issues_Val"]), (3, row["BTL_Val"]), (4, row["Shot_Val"]),
                (5, row["Cocktail_Val"]), (7, row["Closing_Val"]),
            ]:
                c = ws1.cell(row=r, column=col_i, value=float(val))
                c.number_format = '#,##0.00;(#,##0.00);"-"'
                c.font = f_reg
                c.fill = row_blue
                c.border = thin

            ct = ws1.cell(row=r, column=6, value=f"=SUM(C{r}:E{r})")
            ct.number_format = '#,##0.00;(#,##0.00);"-"'
            ct.font = f_bold
            ct.fill = tot_fill
            ct.border = thin

            ctr = ws1.cell(row=r, column=8, value=f"=IFERROR(F{r}/G{r},0)")
            ctr.number_format = '0.00"x"'
            ctr.font = f_reg
            ctr.fill = white_fill
            ctr.border = thin
            ctr.alignment = Alignment(horizontal="center")

            cres = ws1.cell(row=r, column=9, value=f"=IFERROR((G{r}/F{r})*{period_days},0)")
            cres.number_format = '0.0'
            cres.font = f_bold
            cres.fill = white_fill
            cres.border = thin
            cres.alignment = Alignment(horizontal="center")

            cpar = ws1.cell(row=r, column=10, value=int(row["Par_Days"]))
            cpar.number_format = '0'
            cpar.font = f_reg
            cpar.fill = row_blue
            cpar.border = thin
            cpar.alignment = Alignment(horizontal="center")

            cst = ws1.cell(
                row=r, column=11,
                value=f'=IF(F{r}=0,"DEAD STOCK",IF(I{r}>J{r},"▲ OVERSTOCK / SLOW",IF(I{r}<(J{r}*0.5),"⚡ FAST MOVING","● OPTIMAL")))'
            )
            cst.alignment = Alignment(horizontal="center")
            cst.border = thin
            if row["COGS_Val"] == 0 or row["Residence_Days"] > row["Par_Days"]:
                cst.fill, cst.font = alert_fill, f_alert
            elif row["Residence_Days"] < row["Par_Days"] * 0.5:
                cst.fill, cst.font = ok_fill, f_ok
            else:
                cst.fill, cst.font = warn_fill, f_warn

            ws1.row_dimensions[r].height = 17
            r += 1

        last_r1 = r - 1
        ws1.cell(row=r, column=1, value="TOTAL").font = f_bold
        ws1.cell(row=r, column=1).fill = tot_fill
        ws1.cell(row=r, column=1).border = med_bottom
        for col_i in (2, 3, 4, 5, 6, 7):
            ltr = get_column_letter(col_i)
            tc = ws1.cell(row=r, column=col_i, value=f"=SUM({ltr}21:{ltr}{last_r1})")
            tc.number_format = '#,##0.00;(#,##0.00);"-"'
            tc.font = f_bold
            tc.fill = hdr_blue
            tc.border = med_bottom

        ws1.cell(row=r, column=8, value=f"=IFERROR(F{r}/G{r},0)").number_format = '0.00"x"'
        ws1.cell(row=r, column=9, value=f"=IFERROR((G{r}/F{r})*{period_days},0)").number_format = '0.0'
        ws1.cell(row=r, column=10, value=f"=AVERAGE(J21:J{last_r1})").number_format = '0'
        ws1.cell(row=r, column=11, value="CONSOLIDATED")
        for col_i in (8, 9, 10, 11):
            c = ws1.cell(row=r, column=col_i)
            c.font = f_bold
            c.fill = tot_fill
            c.border = med_bottom
            c.alignment = Alignment(horizontal="center")
        ws1.row_dimensions[r].height = 19

        _add_dark_residence_chart(
            ws1, "STOCK RESIDENCE PERIOD BY CATEGORY (DAYS ON HAND)",
            cat_col=1, val_col=9, first_r=21, last_r=last_r1,
            start_r=4, end_r=18, start_c=0, end_c=11,
        )

        # ------------------------------------------------------------------
        # SHEET 2: OUTLET BREAKDOWN
        # ------------------------------------------------------------------
        ws2 = wb.create_sheet("Outlet Breakdown")
        setup_banner(
            ws2, 9,
            f"SHANGRI-LA HAMBANTOTA — OUTLET-WISE TURNOVER & RESIDENCE ({month_str} {year_str})",
            "Store Issues vs Actual COGS (BTL + Shot + Cocktail) vs Physical Closing Stock Value",
        )
        for idx, w in enumerate([26, 15, 14, 14, 14, 15, 15, 13, 15], start=1):
            ws2.column_dimensions[get_column_letter(idx)].width = w
        for rr in range(4, 18):
            ws2.row_dimensions[rr].height = 15

        ws2.merge_cells("A18:I18")
        sc2 = ws2["A18"]
        sc2.value = "  OUTLET PERFORMANCE — COGS vs CLOSING STOCK & RESIDENCE DAYS"
        sc2.font = f_sec
        sc2.fill = section_fill
        sc2.alignment = Alignment(horizontal="left", vertical="center")
        ws2.row_dimensions[18].height = 21
        for c_i in range(1, 10):
            ws2.cell(row=18, column=c_i).border = thin

        hdrs2 = [
            "OUTLET", "STORE ISSUES\n(LKR)", "BTL SALES\nCOGS (LKR)", "SHOT SALES\nCOGS (LKR)",
            "COCKTAIL\nCOGS (LKR)", "TOTAL COGS\n(LKR)", "CLOSING STOCK\n(LKR)",
            "TURNOVER\n(TIMES/MO)", "RESIDENCE\n(DAYS)",
        ]
        for c_i, h in enumerate(hdrs2, start=1):
            cell = ws2.cell(row=19, column=c_i, value=h)
            cell.font = f_hdr
            cell.fill = hdr_blue if c_i != 1 else white_fill
            cell.border = med_bottom
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        ws2.row_dimensions[19].height = 30

        r2 = 20
        for _, row in self.out_df.sort_values("Outlet").iterrows():
            ws2.cell(row=r2, column=1, value=row["Outlet"]).font = f_bold
            ws2.cell(row=r2, column=1).fill = white_fill
            ws2.cell(row=r2, column=1).border = thin

            for col_i, val in [
                (2, row["Issues_Val"]), (3, row["BTL_Val"]), (4, row["Shot_Val"]),
                (5, row["Cocktail_Val"]), (7, row["Closing_Val"]),
            ]:
                c = ws2.cell(row=r2, column=col_i, value=float(val))
                c.number_format = '#,##0.00;(#,##0.00);"-"'
                c.font = f_reg
                c.fill = row_blue
                c.border = thin

            ct = ws2.cell(row=r2, column=6, value=f"=SUM(C{r2}:E{r2})")
            ct.number_format = '#,##0.00;(#,##0.00);"-"'
            ct.font = f_bold
            ct.fill = tot_fill
            ct.border = thin

            ctr = ws2.cell(row=r2, column=8, value=f"=IFERROR(F{r2}/G{r2},0)")
            ctr.number_format = '0.00"x"'
            ctr.font = f_reg
            ctr.fill = white_fill
            ctr.border = thin
            ctr.alignment = Alignment(horizontal="center")

            cres = ws2.cell(row=r2, column=9, value=f"=IFERROR((G{r2}/F{r2})*{period_days},0)")
            cres.number_format = '0.0'
            cres.font = f_bold
            cres.fill = white_fill
            cres.border = thin
            cres.alignment = Alignment(horizontal="center")
            ws2.row_dimensions[r2].height = 18
            r2 += 1

        _add_dark_residence_chart(
            ws2, "OUTLET-WISE STOCK RESIDENCE PERIOD (DAYS ON HAND)",
            cat_col=1, val_col=9, first_r=20, last_r=r2 - 1,
            start_r=4, end_r=17, start_c=0, end_c=9,
        )

        # ------------------------------------------------------------------
        # SHEET 3: ITEM DETAIL
        # ------------------------------------------------------------------
        ws3 = wb.create_sheet("Item Detail")
        setup_banner(
            ws3, 10,
            f"ITEM-LEVEL COGS & CLOSING VALUE DETAIL ({month_str} {year_str})",
            "Audit verification sheet linked from Outlet_Movements + Master_Data.xlsx (Beverage_Master)",
        )
        for idx, w in enumerate([25, 14, 30, 12, 13, 13, 13, 13, 14, 14], start=1):
            ws3.column_dimensions[get_column_letter(idx)].width = w

        hdrs3 = [
            "Outlet", "Item_Code", "Item_Name", "Category", "Unit_Cost_LKR",
            "BTL_COGS", "Shot_COGS", "Cocktail_COGS", "Total_COGS", "Closing_Value",
        ]
        for c_i, h in enumerate(hdrs3, start=1):
            cell = ws3.cell(row=4, column=c_i, value=h)
            cell.font = f_hdr
            cell.fill = hdr_blue
            cell.border = med_bottom
            cell.alignment = Alignment(horizontal="center", vertical="center")
        ws3.row_dimensions[4].height = 22

        r3 = 5
        for _, row in self.item_df.iterrows():
            vals = [
                row["Outlet"], row["Item_Code"], row["Item_Name"], row["Category"],
                float(row["Unit_Cost_LKR"]), float(row["BTL_Val"]), float(row["Shot_Val"]),
                float(row["Cocktail_Val"]), float(row["COGS_Val"]), float(row["Closing_Val"]),
            ]
            for c_i, v in enumerate(vals, start=1):
                c = ws3.cell(row=r3, column=c_i, value=v)
                c.font = f_reg
                c.border = thin
                if c_i >= 5:
                    c.number_format = '#,##0.00'
            ws3.row_dimensions[r3].height = 16
            r3 += 1

        wb.save(save_path)
        messagebox.showinfo("Exported", f"Beverage Turnover & Residence Report saved!\n\n{save_path}")