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
from openpyxl.chart.layout import Layout, ManualLayout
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

# Try reusing project's existing data loader
try:
    from inventory_summary_manager import load_movements_df
except Exception:
    load_movements_df = None

# Paths
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
HISTORY_PATH = os.path.join(BASE_DIR, "Inventory_Value_History.xlsx")
REPORTS_DIR = os.path.join(BASE_DIR, "Inventory_Value_Reports")
os.makedirs(REPORTS_DIR, exist_ok=True)

MONTH_NAMES = ["JAN", "FEB", "MAR", "APR", "MAY", "JUN", "JUL", "AUG", "SEP", "OCT", "NOV", "DEC"]

BEV_CATEGORIES = [
    "BBEER", "BJAPWINE", "BJUICE", "BNONALCO", "BSDRINK",
    "BSPIRIT", "BWATER", "CIGARETTE", "WWINECOK", "WWINEDES",
    "WWINERED", "WWINERSE", "WWINESPK", "WWINEWHT", "BMISC",
]
TOBACCO_CATEGORIES = ["CIGAR", "CIGARETTE"]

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
    Loads Master Product Template from project folder.
    Returns dict: key (item_code/name uppercase) -> {"cost": float, "category": str, "group": "BEVERAGE"|"TOBACCO"}
    """
    mapping = {}
    candidates = [
        "Master_Product_Template.xlsx",
        "Master_Products.xlsx",
        "Product_Master.xlsx",
        "Master_Data.xlsx",
    ]
    master_df = None
    for fname in candidates:
        fpath = os.path.join(BASE_DIR, fname)
        if os.path.exists(fpath):
            try:
                master_df = pd.read_excel(fpath)
                break
            except Exception:
                continue

    if master_df is None or master_df.empty:
        return mapping

    code_col = _find_col(master_df, ["item_code", "product_code", "code", "sku", "product"])
    name_col = _find_col(master_df, ["item_name", "product_name", "description", "name"])
    cost_col = _find_col(master_df, ["unit_cost", "cost_price", "cost", "price", "avg_cost", "wac"])
    cat_col = _find_col(master_df, ["type", "category", "item_type", "sub_category", "product_type"])
    grp_col = _find_col(master_df, ["group", "department", "main_group"])

    for _, row in master_df.iterrows():
        cost = 0.0
        if cost_col and pd.notna(row[cost_col]):
            try:
                cost = float(row[cost_col])
            except Exception:
                cost = 0.0
        raw_cat = str(row[cat_col]).strip().upper() if cat_col and pd.notna(row[cat_col]) else "MISC"
        raw_grp = str(row[grp_col]).strip().upper() if grp_col and pd.notna(row[grp_col]) else ""

        is_tobacco = any(k in raw_cat or k in raw_grp for k in ("CIGAR", "CIGARETTE", "TOBACCO", "TOB"))
        group = "TOBACCO" if is_tobacco else "BEVERAGE"

        info = {"cost": cost, "category": raw_cat, "group": group}
        if code_col and pd.notna(row[code_col]):
            mapping[str(row[code_col]).strip().upper()] = info
        if name_col and pd.notna(row[name_col]):
            mapping[str(row[name_col]).strip().upper()] = info
    return mapping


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


def _load_history_df() -> pd.DataFrame:
    if os.path.exists(HISTORY_PATH):
        try:
            return pd.read_excel(HISTORY_PATH)
        except Exception:
            pass
    return pd.DataFrame(columns=["Year", "Month", "Month_Idx", "Outlet", "Group", "Category", "Closing_Value"])


def _rich_text(color_hex: str, size_pt: int = 9, bold: bool = False) -> RichText:
    cp = CharacterProperties(
        sz=size_pt * 100,
        b=bold,
        solidFill=ColorChoice(srgbClr=color_hex),
    )
    return RichText(p=[Paragraph(pPr=ParagraphProperties(defRPr=cp), endParaRPr=cp)])


def _add_dark_bar_chart(ws, title: str, hdr_row: int, total_row: int, start_row: int, end_row: int, max_month_idx: int = 12):
    """
    Adds a dark-themed orange Bar Chart anchored strictly from Column C (JAN)
    to the end of the last populated month column, with ManualLayout so every bar
    aligns 1-to-1 directly above its matching table column for ALL outlets.
    """
    chart = BarChart()
    chart.type = "col"
    chart.grouping = "clustered"
    chart.title = title
    chart.y_axis.title = None
    chart.x_axis.title = None
    chart.legend = None
    chart.gapWidth = 75

    # Last column with data (C=3 for JAN ... N=14 for DEC)
    end_col_num = 2 + max(1, min(12, int(max_month_idx)))

    # Categories & Data ONLY up to last month with values
    cats = Reference(ws, min_col=3, max_col=end_col_num, min_row=hdr_row, max_row=hdr_row)
    data = Reference(ws, min_col=3, max_col=end_col_num, min_row=total_row, max_row=total_row)
    chart.add_data(data, from_rows=True, titles_from_data=False)
    chart.set_categories(cats)

    # Dark executive chart area & plot area
    dark_bg = "1F2933"
    chart.graphical_properties = GraphicalProperties(solidFill=dark_bg, ln=LineProperties(solidFill="334E68"))
    chart.plot_area.graphicalProperties = GraphicalProperties(solidFill=dark_bg, ln=LineProperties(solidFill=dark_bg))

    # Force plot area to span 100% width of chart (so JAN bar aligns directly over Column C)
    chart.plot_area.layout = Layout(
        manualLayout=ManualLayout(
            xMode="edge",
            yMode="edge",
            x=0.0,
            y=0.14,
            w=1.0,
            h=0.72,
        )
    )

    # Hide Y-axis tick labels (exact values are already shown crisp & white above every bar)
    chart.y_axis.tickLblPos = "none"
    chart.y_axis.delete = False
    chart.x_axis.delete = False

    # Orange bars + crisp white data labels
    if chart.series:
        s = chart.series[0]
        s.graphicalProperties.solidFill = "ED7D31"
        s.graphicalProperties.line.solidFill = "C55A11"
        s.dLbls = DataLabelList()
        s.dLbls.showVal = True
        s.dLbls.showCatName = False
        s.dLbls.showSerName = False
        s.dLbls.showLegendKey = False
        s.dLbls.numFmt = "#,##0.00"
        s.dLbls.dLblPos = "outEnd"
        try:
            s.dLbls.txPr = _rich_text("FFFFFF", size_pt=8, bold=True)
        except Exception:
            pass

    # Clean white X-axis month labels & subtle horizontal gridlines
    try:
        chart.x_axis.txPr = _rich_text("FFFFFF", size_pt=8, bold=True)
        chart.y_axis.majorGridlines.spPr = GraphicalProperties(ln=LineProperties(solidFill="334E68"))
        if chart.title is not None:
            chart.title.tx.rich.p[0].pPr = ParagraphProperties(
                defRPr=CharacterProperties(sz=1300, b=True, solidFill=ColorChoice(srgbClr="FFFFFF"))
            )
    except Exception:
        pass

    # Exact column alignment:
    # col=2 is Column C (JAN). Ends strictly at end_col_num (last populated month column).
    anchor = TwoCellAnchor(
        editAs="twoCell",
        _from=AnchorMarker(col=2, colOff=0, row=start_row - 1, rowOff=0),
        to=AnchorMarker(col=end_col_num, colOff=0, row=end_row, rowOff=0),
    )
    chart.anchor = anchor
    ws.add_chart(chart)


class InventoryValueManagerView(ctk.CTkFrame):
    def __init__(self, master, user_info=None, **kwargs):
        super().__init__(master, fg_color=BG_DARK, **kwargs)
        self.pack(fill="both", expand=True)

        self.user_info = user_info
        today = datetime.date.today()
        self.year_var = ctk.StringVar(value=str(today.year))
        self.month_var = ctk.StringVar(value=MONTH_NAMES[today.month - 1])

        self.current_outlet_rows = []
        self.current_snapshot_rows = []

        self._build_ui()
        self.refresh_dashboard()

    def _build_ui(self):
        # Header Bar
        hdr = ctk.CTkFrame(self, fg_color=BG_CARD, border_color=NEON_CYAN, border_width=1, corner_radius=12)
        hdr.pack(fill="x", padx=16, pady=(10, 6))

        ctk.CTkLabel(
            hdr,
            text="07. INVENTORY VALUE & TREND REPORT (BEVERAGE & TOBACCO)",
            font=("Segoe UI", 16, "bold"),
            text_color=NEON_CYAN,
        ).pack(side="left", padx=16, pady=10)

        ctk.CTkButton(
            hdr,
            text="📤 EXPORT MANAGEMENT EXCEL",
            command=self.export_management_excel,
            fg_color="#133829",
            hover_color="#1e5941",
            border_color=NEON_GREEN,
            border_width=2,
            text_color=NEON_GREEN,
            font=("Segoe UI", 11, "bold"),
            height=34,
            corner_radius=8,
        ).pack(side="right", padx=(6, 14), pady=8)

        ctk.CTkButton(
            hdr,
            text="💾 SAVE MONTH SNAPSHOT",
            command=self.save_month_snapshot,
            fg_color="#2a220c",
            hover_color="#403312",
            border_color=NEON_GOLD,
            border_width=1,
            text_color=NEON_GOLD,
            font=("Segoe UI", 11, "bold"),
            height=34,
            corner_radius=8,
        ).pack(side="right", padx=6, pady=8)

        # Filter Bar
        flt = ctk.CTkFrame(self, fg_color=BG_PANEL, border_color=BORDER_DIM, border_width=1, corner_radius=10)
        flt.pack(fill="x", padx=16, pady=(0, 8))

        ctk.CTkLabel(flt, text="Year:", font=("Segoe UI", 12, "bold"), text_color=TEXT_SILVER).pack(side="left", padx=(14, 6), pady=8)
        ctk.CTkEntry(flt, textvariable=self.year_var, width=80, height=30, fg_color=BG_CARD, border_color=NEON_CYAN, text_color=TEXT_WHITE).pack(side="left", padx=(0, 12))

        ctk.CTkLabel(flt, text="Month:", font=("Segoe UI", 12, "bold"), text_color=TEXT_SILVER).pack(side="left", padx=(0, 6))
        ctk.CTkOptionMenu(
            flt,
            variable=self.month_var,
            values=MONTH_NAMES,
            width=95,
            height=30,
            fg_color=BG_CARD,
            button_color="#123044",
            text_color=NEON_CYAN,
        ).pack(side="left", padx=(0, 14))

        ctk.CTkButton(
            flt,
            text="🔄 CALCULATE & UPDATE TREND",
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

        self.kpi_bev = self._make_kpi(kpi_row, 0, "TOTAL BEVERAGE VALUE", "LKR 0.00", NEON_CYAN)
        self.kpi_tob = self._make_kpi(kpi_row, 1, "TOTAL TOBACCO VALUE", "LKR 0.00", NEON_GOLD)
        self.kpi_all = self._make_kpi(kpi_row, 2, "GRAND TOTAL INVENTORY", "LKR 0.00", NEON_GREEN)
        self.kpi_var = self._make_kpi(kpi_row, 3, "MoM VARIANCE %", "0.00%", TEXT_SILVER)

        # Main Split: Left Table | Right Charts
        main_split = ctk.CTkFrame(self, fg_color="transparent")
        main_split.pack(fill="both", expand=True, padx=16, pady=(0, 12))
        main_split.columnconfigure(0, weight=5)
        main_split.columnconfigure(1, weight=5)
        main_split.rowconfigure(0, weight=1)

        # Left: Outlet-wise Table
        tbl_card = ctk.CTkFrame(main_split, fg_color=BG_CARD, border_color=BORDER_DIM, border_width=1, corner_radius=12)
        tbl_card.grid(row=0, column=0, sticky="nsew", padx=(0, 8))

        ctk.CTkLabel(
            tbl_card,
            text="OUTLET-WISE CLOSING VALUE & CONTROL ALERTS",
            font=("Segoe UI", 12, "bold"),
            text_color=NEON_GOLD,
        ).pack(anchor="w", padx=12, pady=(10, 4))

        style = ttk.Style()
        style.theme_use("clam")
        style.configure("INV.Treeview", background="#071118", foreground=TEXT_WHITE, fieldbackground="#071118", rowheight=26, font=("Segoe UI", 9))
        style.configure("INV.Treeview.Heading", background="#123044", foreground=NEON_CYAN, font=("Segoe UI", 9, "bold"))

        cols = ("Group", "Outlet", "Prev_Month", "Closing_Val", "Var_Pct", "Alert")
        self.tree = ttk.Treeview(tbl_card, columns=cols, show="headings", style="INV.Treeview")
        self.tree.tag_configure("high", background="#290f15", foreground=NEON_RED)
        self.tree.tag_configure("low", background="#261d09", foreground=NEON_GOLD)
        self.tree.tag_configure("ok", background="#071118", foreground=TEXT_WHITE)
        self.tree.tag_configure("total", background="#132a3d", foreground=NEON_GREEN, font=("Segoe UI", 9, "bold"))

        headers = {
            "Group": ("Group", 85, "center"),
            "Outlet": ("Outlet", 145, "w"),
            "Prev_Month": ("Beginning (LKR)", 110, "e"),
            "Closing_Val": ("Closing (LKR)", 110, "e"),
            "Var_Pct": ("MoM %", 70, "e"),
            "Alert": ("Control Status", 115, "center"),
        }
        for c, (txt, w, anc) in headers.items():
            self.tree.heading(c, text=txt)
            self.tree.column(c, width=w, anchor=anc)

        vsb = ttk.Scrollbar(tbl_card, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=vsb.set)
        vsb.pack(side="right", fill="y", pady=6)
        self.tree.pack(fill="both", expand=True, padx=8, pady=(0, 10))

        # Right: Charts Container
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
        month_str = self.month_var.get()
        month_idx = MONTH_NAMES.index(month_str) + 1

        master_map = _load_master_product_map()
        df = _load_movements_data()
        hist_df = _load_history_df()

        # Previous month lookup from Inventory_Value_History.xlsx
        prev_year, prev_m_idx = (year - 1, 12) if month_idx == 1 else (year, month_idx - 1)
        prev_map = {}
        if not hist_df.empty:
            p_sub = hist_df[(hist_df["Year"] == prev_year) & (hist_df["Month_Idx"] == prev_m_idx)]
            if not p_sub.empty:
                for (grp, out), gdf in p_sub.groupby(["Group", "Outlet"]):
                    prev_map[(str(grp).upper(), str(out).strip().upper())] = float(gdf["Closing_Value"].sum())

        # Calculate current closing value per (Group, Outlet, Category) from DBR movements
        self.current_snapshot_rows = []
        outlet_totals = {}  # (group, outlet) -> closing_value

        if not df.empty:
            outlet_col = _find_col(df, ["outlet", "outlet_name", "bar"])
            code_col = _find_col(df, ["item_code", "product_code", "code", "sku"])
            name_col = _find_col(df, ["item_name", "product_name", "description", "name"])
            close_col = _find_col(df, ["physical_closing", "closing_stock", "closing", "qty_on_hand"])
            date_col = _find_col(df, ["date", "txn_date", "entry_date"])

            work = df.copy()
            if date_col:
                work["_dt"] = pd.to_datetime(work[date_col], errors="coerce")
                work = work[(work["_dt"].dt.year == year) & (work["_dt"].dt.month == month_idx)]
                if not work.empty and code_col and outlet_col:
                    work = work.sort_values("_dt").drop_duplicates(subset=[outlet_col, code_col], keep="last")

            if not work.empty and close_col:
                work["_qty"] = pd.to_numeric(work[close_col], errors="coerce").fillna(0.0)
                for _, r in work.iterrows():
                    out = str(r[outlet_col]).strip() if outlet_col and pd.notna(r[outlet_col]) else "UNKNOWN"
                    c_key = str(r[code_col]).strip().upper() if code_col and pd.notna(r[code_col]) else ""
                    n_key = str(r[name_col]).strip().upper() if name_col and pd.notna(r[name_col]) else ""
                    info = master_map.get(c_key) or master_map.get(n_key) or {"cost": 0.0, "category": "MISC", "group": "BEVERAGE"}
                    val = round(float(r["_qty"]) * float(info["cost"]), 2)
                    grp = info["group"]
                    cat = info["category"]

                    outlet_totals[(grp, out.upper())] = outlet_totals.get((grp, out.upper()), 0.0) + val
                    self.current_snapshot_rows.append({
                        "Year": year,
                        "Month": month_str,
                        "Month_Idx": month_idx,
                        "Outlet": out,
                        "Group": grp,
                        "Category": cat,
                        "Closing_Value": val,
                    })

        # Fallback: if no live DBR rows for selected month, display saved snapshot from history
        if not outlet_totals and not hist_df.empty:
            c_sub = hist_df[(hist_df["Year"] == year) & (hist_df["Month_Idx"] == month_idx)]
            for (grp, out), gdf in c_sub.groupby(["Group", "Outlet"]):
                outlet_totals[(str(grp).upper(), str(out).strip().upper())] = float(gdf["Closing_Value"].sum())

        # Populate Table & KPIs
        for item in self.tree.get_children():
            self.tree.delete(item)
        self.current_outlet_rows = []

        bev_total = tob_total = prev_grand = 0.0
        all_keys = sorted(set(outlet_totals.keys()) | set(prev_map.keys()))

        for grp, out in all_keys:
            cur_v = outlet_totals.get((grp, out), 0.0)
            prv_v = prev_map.get((grp, out), 0.0)
            if grp == "TOBACCO":
                tob_total += cur_v
            else:
                bev_total += cur_v
            prev_grand += prv_v

            var_pct = ((cur_v - prv_v) / prv_v) * 100.0 if prv_v > 0 else 0.0

            if var_pct >= 10.0:
                alert, tag = "▲ OVERSTOCK RISK", "high"
            elif var_pct <= -15.0:
                alert, tag = "▼ HIGH USAGE/LOW", "low"
            else:
                alert, tag = "● NORMAL", "ok"

            row = (grp, out, f"{prv_v:,.2f}", f"{cur_v:,.2f}", f"{var_pct:+.1f}%", alert)
            self.tree.insert("", "end", values=row, tags=(tag,))
            self.current_outlet_rows.append((grp, out, prv_v, cur_v, var_pct, alert))

        grand = bev_total + tob_total
        grand_var = ((grand - prev_grand) / prev_grand * 100.0) if prev_grand > 0 else 0.0

        self.tree.insert("", "end", values=("TOTAL", "ALL OUTLETS", f"{prev_grand:,.2f}", f"{grand:,.2f}", f"{grand_var:+.1f}%", "SUMMARY"), tags=("total",))

        self.kpi_bev.configure(text=f"LKR {bev_total:,.2f}")
        self.kpi_tob.configure(text=f"LKR {tob_total:,.2f}")
        self.kpi_all.configure(text=f"LKR {grand:,.2f}")
        self.kpi_var.configure(
            text=f"{grand_var:+.2f}%",
            text_color=NEON_RED if grand_var >= 10 else (NEON_GOLD if grand_var <= -15 else NEON_GREEN),
        )

        m_msg = f"Master Costs Linked: {len(master_map)}" if master_map else "⚠ Place Master_Product_Template.xlsx in DBR folder"
        self.status_lbl.configure(text=m_msg, text_color=NEON_GREEN if master_map else NEON_GOLD)

        self._render_charts(year, hist_df, outlet_totals)

    def _render_charts(self, year: int, hist_df: pd.DataFrame, outlet_totals: dict):
        if not HAS_MPL:
            return
        if self.chart_canvas is not None:
            self.chart_canvas.get_tk_widget().destroy()

        fig = Figure(figsize=(5.5, 4.6), dpi=100, facecolor=BG_CARD)

        # Top Chart: Monthly Trend (JAN-DEC)
        ax1 = fig.add_subplot(211)
        ax1.set_facecolor(BG_PANEL)
        trend_vals = []
        for idx, _ in enumerate(MONTH_NAMES, start=1):
            if not hist_df.empty:
                sub = hist_df[(hist_df["Year"] == year) & (hist_df["Month_Idx"] == idx)]
                trend_vals.append(float(sub["Closing_Value"].sum()) / 1_000_000.0)
            else:
                trend_vals.append(0.0)

        ax1.plot(MONTH_NAMES, trend_vals, color=NEON_CYAN, marker="o", linewidth=2, markersize=5)
        ax1.set_title(f"{year} Monthly Total Inventory Value Trend (LKR Millions)", color=TEXT_WHITE, fontsize=9, fontweight="bold")
        ax1.tick_params(colors=TEXT_SILVER, labelsize=7)
        ax1.grid(True, color="#1e3a4c", linestyle="--", linewidth=0.5)

        # Bottom Chart: Outlet Closing Bar Chart
        ax2 = fig.add_subplot(212)
        ax2.set_facecolor(BG_PANEL)
        if outlet_totals:
            sorted_out = sorted(outlet_totals.items(), key=lambda x: x[1], reverse=True)[:8]
            labels = [k[1][:10] for k, _ in sorted_out]
            vals = [v / 1_000_000.0 for _, v in sorted_out]
            ax2.bar(labels, vals, color=NEON_GREEN, edgecolor=NEON_CYAN, linewidth=0.6)
            ax2.tick_params(colors=TEXT_SILVER, labelsize=7, axis="x", rotation=15)
            ax2.tick_params(colors=TEXT_SILVER, labelsize=7, axis="y")
        ax2.set_title("Outlet Closing Value Comparison (LKR Millions)", color=TEXT_WHITE, fontsize=9, fontweight="bold")
        ax2.grid(True, axis="y", color="#1e3a4c", linestyle="--", linewidth=0.5)

        fig.tight_layout(pad=1.6)
        self.chart_canvas = FigureCanvasTkAgg(fig, master=self.chart_card)
        self.chart_canvas.draw()
        self.chart_canvas.get_tk_widget().pack(fill="both", expand=True, padx=6, pady=6)

    def save_month_snapshot(self):
        if not self.current_snapshot_rows:
            messagebox.showwarning("No Data", "No closing inventory data available to snapshot for this month.")
            return

        year = int(self.year_var.get().strip())
        month_str = self.month_var.get()
        month_idx = MONTH_NAMES.index(month_str) + 1

        new_df = pd.DataFrame(self.current_snapshot_rows)
        new_df = new_df.groupby(["Year", "Month", "Month_Idx", "Outlet", "Group", "Category"], as_index=False)["Closing_Value"].sum()

        hist_df = _load_history_df()
        if not hist_df.empty:
            hist_df = hist_df[~((hist_df["Year"] == year) & (hist_df["Month_Idx"] == month_idx))]
            hist_df = pd.concat([hist_df, new_df], ignore_index=True)
        else:
            hist_df = new_df

        hist_df.to_excel(HISTORY_PATH, index=False)
        messagebox.showinfo("Saved", f"Snapshot for {month_str} {year} saved to:\n{HISTORY_PATH}")
        self.refresh_dashboard()

    def export_management_excel(self):
        hist_df = _load_history_df()
        if hist_df.empty and not self.current_outlet_rows:
            messagebox.showwarning("No Data", "Nothing to export.")
            return

        year_str = self.year_var.get().strip()
        try:
            year = int(year_str)
        except ValueError:
            year = datetime.date.today().year
        month_str = self.month_var.get()

        default_name = f"Beverage_Outlet_Summary_Report_{month_str}_{year}.xlsx"
        save_path = filedialog.asksaveasfilename(
            title="Save Management Outlet Summary Report",
            initialdir=REPORTS_DIR,
            initialfile=default_name,
            defaultextension=".xlsx",
            filetypes=[("Excel Workbook", "*.xlsx")],
        )
        if not save_path:
            return

        wb = Workbook()

        # Refined Executive Styles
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
        banner_navy = PatternFill("solid", fgColor="0F2439")
        sub_slate = PatternFill("solid", fgColor="E2E8F0")
        title_fill = PatternFill("solid", fgColor="1F4E78")
        hdr_fill = PatternFill("solid", fgColor="9BC2E6")
        data_fill = PatternFill("solid", fgColor="E8F1FA")
        white_fill = PatternFill("solid", fgColor="FFFFFF")
        tot_fill = PatternFill("solid", fgColor="D9E1F2")

        blk_bold_10 = Font(name="Calibri", bold=True, color="0F172A", size=10)
        blk_bold_9 = Font(name="Calibri", bold=True, color="0F172A", size=9)
        blk_reg_9 = Font(name="Calibri", bold=False, color="1E293B", size=9)
        outlet_banner_font = Font(name="Calibri", bold=True, color="FFFFFF", size=11)

        y_df = hist_df[hist_df["Year"] == year].copy() if not hist_df.empty else pd.DataFrame()

        cat_order = [
            "BBEER", "BJAPWINE", "BJUICE", "BMINIBAR", "BNONALCO",
            "BSDRINK", "BSPIRIT", "BWATER", "CIGAR", "CIGARETTE",
            "BWINECOK", "BWINEDES", "BWINERED", "BWINERSE", "BWINESPK", "BWINEWHT",
            "WWINECOK", "WWINEDES", "WWINERED", "WWINERSE", "WWINESPK", "WWINEWHT",
            "BMISC",
        ]
        found_cats = list(y_df["Category"].astype(str).str.strip().str.upper().unique()) if not y_df.empty else []
        ordered_cats = [c for c in cat_order if c in found_cats] + sorted([c for c in found_cats if c not in cat_order])
        if not ordered_cats:
            ordered_cats = BEV_CATEGORIES

        outlet_order = ["BOJUNHALA", "POOL BAR", "GOLF PUB", "MINI BAR", "GIMANHALA", "BEVERAGE STORE"]
        found_outlets = list(y_df["Outlet"].astype(str).str.strip().str.upper().unique()) if not y_df.empty else []
        ordered_outlets = [o for o in outlet_order if o in found_outlets] + sorted([o for o in found_outlets if o not in outlet_order])

        def _setup_sheet(ws, main_title: str, subtitle: str):
            # Clean white sheet with NO gridlines
            ws.views.sheetView[0].showGridLines = False
            ws.column_dimensions["A"].width = 16
            ws.column_dimensions["B"].width = 15
            for c_i in range(3, 15):
                ws.column_dimensions[get_column_letter(c_i)].width = 14

            # Executive Report Title Banner
            ws.merge_cells("A1:N1")
            t1 = ws["A1"]
            t1.value = main_title
            t1.font = Font(name="Calibri", size=14, bold=True, color="FFFFFF")
            t1.fill = banner_navy
            t1.alignment = Alignment(horizontal="center", vertical="center")
            ws.row_dimensions[1].height = 28

            ws.merge_cells("A2:N2")
            t2 = ws["A2"]
            t2.value = subtitle
            t2.font = Font(name="Calibri", size=10, bold=True, italic=True, color="334155")
            t2.fill = sub_slate
            t2.alignment = Alignment(horizontal="center", vertical="center")
            ws.row_dimensions[2].height = 20

            # Print setup: Landscape, Fit all columns on 1 page wide
            ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
            ws.page_setup.paperSize = ws.PAPERSIZE_A4
            ws.sheet_properties.pageSetUpPr.fitToPage = True
            ws.page_setup.fitToWidth = 1
            ws.page_setup.fitToHeight = 0

        def _write_outlet_block(ws, chart_start_row: int, block_title: str, sub_df: pd.DataFrame) -> int:
            chart_end_row = chart_start_row + 14
            for rr in range(chart_start_row, chart_end_row + 1):
                ws.row_dimensions[rr].height = 15

            title_row = chart_end_row + 1
            hdr_row = title_row + 1

            # Outlet Banner across full width A:N
            ws.merge_cells(start_row=title_row, start_column=1, end_row=title_row, end_column=14)
            tcell = ws.cell(row=title_row, column=1, value=f"  {block_title} — MONTHLY CLOSING VALUE BREAKDOWN (LKR)")
            tcell.font = outlet_banner_font
            tcell.fill = title_fill
            tcell.alignment = Alignment(horizontal="left", vertical="center")
            ws.row_dimensions[title_row].height = 21
            for c_i in range(1, 15):
                ws.cell(row=title_row, column=c_i).border = thin

            # Column Headers: CATEGORY | AVERAGE | JAN .. DEC
            h1 = ws.cell(row=hdr_row, column=1, value="CATEGORY")
            h2 = ws.cell(row=hdr_row, column=2, value="AVERAGE")
            for hc in (h1, h2):
                hc.font = blk_bold_10
                hc.fill = white_fill
                hc.border = med_bottom
                hc.alignment = Alignment(horizontal="center", vertical="center")

            for m_i, m_name in enumerate(MONTH_NAMES, start=1):
                mc = ws.cell(row=hdr_row, column=2 + m_i, value=m_name)
                mc.font = blk_bold_10
                mc.fill = hdr_fill
                mc.border = med_bottom
                mc.alignment = Alignment(horizontal="center", vertical="center")
            ws.row_dimensions[hdr_row].height = 19

            r = hdr_row + 1
            first_data_r = r

            for cat in ordered_cats:
                cat_sub = sub_df[sub_df["Category"].astype(str).str.strip().str.upper() == cat] if not sub_df.empty else pd.DataFrame()
                if block_title != "TOTAL BEVERAGE & TOBACCO" and cat_sub.empty:
                    if cat not in (
                        "BBEER", "BJAPWINE", "BJUICE", "BNONALCO", "BSDRINK",
                        "BSPIRIT", "BWATER", "CIGARETTE", "WWINECOK", "WWINEDES",
                        "WWINERED", "WWINERSE", "WWINESPK", "WWINEWHT", "BMISC",
                    ):
                        continue

                c_lbl = ws.cell(row=r, column=1, value=cat)
                c_lbl.font = blk_bold_9
                c_lbl.fill = white_fill
                c_lbl.border = thin

                avg_cell = ws.cell(row=r, column=2, value=f'=IFERROR(AVERAGEIF(C{r}:N{r},">0"),0)')
                avg_cell.number_format = '#,##0.00;(#,##0.00);"-"'
                avg_cell.font = blk_bold_9
                avg_cell.fill = white_fill
                avg_cell.border = thin

                for m_i in range(1, 13):
                    mv = float(cat_sub[cat_sub["Month_Idx"] == m_i]["Closing_Value"].sum()) if not cat_sub.empty else 0.0
                    mc = ws.cell(row=r, column=2 + m_i, value=round(mv, 2) if mv != 0 else None)
                    mc.number_format = '#,##0.00;(#,##0.00);"-"'
                    mc.font = blk_reg_9
                    mc.fill = data_fill
                    mc.border = thin
                ws.row_dimensions[r].height = 16
                r += 1

            last_data_r = r - 1

            # TOTAL row
            tot_lbl = ws.cell(row=r, column=1, value="TOTAL")
            tot_lbl.font = blk_bold_9
            tot_lbl.fill = tot_fill
            tot_lbl.border = med_bottom

            tot_avg = ws.cell(row=r, column=2, value=f'=IFERROR(AVERAGEIF(C{r}:N{r},">0"),0)')
            tot_avg.number_format = '#,##0.00;(#,##0.00);"-"'
            tot_avg.font = blk_bold_9
            tot_avg.fill = tot_fill
            tot_avg.border = med_bottom

            for col_idx in range(3, 15):
                col_ltr = get_column_letter(col_idx)
                tc = ws.cell(
                    row=r,
                    column=col_idx,
                    value=f"=SUM({col_ltr}{first_data_r}:{col_ltr}{last_data_r})" if last_data_r >= first_data_r else 0,
                )
                tc.number_format = '#,##0.00;(#,##0.00);"-"'
                tc.font = blk_bold_9
                tc.fill = hdr_fill
                tc.border = med_bottom
            ws.row_dimensions[r].height = 18

            total_row = r

            # Detect last month that has actual closing value (> 0)
            active_months = [
                m_i for m_i in range(1, 13)
                if not sub_df.empty and float(sub_df[sub_df["Month_Idx"] == m_i]["Closing_Value"].sum()) > 0
            ]
            last_m_idx = max(active_months) if active_months else (MONTH_NAMES.index(month_str) + 1)
            _add_dark_bar_chart(ws, block_title, hdr_row, total_row, chart_start_row, chart_end_row, max_month_idx=last_m_idx)

            return total_row + 3

        # Sheet 1: Outlet Summary
        ws_out = wb.active
        ws_out.title = "Outlet Summary"
        _setup_sheet(
            ws_out,
            f"SHANGRI-LA HAMBANTOTA — BEVERAGE & TOBACCO INVENTORY VALUE REPORT ({year})",
            f"Individual Outlet Closing Stock Value Trends & Category Breakdown  |  Reporting Period: As of {month_str} {year}",
        )

        cur_row = 4
        for out_name in ordered_outlets:
            o_df = y_df[y_df["Outlet"].astype(str).str.strip().str.upper() == out_name] if not y_df.empty else pd.DataFrame()
            cur_row = _write_outlet_block(ws_out, cur_row, out_name, o_df)

        # Sheet 2: Total Summary
        ws_tot = wb.create_sheet(title="Total Summary")
        _setup_sheet(
            ws_tot,
            f"SHANGRI-LA HAMBANTOTA — GRAND TOTAL INVENTORY VALUE SUMMARY ({year})",
            f"Consolidated Beverage & Tobacco Closing Stock Value Trend  |  Reporting Period: As of {month_str} {year}",
        )
        _write_outlet_block(ws_tot, 4, "TOTAL BEVERAGE & TOBACCO", y_df)

        wb.save(save_path)
        messagebox.showinfo("Exported", f"Management Outlet & Total Summary Report saved!\n\n{save_path}")