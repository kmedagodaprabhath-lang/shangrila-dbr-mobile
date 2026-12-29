import os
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

try:
    from matplotlib.figure import Figure
    from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg
    HAS_MPL = True
except Exception:
    HAS_MPL = False

# Paths
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
REPORTS_DIR = os.path.join(BASE_DIR, "Slow_Moving_Reports")
HISTORY_FILE = os.path.join(BASE_DIR, "Slow_Moving_History.xlsx")
os.makedirs(REPORTS_DIR, exist_ok=True)

MONTH_NAMES = ["JAN", "FEB", "MAR", "APR", "MAY", "JUN", "JUL", "AUG", "SEP", "OCT", "NOV", "DEC"]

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


def _load_master_product_map() -> dict:
    """Loads Item_Code, Item_Name, Category, Unit_Cost_LKR from Master_Data.xlsx -> Beverage_Master."""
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
        mapping[code_key] = {"cost": cost, "category": raw_cat, "name": raw_name}
    return mapping


def _load_transaction_data():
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


def _load_history() -> pd.DataFrame:
    cols = ["Period", "Outlet", "Item_Code", "Status", "Locked_Value_LKR", "Recommended_Action", "Saved_At"]
    if not os.path.exists(HISTORY_FILE):
        return pd.DataFrame(columns=cols)
    try:
        df = pd.read_excel(HISTORY_FILE)
        for c in cols:
            if c not in df.columns:
                df[c] = ""
        return df[cols]
    except Exception:
        return pd.DataFrame(columns=cols)


def _save_snapshot(period_key: str, action_df: pd.DataFrame):
    """Saves/updates the flagged Slow & Non-Moving items for the given YYYY-MM period."""
    hist = _load_history()
    hist = hist[hist["Period"].astype(str) != str(period_key)].copy()

    flagged = action_df[action_df["Status"].isin(["NON-MOVING (DEAD STOCK)", "SLOW-MOVING (RISK)"])].copy()
    if not flagged.empty:
        now_str = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        new_rows = pd.DataFrame({
            "Period": period_key,
            "Outlet": flagged["Outlet"].astype(str),
            "Item_Code": flagged["Item_Code"].astype(str),
            "Status": flagged["Status"].astype(str),
            "Locked_Value_LKR": flagged["Locked_Value_LKR"].astype(float),
            "Recommended_Action": flagged["Recommended_Action"].astype(str),
            "Saved_At": now_str,
        })
        hist = pd.concat([hist, new_rows], ignore_index=True)

    hist.to_excel(HISTORY_FILE, index=False)
    return len(flagged)


def _rich_text(color_hex: str, size_pt: int = 8, bold: bool = False) -> RichText:
    cp = CharacterProperties(sz=size_pt * 100, b=bold, solidFill=ColorChoice(srgbClr=color_hex))
    return RichText(p=[Paragraph(pPr=ParagraphProperties(defRPr=cp), endParaRPr=cp)])


def _add_dark_bar_chart(ws, title, cat_col, val_col, first_r, last_r, start_r, end_r, start_c, end_c,
                        bar_color="ED7D31", line_color="C55A11", num_fmt="#,##0"):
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
        s.graphicalProperties.solidFill = bar_color
        s.graphicalProperties.line.solidFill = line_color
        s.dLbls = DataLabelList()
        s.dLbls.showVal = True
        s.dLbls.showCatName = False
        s.dLbls.showSerName = False
        s.dLbls.showLegendKey = False
        s.dLbls.numFmt = num_fmt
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
                defRPr=CharacterProperties(sz=1100, b=True, solidFill=ColorChoice(srgbClr="FFFFFF"))
            )
    except Exception:
        pass

    chart.anchor = TwoCellAnchor(
        editAs="twoCell",
        _from=AnchorMarker(col=start_c, colOff=0, row=start_r - 1, rowOff=0),
        to=AnchorMarker(col=end_c, colOff=0, row=end_r, rowOff=0),
    )
    ws.add_chart(chart)


class SlowMovingManagerView(ctk.CTkFrame):
    def __init__(self, master, user_info=None, **kwargs):
        super().__init__(master, fg_color=BG_DARK, **kwargs)
        self.pack(fill="both", expand=True)

        self.user_info = user_info
        today = datetime.date.today()
        self.year_var = ctk.StringVar(value=str(today.year))
        self.month_var = ctk.StringVar(value=MONTH_NAMES[today.month - 1])
        self.outlet_var = ctk.StringVar(value="ALL OUTLETS")
        self.non_moving_days_var = ctk.StringVar(value="90")
        self.slow_pct_var = ctk.StringVar(value="20")

        self.action_df = pd.DataFrame()
        self.bucket_df = pd.DataFrame()
        self.outlet_df = pd.DataFrame()
        self.trend_df = pd.DataFrame()
        self.escalation_df = pd.DataFrame()

        self._build_ui()
        self.refresh_dashboard()

    def _build_ui(self):
        # Header Bar
        hdr = ctk.CTkFrame(self, fg_color=BG_CARD, border_color=NEON_GOLD, border_width=1, corner_radius=12)
        hdr.pack(fill="x", padx=16, pady=(10, 6))

        ctk.CTkLabel(
            hdr,
            text="09. SLOW & NON-MOVING STOCK REPORT — AGING & MANAGER ESCALATION",
            font=("Segoe UI", 16, "bold"),
            text_color=NEON_GOLD,
        ).pack(side="left", padx=16, pady=10)

        ctk.CTkButton(
            hdr,
            text="📤 EXPORT 4-SHEET EXCEL",
            command=self.export_excel,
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
            text="💾 SAVE SNAPSHOT",
            command=self.save_current_snapshot,
            fg_color="#2b210a",
            hover_color="#42320e",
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

        ctk.CTkLabel(flt, text="Year:", font=("Segoe UI", 11, "bold"), text_color=TEXT_SILVER).pack(side="left", padx=(12, 4), pady=8)
        ctk.CTkEntry(flt, textvariable=self.year_var, width=62, height=28, fg_color=BG_CARD, border_color=NEON_CYAN, text_color=TEXT_WHITE).pack(side="left", padx=(0, 8))

        ctk.CTkLabel(flt, text="Month:", font=("Segoe UI", 11, "bold"), text_color=TEXT_SILVER).pack(side="left", padx=(0, 4))
        ctk.CTkOptionMenu(
            flt, variable=self.month_var, values=MONTH_NAMES, width=76, height=28,
            fg_color=BG_CARD, button_color="#123044", text_color=NEON_CYAN,
        ).pack(side="left", padx=(0, 8))

        ctk.CTkLabel(flt, text="Dead (Days):", font=("Segoe UI", 11, "bold"), text_color=TEXT_SILVER).pack(side="left", padx=(0, 4))
        ctk.CTkEntry(flt, textvariable=self.non_moving_days_var, width=48, height=28, fg_color=BG_CARD, border_color=NEON_RED, text_color=TEXT_WHITE).pack(side="left", padx=(0, 8))

        ctk.CTkLabel(flt, text="Slow (<%):", font=("Segoe UI", 11, "bold"), text_color=TEXT_SILVER).pack(side="left", padx=(0, 4))
        ctk.CTkEntry(flt, textvariable=self.slow_pct_var, width=46, height=28, fg_color=BG_CARD, border_color=NEON_GOLD, text_color=TEXT_WHITE).pack(side="left", padx=(0, 8))

        ctk.CTkLabel(flt, text="Outlet:", font=("Segoe UI", 11, "bold"), text_color=TEXT_SILVER).pack(side="left", padx=(0, 4))
        self.outlet_menu = ctk.CTkOptionMenu(
            flt, variable=self.outlet_var, values=["ALL OUTLETS"], width=175, height=28,
            fg_color=BG_CARD, button_color="#123044", text_color=NEON_GOLD,
        )
        self.outlet_menu.pack(side="left", padx=(0, 10))

        ctk.CTkButton(
            flt,
            text="🔄 ANALYZE AGING",
            command=self.refresh_dashboard,
            fg_color="#0e2a3b",
            hover_color="#16425c",
            border_color=NEON_CYAN,
            border_width=1,
            text_color=NEON_CYAN,
            font=("Segoe UI", 11, "bold"),
            height=28,
            corner_radius=8,
        ).pack(side="left", padx=4)

        self.status_lbl = ctk.CTkLabel(flt, text="", font=("Segoe UI", 10, "bold"), text_color=NEON_GREEN)
        self.status_lbl.pack(side="right", padx=12)

        # KPI Cards Row
        kpi_row = ctk.CTkFrame(self, fg_color="transparent")
        kpi_row.pack(fill="x", padx=16, pady=(0, 8))
        for i in range(4):
            kpi_row.columnconfigure(i, weight=1)

        self.kpi_dead = self._make_kpi(kpi_row, 0, "NON-MOVING / DEAD (LKR)", "LKR 0.00", NEON_RED)
        self.kpi_slow = self._make_kpi(kpi_row, 1, "SLOW-MOVING < 20% (LKR)", "LKR 0.00", NEON_GOLD)
        self.kpi_items = self._make_kpi(kpi_row, 2, "FLAGGED ITEMS COUNT", "0 Items", NEON_CYAN)
        self.kpi_esc = self._make_kpi(kpi_row, 3, "NO ACTION (2+ MONTHS)", "0 Items", NEON_RED)

        # Main Split: Left Table | Right Trend Bar Chart
        main_split = ctk.CTkFrame(self, fg_color="transparent")
        main_split.pack(fill="both", expand=True, padx=16, pady=(0, 12))
        main_split.columnconfigure(0, weight=6)
        main_split.columnconfigure(1, weight=4)
        main_split.rowconfigure(0, weight=1)

        tbl_card = ctk.CTkFrame(main_split, fg_color=BG_CARD, border_color=BORDER_DIM, border_width=1, corner_radius=12)
        tbl_card.grid(row=0, column=0, sticky="nsew", padx=(0, 8))

        ctk.CTkLabel(
            tbl_card,
            text="ACTION PLAN — SLOW & NON-MOVING ITEMS (SALES-BASED AGING & ESCALATION)",
            font=("Segoe UI", 11, "bold"),
            text_color=NEON_GOLD,
        ).pack(anchor="w", padx=12, pady=(10, 4))

        style = ttk.Style()
        style.theme_use("clam")
        style.configure("SM.Treeview", background="#071118", foreground=TEXT_WHITE, fieldbackground="#071118", rowheight=25, font=("Segoe UI", 8))
        style.configure("SM.Treeview.Heading", background="#123044", foreground=NEON_CYAN, font=("Segoe UI", 8, "bold"))

        cols = ("Outlet", "Item", "Cat", "DaysIdle", "SellPct", "LockedLKR", "Status", "Escalation")
        self.tree = ttk.Treeview(tbl_card, columns=cols, show="headings", style="SM.Treeview")
        self.tree.tag_configure("dead", background="#2b0d14", foreground=NEON_RED)
        self.tree.tag_configure("slow", background="#261c09", foreground=NEON_GOLD)
        self.tree.tag_configure("watch", background="#102230", foreground=NEON_CYAN)
        self.tree.tag_configure("ok", background="#08241b", foreground=NEON_GREEN)

        hdr_cfg = {
            "Outlet": ("Outlet", 130, "w"),
            "Item": ("Item Name", 160, "w"),
            "Cat": ("Cat", 70, "center"),
            "DaysIdle": ("Idle(d)", 52, "center"),
            "SellPct": ("Sell%", 52, "center"),
            "LockedLKR": ("Locked LKR", 90, "e"),
            "Status": ("Status", 120, "center"),
            "Escalation": ("Action Status", 130, "center"),
        }
        for c, (txt, w, anc) in hdr_cfg.items():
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
        ctk.CTkLabel(card, text=title, font=("Segoe UI", 9, "bold"), text_color=TEXT_SILVER).pack(pady=(8, 2))
        lbl = ctk.CTkLabel(card, text=val, font=("Segoe UI", 17, "bold"), text_color=color)
        lbl.pack(pady=(0, 8))
        return lbl

    def _get_period_key(self):
        year = int(self.year_var.get().strip())
        m_idx = MONTH_NAMES.index(self.month_var.get()) + 1
        return f"{year}-{m_idx:02d}"

    def refresh_dashboard(self):
        try:
            year = int(self.year_var.get().strip())
            non_moving_days = max(1, int(self.non_moving_days_var.get().strip()))
            slow_pct = max(1.0, float(self.slow_pct_var.get().strip()))
        except ValueError:
            messagebox.showerror("Invalid Input", "Please enter valid numbers for Year, Dead Days, and Slow %.")
            return

        m_idx = MONTH_NAMES.index(self.month_var.get()) + 1
        period_key = f"{year}-{m_idx:02d}"
        # Report cutoff date = last day of selected month
        if m_idx == 12:
            cutoff_dt = pd.Timestamp(year=year, month=12, day=31)
        else:
            cutoff_dt = pd.Timestamp(year=year, month=m_idx + 1, day=1) - pd.Timedelta(days=1)

        selected_outlet = self.outlet_var.get()
        master_map = _load_master_product_map()
        om_df, tl_df = _load_transaction_data()
        hist_df = _load_history()

        if om_df.empty:
            self.status_lbl.configure(text="⚠ Transaction_Data.xlsx missing/empty", text_color=NEON_RED)
            return

        all_outlets = sorted(om_df["Outlet"].dropna().astype(str).str.strip().unique().tolist())
        self.outlet_menu.configure(values=["ALL OUTLETS"] + all_outlets)

        # Fallback cost map from Transaction_Logs
        tl_cost_map = {}
        if not tl_df.empty and "Item_Code" in tl_df.columns and "Unit_Cost_LKR" in tl_df.columns:
            tl_valid = tl_df[pd.to_numeric(tl_df["Unit_Cost_LKR"], errors="coerce").fillna(0) > 0].copy()
            tl_valid = tl_valid.drop_duplicates(subset=["Item_Code"], keep="last")
            for _, r in tl_valid.iterrows():
                tl_cost_map[str(r["Item_Code"]).strip().upper()] = {
                    "cost": float(r["Unit_Cost_LKR"]),
                    "name": str(r.get("Item_Name", "")).strip(),
                }

        work = om_df.copy()
        work["_dt"] = pd.to_datetime(work["Date"], errors="coerce")
        work = work[work["_dt"] <= cutoff_dt]
        if selected_outlet != "ALL OUTLETS":
            work = work[work["Outlet"].astype(str).str.strip() == selected_outlet]

        num_cols = ("Opening_Stock", "Store_Issues", "Transfer_In", "Transfer_Out", "Write_Off",
                    "BTL_Sales", "Shot_Sales", "Cocktail_Sales", "Physical_Closing")
        for c in num_cols:
            work[c] = pd.to_numeric(work[c], errors="coerce").fillna(0.0) if c in work.columns else 0.0

        work["Total_Sales_Qty"] = work["BTL_Sales"] + work["Shot_Sales"] + work["Cocktail_Sales"]

        # Map previous flagged months per (Outlet, Item_Code) for Escalation Detection
        prev_counts = {}
        if not hist_df.empty:
            prior_hist = hist_df[hist_df["Period"].astype(str) < period_key].copy()
            if not prior_hist.empty:
                for (o, ic), grp in prior_hist.groupby(["Outlet", "Item_Code"]):
                    prev_counts[(str(o).strip(), str(ic).strip().upper())] = grp["Period"].nunique()

        rows = []
        if not work.empty:
            work = work.sort_values("_dt")
            for (out, code), gdf in work.groupby(["Outlet", "Item_Code"]):
                out_s = str(out).strip()
                code_s = str(code).strip()
                code_k = code_s.upper()

                m = master_map.get(code_k, {})
                t = tl_cost_map.get(code_k, {})
                cost = float(m.get("cost") or t.get("cost") or 0.0)
                cat = str(m.get("category") or "MISC").upper()
                name = str(m.get("name") or t.get("name") or code_s)

                total_sold = float(gdf["Total_Sales_Qty"].sum())
                opening = float(gdf["Opening_Stock"].sum())
                issues = float(gdf["Store_Issues"].sum())
                trf_in = float(gdf["Transfer_In"].sum())
                trf_out = float(gdf["Transfer_Out"].sum())
                write_off = float(gdf["Write_Off"].sum())
                phys_closing = float(gdf["Physical_Closing"].iloc[-1])

                # Use Physical Closing if recorded (>0), else Theoretical Closing fallback
                theo_closing = max(0.0, opening + issues + trf_in - trf_out - write_off - total_sold)
                closing_qty = phys_closing if phys_closing > 0 else theo_closing

                if closing_qty == 0 and total_sold == 0:
                    continue

                sales_rows = gdf[gdf["Total_Sales_Qty"] > 0]
                if not sales_rows.empty:
                    last_sale_dt = sales_rows["_dt"].max()
                    days_idle = max(0, int((cutoff_dt - last_sale_dt).days))
                    last_sale_str = last_sale_dt.strftime("%Y-%m-%d")
                else:
                    days_idle = 999
                    last_sale_str = "NEVER SOLD"

                avail_stock = closing_qty + total_sold
                sell_through = (total_sold / avail_stock * 100.0) if avail_stock > 0 else 0.0
                locked_val = closing_qty * cost

                # Aging Bucket
                if days_idle <= 30:
                    bucket = "0-30 Days"
                elif days_idle <= 60:
                    bucket = "31-60 Days"
                elif days_idle <= 90:
                    bucket = "61-90 Days"
                else:
                    bucket = "90+ Days"

                # Classification & Recommended Action
                if days_idle > non_moving_days or (total_sold == 0 and closing_qty > 0):
                    status = "NON-MOVING (DEAD STOCK)"
                    action = "PROMO / HAPPY HOUR"
                    tag = "dead"
                elif sell_through < slow_pct or days_idle > 60:
                    status = "SLOW-MOVING (RISK)"
                    action = "TRANSFER TO HIGH-VOLUME OUTLET"
                    tag = "slow"
                elif days_idle > 30 or sell_through < 35.0:
                    status = "WATCH LIST"
                    action = "HOLD PURCHASING"
                    tag = "watch"
                else:
                    status = "ACTIVE / HEALTHY"
                    action = "NORMAL PAR"
                    tag = "ok"

                # Repeat-Offender Escalation Check
                prev_m = prev_counts.get((out_s, code_k), 0)
                if status in ("NON-MOVING (DEAD STOCK)", "SLOW-MOVING (RISK)"):
                    consec = prev_m + 1
                    if consec >= 3:
                        esc_status = f"🚨 ESCALATE GM ({consec} MO)"
                    elif consec == 2:
                        esc_status = "⚠ NO ACTION (2 MO)"
                    else:
                        esc_status = "NEW FLAG (1 MO)"
                else:
                    consec = 0
                    esc_status = "✓ RESOLVED / OK"

                rows.append({
                    "Outlet": out_s,
                    "Item_Code": code_s,
                    "Item_Name": name,
                    "Category": cat,
                    "Last_Sale_Date": last_sale_str,
                    "Days_Idle": days_idle if days_idle < 999 else 999,
                    "Aging_Bucket": bucket,
                    "Total_Sold_Qty": round(total_sold, 2),
                    "Closing_Qty": round(closing_qty, 2),
                    "Unit_Cost_LKR": round(cost, 2),
                    "Locked_Value_LKR": round(locked_val, 2),
                    "Sell_Through_Pct": round(sell_through, 1),
                    "Status": status,
                    "Recommended_Action": action,
                    "Flagged_Months": consec,
                    "Escalation_Status": esc_status,
                    "Tag": tag,
                })

        self.action_df = pd.DataFrame(rows)

        # Clear Treeview
        for item in self.tree.get_children():
            self.tree.delete(item)

        if self.action_df.empty:
            self.kpi_dead.configure(text="LKR 0.00")
            self.kpi_slow.configure(text="LKR 0.00")
            self.kpi_items.configure(text="0 Items")
            self.kpi_esc.configure(text="0 Items")
            self.status_lbl.configure(text=f"No stock/sales data up to {period_key}", text_color=NEON_GOLD)
            return

        # Sort by Escalation (highest months first), then Locked Value
        self.action_df = self.action_df.sort_values(
            ["Flagged_Months", "Locked_Value_LKR"], ascending=[False, False]
        )

        # Aging Bucket Summary
        bucket_order = ["0-30 Days", "31-60 Days", "61-90 Days", "90+ Days"]
        b_rows = []
        for b in bucket_order:
            sub = self.action_df[self.action_df["Aging_Bucket"] == b]
            b_rows.append({
                "Aging_Bucket": b,
                "Item_Count": int(len(sub)),
                "Locked_Value_LKR": float(sub["Locked_Value_LKR"].sum()),
            })
        self.bucket_df = pd.DataFrame(b_rows)

        # Outlet Breakdown
        o_rows = []
        for out_name, gdf in self.action_df.groupby("Outlet"):
            dead_v = float(gdf[gdf["Status"] == "NON-MOVING (DEAD STOCK)"]["Locked_Value_LKR"].sum())
            slow_v = float(gdf[gdf["Status"] == "SLOW-MOVING (RISK)"]["Locked_Value_LKR"].sum())
            no_act_2 = int(len(gdf[gdf["Flagged_Months"] == 2]))
            esc_3 = int(len(gdf[gdf["Flagged_Months"] >= 3]))
            o_rows.append({
                "Outlet": out_name,
                "Dead_Value_LKR": dead_v,
                "Slow_Value_LKR": slow_v,
                "Total_Flagged_LKR": dead_v + slow_v,
                "No_Action_2M": no_act_2,
                "Escalate_3M": esc_3,
                "Compliance": "🚨 NO ACTION" if esc_3 > 0 else ("⚠ PARTIAL" if no_act_2 > 0 else "✓ ON TRACK"),
            })
        self.outlet_df = pd.DataFrame(o_rows)

        # Monthly Trend Data (Combine History + Current Period Live)
        t_rows = []
        if not hist_df.empty:
            for per, gdf in hist_df[hist_df["Period"].astype(str) != period_key].groupby("Period"):
                t_rows.append({"Period": str(per), "Locked_Value_LKR": float(gdf["Locked_Value_LKR"].sum())})
        cur_flagged_val = float(
            self.action_df[self.action_df["Status"].isin(["NON-MOVING (DEAD STOCK)", "SLOW-MOVING (RISK)"])]["Locked_Value_LKR"].sum()
        )
        t_rows.append({"Period": period_key, "Locked_Value_LKR": cur_flagged_val})
        self.trend_df = pd.DataFrame(t_rows).sort_values("Period").tail(6)

        # Populate Treeview (top 300 rows for smooth UI)
        for _, r in self.action_df.head(300).iterrows():
            idle_txt = "90+" if r["Days_Idle"] >= 999 else str(int(r["Days_Idle"]))
            self.tree.insert(
                "", "end",
                values=(
                    r["Outlet"],
                    r["Item_Name"][:28],
                    r["Category"],
                    idle_txt,
                    f"{r['Sell_Through_Pct']:.1f}%",
                    f"{r['Locked_Value_LKR']:,.2f}",
                    r["Status"].replace(" (DEAD STOCK)", "").replace(" (RISK)", ""),
                    r["Escalation_Status"],
                ),
                tags=(r["Tag"],),
            )

        dead_total = float(self.action_df[self.action_df["Status"] == "NON-MOVING (DEAD STOCK)"]["Locked_Value_LKR"].sum())
        slow_total = float(self.action_df[self.action_df["Status"] == "SLOW-MOVING (RISK)"]["Locked_Value_LKR"].sum())
        flagged_cnt = int(len(self.action_df[self.action_df["Status"].isin(["NON-MOVING (DEAD STOCK)", "SLOW-MOVING (RISK)"])]))
        esc_cnt = int(len(self.action_df[self.action_df["Flagged_Months"] >= 2]))

        self.kpi_dead.configure(text=f"LKR {dead_total:,.2f}")
        self.kpi_slow.configure(text=f"LKR {slow_total:,.2f}")
        self.kpi_items.configure(text=f"{flagged_cnt} Items")
        self.kpi_esc.configure(text=f"{esc_cnt} Items")
        self.status_lbl.configure(text=f"Period: {period_key} | Master Linked: {len(master_map)}", text_color=NEON_GREEN)

        self._render_trend_chart()

    def _render_trend_chart(self):
        if not HAS_MPL or self.trend_df.empty:
            return
        if self.chart_canvas is not None:
            self.chart_canvas.get_tk_widget().destroy()

        fig = Figure(figsize=(4.8, 4.4), dpi=100, facecolor=BG_CARD)
        ax1 = fig.add_subplot(211)
        ax1.set_facecolor(BG_PANEL)
        ax1.bar(self.trend_df["Period"], self.trend_df["Locked_Value_LKR"], color="#ED7D31", width=0.55)
        ax1.set_title("Monthly Non/Slow-Moving Locked Value Trend (LKR)", color=TEXT_WHITE, fontsize=9, fontweight="bold")
        ax1.tick_params(colors=TEXT_SILVER, labelsize=8)
        ax1.grid(True, axis="y", color="#1e3a4c", linestyle="--", linewidth=0.5)

        ax2 = fig.add_subplot(212)
        ax2.set_facecolor(BG_PANEL)
        if not self.outlet_df.empty:
            short_names = [o.replace("0", "").replace(" HT ", " ").replace(" SERVICE", "") for o in self.outlet_df["Outlet"]]
            unres = self.outlet_df["No_Action_2M"] + self.outlet_df["Escalate_3M"]
            ax2.bar(short_names, unres, color=NEON_RED, width=0.55)
        ax2.set_title("Unresolved / No-Action Items by Outlet (2+ Months)", color=TEXT_WHITE, fontsize=9, fontweight="bold")
        ax2.tick_params(colors=TEXT_SILVER, labelsize=7)
        ax2.grid(True, axis="y", color="#1e3a4c", linestyle="--", linewidth=0.5)

        fig.tight_layout(pad=1.6)
        self.chart_canvas = FigureCanvasTkAgg(fig, master=self.chart_card)
        self.chart_canvas.draw()
        self.chart_canvas.get_tk_widget().pack(fill="both", expand=True, padx=6, pady=6)

    def save_current_snapshot(self):
        if self.action_df.empty:
            messagebox.showwarning("No Data", "Analyze data first before saving a snapshot.")
            return
        period_key = self._get_period_key()
        cnt = _save_snapshot(period_key, self.action_df)
        self.refresh_dashboard()
        messagebox.showinfo("Snapshot Saved", f"Saved {cnt} flagged items for {period_key} to:\n\n{HISTORY_FILE}")

    def export_excel(self):
        if self.action_df.empty:
            messagebox.showwarning("No Data", "No data available to export.")
            return

        period_key = self._get_period_key()
        _save_snapshot(period_key, self.action_df)  # Auto-save snapshot for trend tracking

        default_name = f"Slow_Non_Moving_Report_{self.month_var.get()}_{self.year_var.get()}.xlsx"
        save_path = filedialog.asksaveasfilename(
            title="Save Slow & Non-Moving Stock Report",
            initialdir=REPORTS_DIR,
            initialfile=default_name,
            defaultextension=".xlsx",
            filetypes=[("Excel Workbook", "*.xlsx")],
        )
        if not save_path:
            return

        wb = Workbook()
        navy_fill = PatternFill("solid", fgColor="0F2439")
        slate_fill = PatternFill("solid", fgColor="E2E8F0")
        section_fill = PatternFill("solid", fgColor="1F4E78")
        hdr_blue = PatternFill("solid", fgColor="9BC2E6")
        row_blue = PatternFill("solid", fgColor="E8F1FA")
        white_fill = PatternFill("solid", fgColor="FFFFFF")
        ok_fill = PatternFill("solid", fgColor="DCFCE7")
        warn_fill = PatternFill("solid", fgColor="FEF3C7")
        alert_fill = PatternFill("solid", fgColor="FEE2E2")

        thin = Border(
            left=Side(style="thin", color="94A3B8"), right=Side(style="thin", color="94A3B8"),
            top=Side(style="thin", color="94A3B8"), bottom=Side(style="thin", color="94A3B8"),
        )
        med_bottom = Border(
            left=Side(style="thin", color="475569"), right=Side(style="thin", color="475569"),
            top=Side(style="thin", color="475569"), bottom=Side(style="medium", color="0F2439"),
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
            c1.value, c1.font, c1.fill = title, f_title, navy_fill
            c1.alignment = Alignment(horizontal="center", vertical="center")
            ws.row_dimensions[1].height = 28

            ws.merge_cells(f"A2:{last_ltr}2")
            c2 = ws["A2"]
            c2.value, c2.font, c2.fill = subtitle, f_sub, slate_fill
            c2.alignment = Alignment(horizontal="center", vertical="center")
            ws.row_dimensions[2].height = 20

            ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
            ws.page_setup.paperSize = ws.PAPERSIZE_A4
            ws.sheet_properties.pageSetUpPr.fitToPage = True
            ws.page_setup.fitToWidth = 1
            ws.page_setup.fitToHeight = 0

        # SHEET 1: AGING SUMMARY
        ws1 = wb.active
        ws1.title = "Aging Summary"
        setup_banner(
            ws1, 6,
            f"SHANGRI-LA HAMBANTOTA — SLOW & NON-MOVING STOCK AGING SUMMARY ({period_key})",
            f"Non-Moving > {self.non_moving_days_var.get()} Days  |  Slow-Moving < {self.slow_pct_var.get()}% Sell-Through  |  Source: Master_Data.xlsx & Transaction_Data.xlsx",
        )
        for idx, w in enumerate([18, 14, 18, 18, 22, 20], start=1):
            ws1.column_dimensions[get_column_letter(idx)].width = w
        for rr in range(4, 18):
            ws1.row_dimensions[rr].height = 15

        ws1.merge_cells("A18:F18")
        sc1 = ws1["A18"]
        sc1.value = "  CONSOLIDATED AGING BUCKET BREAKDOWN (LOCKED CAPITAL LKR)"
        sc1.font, sc1.fill = f_sec, section_fill
        sc1.alignment = Alignment(horizontal="left", vertical="center")
        ws1.row_dimensions[18].height = 21

        for c_i, h in enumerate(["AGING BUCKET", "ITEM COUNT", "LOCKED VALUE (LKR)", "% OF TOTAL", "CLASSIFICATION", "RECOMMENDED ACTION"], start=1):
            c = ws1.cell(row=19, column=c_i, value=h)
            c.font, c.fill, c.border = f_hdr, hdr_blue, med_bottom
            c.alignment = Alignment(horizontal="center", vertical="center")
        ws1.row_dimensions[19].height = 26

        tot_val = float(self.bucket_df["Locked_Value_LKR"].sum()) or 1.0
        meta_b = {
            "0-30 Days": ("ACTIVE / HEALTHY", "NORMAL PAR", ok_fill, f_ok),
            "31-60 Days": ("WATCH LIST", "HOLD PURCHASING", warn_fill, f_warn),
            "61-90 Days": ("SLOW-MOVING RISK", "TRANSFER OUTLET", warn_fill, f_warn),
            "90+ Days": ("NON-MOVING / DEAD", "PROMO / HAPPY HOUR", alert_fill, f_alert),
        }
        r1 = 20
        for _, row in self.bucket_df.iterrows():
            cls_txt, act_txt, fl, fn = meta_b[row["Aging_Bucket"]]
            ws1.cell(row=r1, column=1, value=row["Aging_Bucket"]).font = f_bold
            ws1.cell(row=r1, column=2, value=int(row["Item_Count"])).alignment = Alignment(horizontal="center")
            cv = ws1.cell(row=r1, column=3, value=float(row["Locked_Value_LKR"]))
            cv.number_format = "#,##0.00"
            cp = ws1.cell(row=r1, column=4, value=float(row["Locked_Value_LKR"]) / tot_val)
            cp.number_format = "0.0%"
            ccl = ws1.cell(row=r1, column=5, value=cls_txt)
            ccl.fill, ccl.font, ccl.alignment = fl, fn, Alignment(horizontal="center")
            cac = ws1.cell(row=r1, column=6, value=act_txt)
            cac.alignment = Alignment(horizontal="center")
            for ci in range(1, 7):
                ws1.cell(row=r1, column=ci).border = thin
            ws1.row_dimensions[r1].height = 18
            r1 += 1

        _add_dark_bar_chart(
            ws1, "LOCKED CAPITAL BY AGING BUCKET (LKR)",
            cat_col=1, val_col=3, first_r=20, last_r=r1 - 1,
            start_r=4, end_r=17, start_c=0, end_c=6,
        )

        # SHEET 2: OUTLET BREAKDOWN
        ws2 = wb.create_sheet("Outlet Breakdown")
        setup_banner(
            ws2, 7,
            f"OUTLET-WISE SLOW & NON-MOVING EXPOSURE ({period_key})",
            "Locked Capital & Repeat-Offender Accountability Ranking by Outlet",
        )
        for idx, w in enumerate([26, 16, 16, 18, 14, 14, 16], start=1):
            ws2.column_dimensions[get_column_letter(idx)].width = w
        for rr in range(4, 18):
            ws2.row_dimensions[rr].height = 15

        hdrs2 = ["OUTLET", "NON-MOVING\n(LKR)", "SLOW-MOVING\n(LKR)", "TOTAL FLAGGED\n(LKR)", "NO ACTION\n(2 MO)", "ESCALATE GM\n(3+ MO)", "COMPLIANCE"]
        for c_i, h in enumerate(hdrs2, start=1):
            c = ws2.cell(row=19, column=c_i, value=h)
            c.font, c.fill, c.border = f_hdr, hdr_blue, med_bottom
            c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        ws2.row_dimensions[19].height = 28

        r2 = 20
        for _, row in self.outlet_df.sort_values("Total_Flagged_LKR", ascending=False).iterrows():
            ws2.cell(row=r2, column=1, value=row["Outlet"]).font = f_bold
            for ci, key in [(2, "Dead_Value_LKR"), (3, "Slow_Value_LKR"), (4, "Total_Flagged_LKR")]:
                cc = ws2.cell(row=r2, column=ci, value=float(row[key]))
                cc.number_format = "#,##0.00"
            ws2.cell(row=r2, column=5, value=int(row["No_Action_2M"])).alignment = Alignment(horizontal="center")
            ws2.cell(row=r2, column=6, value=int(row["Escalate_3M"])).alignment = Alignment(horizontal="center")
            cm = ws2.cell(row=r2, column=7, value=row["Compliance"])
            cm.alignment = Alignment(horizontal="center")
            cm.fill = alert_fill if "NO ACTION" in row["Compliance"] else (warn_fill if "PARTIAL" in row["Compliance"] else ok_fill)
            cm.font = f_alert if "NO ACTION" in row["Compliance"] else (f_warn if "PARTIAL" in row["Compliance"] else f_ok)
            for ci in range(1, 8):
                ws2.cell(row=r2, column=ci).border = thin
            ws2.row_dimensions[r2].height = 18
            r2 += 1

        _add_dark_bar_chart(
            ws2, "TOTAL FLAGGED (SLOW + NON-MOVING) VALUE BY OUTLET (LKR)",
            cat_col=1, val_col=4, first_r=20, last_r=r2 - 1,
            start_r=4, end_r=17, start_c=0, end_c=7,
            bar_color="C00000", line_color="7F0000",
        )

        # SHEET 3: ACTION LIST
        ws3 = wb.create_sheet("Action List")
        setup_banner(
            ws3, 12,
            f"ITEM-LEVEL ACTION PLAN & ESCALATION LIST ({period_key})",
            "Sorted by Escalation Severity (Consecutive Months Unresolved) & Locked Capital Value",
        )
        for idx, w in enumerate([24, 14, 28, 12, 12, 9, 10, 10, 14, 18, 22, 20], start=1):
            ws3.column_dimensions[get_column_letter(idx)].width = w

        hdrs3 = [
            "Outlet", "Item_Code", "Item_Name", "Category", "Last_Sale",
            "Days_Idle", "Sold_Qty", "Closing_Qty", "Locked_LKR",
            "Status", "Recommended_Action", "Escalation_Status",
        ]
        for c_i, h in enumerate(hdrs3, start=1):
            c = ws3.cell(row=4, column=c_i, value=h)
            c.font, c.fill, c.border = f_hdr, hdr_blue, med_bottom
            c.alignment = Alignment(horizontal="center", vertical="center")
        ws3.row_dimensions[4].height = 24

        r3 = 5
        for _, row in self.action_df.iterrows():
            vals = [
                row["Outlet"], row["Item_Code"], row["Item_Name"], row["Category"],
                row["Last_Sale_Date"], "90+" if row["Days_Idle"] >= 999 else int(row["Days_Idle"]),
                float(row["Total_Sold_Qty"]), float(row["Closing_Qty"]), float(row["Locked_Value_LKR"]),
                row["Status"], row["Recommended_Action"], row["Escalation_Status"],
            ]
            for ci, v in enumerate(vals, start=1):
                c = ws3.cell(row=r3, column=ci, value=v)
                c.font, c.border = f_reg, thin
                if ci == 9:
                    c.number_format = "#,##0.00"
                elif ci in (7, 8):
                    c.number_format = "0.00"
            ws3.row_dimensions[r3].height = 16
            r3 += 1

        # SHEET 4: TREND & ESCALATION (MANAGER ACCOUNTABILITY)
        ws4 = wb.create_sheet("Trend & Escalation")
        setup_banner(
            ws4, 8,
            f"MONTHLY TREND ANALYSIS & MANAGER ACCOUNTABILITY TRACKER ({period_key})",
            "Tracks whether Outlet Managers took action on prior Slow/Non-Moving flags (Auto-logged in Slow_Moving_History.xlsx)",
        )
        for idx, w in enumerate([16, 18, 2, 24, 14, 14, 16, 16], start=1):
            ws4.column_dimensions[get_column_letter(idx)].width = w
        for rr in range(4, 18):
            ws4.row_dimensions[rr].height = 15

        ws4.cell(row=19, column=1, value="PERIOD").font = f_hdr
        ws4.cell(row=19, column=2, value="FLAGGED LOCKED (LKR)").font = f_hdr
        for ci in (1, 2):
            ws4.cell(row=19, column=ci).fill = hdr_blue
            ws4.cell(row=19, column=ci).border = med_bottom
            ws4.cell(row=19, column=ci).alignment = Alignment(horizontal="center")

        rt = 20
        for _, row in self.trend_df.iterrows():
            ws4.cell(row=rt, column=1, value=row["Period"]).border = thin
            cv = ws4.cell(row=rt, column=2, value=float(row["Locked_Value_LKR"]))
            cv.number_format = "#,##0.00"
            cv.border = thin
            rt += 1

        _add_dark_bar_chart(
            ws4, "MONTHLY LOCKED VALUE TREND (ACTION IMPACT)",
            cat_col=1, val_col=2, first_r=20, last_r=rt - 1,
            start_r=4, end_r=17, start_c=0, end_c=3,
            bar_color="ED7D31", line_color="C55A11",
        )

        # Outlet Unresolved Table & Chart on Right
        for ci, h in [(4, "OUTLET"), (5, "NO ACTION 2M"), (6, "ESCALATE 3M+"), (7, "TOTAL UNRESOLVED")]:
            c = ws4.cell(row=19, column=ci, value=h)
            c.font, c.fill, c.border = f_hdr, hdr_blue, med_bottom
            c.alignment = Alignment(horizontal="center")

        ro = 20
        for _, row in self.outlet_df.iterrows():
            ws4.cell(row=ro, column=4, value=row["Outlet"]).border = thin
            ws4.cell(row=ro, column=5, value=int(row["No_Action_2M"])).border = thin
            ws4.cell(row=ro, column=6, value=int(row["Escalate_3M"])).border = thin
            ws4.cell(row=ro, column=7, value=f"=E{ro}+F{ro}").border = thin
            ro += 1

        _add_dark_bar_chart(
            ws4, "UNRESOLVED / NO-ACTION ITEMS BY OUTLET (RED FLAG)",
            cat_col=4, val_col=7, first_r=20, last_r=ro - 1,
            start_r=4, end_r=17, start_c=3, end_c=8,
            bar_color="C00000", line_color="7F0000", num_fmt="0",
        )

        wb.save(save_path)
        messagebox.showinfo("Exported", f"4-Sheet Slow & Non-Moving Report saved!\n\n{save_path}")