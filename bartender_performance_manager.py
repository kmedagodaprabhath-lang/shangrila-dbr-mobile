import os
import shutil
import datetime
import pandas as pd
import customtkinter as ctk
from tkinter import filedialog, messagebox
from PIL import Image

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.drawing.image import Image as XLImage

# Paths
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
PROFILE_PHOTOS_DIR = os.path.join(BASE_DIR, "profile_photos")
REPORTS_DIR = os.path.join(BASE_DIR, "Performance_Reports")
os.makedirs(PROFILE_PHOTOS_DIR, exist_ok=True)
os.makedirs(REPORTS_DIR, exist_ok=True)

# Try to reuse project's existing loaders safely
try:
    from inventory_summary_manager import load_movements_df
except Exception:
    load_movements_df = None

# Luxury Neon Dark Palette
BG_DARK = "#060d13"
BG_CARD = "#0c1a24"
BG_PANEL = "#071118"
NEON_CYAN = "#00f0ff"
NEON_GREEN = "#06d6a0"
NEON_GOLD = "#ffb703"
NEON_RED = "#ef476f"
TEXT_WHITE = "#ffffff"
TEXT_SILVER = "#cbd5e1"
BORDER_DIM = "#1e3a4c"


def _find_col(df: pd.DataFrame, candidates: list):
    """Find first matching column name (case-insensitive)."""
    lower_map = {str(c).strip().lower(): c for c in df.columns}
    for cand in candidates:
        if cand.lower() in lower_map:
            return lower_map[cand.lower()]
    for col in df.columns:
        cl = str(col).strip().lower()
        for cand in candidates:
            if cand.lower() in cl:
                return col
    return None


def _load_source_dataframe() -> pd.DataFrame:
    """Loads movements/transactions data safely from existing manager or Excel file."""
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


def _load_users_dataframe() -> pd.DataFrame:
    """Loads user profile data if available so all created users appear (even with 0 entries)."""
    for fname in ["Users.xlsx", "User_Profiles.xlsx", "users.xlsx"]:
        fpath = os.path.join(BASE_DIR, fname)
        if os.path.exists(fpath):
            try:
                return pd.read_excel(fpath)
            except Exception:
                continue
    return pd.DataFrame()


def _get_profile_photo_path(user_key: str):
    """Returns existing photo path for a user key (emp_no or name)."""
    safe_key = "".join(c for c in str(user_key) if c.isalnum() or c in ("-", "_")).strip()
    for ext in [".png", ".jpg", ".jpeg", ".webp"]:
        p = os.path.join(PROFILE_PHOTOS_DIR, f"{safe_key}{ext}")
        if os.path.exists(p):
            return p
    return None


class BartenderPerformanceView(ctk.CTkFrame):
    def __init__(self, master, **kwargs):
        super().__init__(master, fg_color=BG_DARK, **kwargs)
        self.pack(fill="both", expand=True)

        today = datetime.date.today()
        first_day = today.replace(day=1)

        self.start_date_var = ctk.StringVar(value=first_day.strftime("%Y-%m-%d"))
        self.end_date_var = ctk.StringVar(value=today.strftime("%Y-%m-%d"))
        self.outlet_filter_var = ctk.StringVar(value="ALL OUTLETS")

        self.summary_df = pd.DataFrame()
        self.last_chart_path = None
        self.canvas_widget = None

        self._build_ui()
        self.refresh_dashboard()

    def _build_ui(self):
        # Top Title Bar
        header = ctk.CTkFrame(self, fg_color=BG_CARD, border_color=NEON_CYAN, border_width=1, corner_radius=12)
        header.pack(fill="x", padx=16, pady=(12, 8))

        ctk.CTkLabel(
            header,
            text="06. BARTENDER PERFORMANCE & DBR CONTRIBUTION DASHBOARD",
            font=("Segoe UI", 17, "bold"),
            text_color=NEON_CYAN,
        ).pack(side="left", padx=18, pady=10)

        ctk.CTkButton(
            header,
            text="📊  EXPORT MANAGEMENT REPORT (.xlsx)",
            command=self.export_management_report,
            fg_color="#133829",
            hover_color="#1e5941",
            border_color=NEON_GREEN,
            border_width=2,
            text_color=NEON_GREEN,
            font=("Segoe UI", 12, "bold"),
            height=34,
            corner_radius=8,
        ).pack(side="right", padx=16, pady=8)

        # Filter Strip
        flt = ctk.CTkFrame(self, fg_color=BG_PANEL, border_color=BORDER_DIM, border_width=1, corner_radius=10)
        flt.pack(fill="x", padx=16, pady=(0, 8))

        ctk.CTkLabel(flt, text="From Date:", font=("Segoe UI", 12, "bold"), text_color=TEXT_SILVER).pack(side="left", padx=(14, 6), pady=10)
        ctk.CTkEntry(flt, textvariable=self.start_date_var, width=120, height=30, fg_color=BG_CARD, border_color=NEON_CYAN, text_color=TEXT_WHITE).pack(side="left", padx=(0, 14))

        ctk.CTkLabel(flt, text="To Date:", font=("Segoe UI", 12, "bold"), text_color=TEXT_SILVER).pack(side="left", padx=(0, 6))
        ctk.CTkEntry(flt, textvariable=self.end_date_var, width=120, height=30, fg_color=BG_CARD, border_color=NEON_CYAN, text_color=TEXT_WHITE).pack(side="left", padx=(0, 14))

        ctk.CTkLabel(flt, text="Outlet:", font=("Segoe UI", 12, "bold"), text_color=TEXT_SILVER).pack(side="left", padx=(0, 6))
        self.outlet_menu = ctk.CTkOptionMenu(
            flt,
            variable=self.outlet_filter_var,
            values=["ALL OUTLETS"],
            width=180,
            height=30,
            fg_color=BG_CARD,
            button_color="#123044",
            text_color=NEON_CYAN,
        )
        self.outlet_menu.pack(side="left", padx=(0, 16))

        ctk.CTkButton(
            flt,
            text="🔄  APPLY & REFRESH",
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

        # KPI Strip
        kpi_row = ctk.CTkFrame(self, fg_color="transparent")
        kpi_row.pack(fill="x", padx=16, pady=(0, 8))

        self.kpi_period = self._make_kpi_card(kpi_row, "TOTAL DAYS", "0", NEON_CYAN)
        self.kpi_users = self._make_kpi_card(kpi_row, "ACTIVE BARTENDERS", "0", NEON_GREEN)
        self.kpi_entries = self._make_kpi_card(kpi_row, "TOTAL SALES ENTRIES", "0", NEON_GOLD)
        self.kpi_top = self._make_kpi_card(kpi_row, "TOP PERFORMER", "—", NEON_GREEN)

        # Main Split Area: Left (Chart) | Right (Bartender Photo Cards)
        body = ctk.CTkFrame(self, fg_color="transparent")
        body.pack(fill="both", expand=True, padx=16, pady=(0, 12))

        self.chart_frame = ctk.CTkFrame(body, fg_color=BG_CARD, border_color=BORDER_DIM, border_width=1, corner_radius=12)
        self.chart_frame.pack(side="left", fill="both", expand=True, padx=(0, 8))

        ctk.CTkLabel(
            self.chart_frame,
            text="EXECUTIVE CONTRIBUTION CHART  (Compliance % vs. Entry Share %)",
            font=("Segoe UI", 12, "bold"),
            text_color=NEON_GOLD,
        ).pack(anchor="w", padx=14, pady=(10, 2))

        self.chart_container = ctk.CTkFrame(self.chart_frame, fg_color=BG_CARD)
        self.chart_container.pack(fill="both", expand=True, padx=8, pady=(0, 8))

        # Right Scrollable Cards
        cards_outer = ctk.CTkFrame(body, fg_color=BG_CARD, border_color=BORDER_DIM, border_width=1, corner_radius=12, width=390)
        cards_outer.pack(side="right", fill="y", padx=(8, 0))
        cards_outer.pack_propagate(False)

        ctk.CTkLabel(
            cards_outer,
            text="BARTENDER PROFILES & PHOTO UPLOAD",
            font=("Segoe UI", 12, "bold"),
            text_color=NEON_CYAN,
        ).pack(anchor="w", padx=14, pady=(10, 4))

        self.cards_scroll = ctk.CTkScrollableFrame(cards_outer, fg_color="transparent")
        self.cards_scroll.pack(fill="both", expand=True, padx=6, pady=(0, 8))

    def _make_kpi_card(self, parent, title: str, value: str, color: str):
        card = ctk.CTkFrame(parent, fg_color=BG_CARD, border_color=color, border_width=1, corner_radius=10)
        card.pack(side="left", fill="x", expand=True, padx=4)
        ctk.CTkLabel(card, text=title, font=("Segoe UI", 10, "bold"), text_color=TEXT_SILVER).pack(pady=(8, 0))
        lbl = ctk.CTkLabel(card, text=value, font=("Segoe UI", 16, "bold"), text_color=color)
        lbl.pack(pady=(0, 8))
        return lbl

    def _upload_photo_for_user(self, user_key: str, display_name: str):
        path = filedialog.askopenfilename(
            title=f"Select Profile Photo for {display_name}",
            filetypes=[("Image Files", "*.png *.jpg *.jpeg *.webp")],
        )
        if not path:
            return
        safe_key = "".join(c for c in str(user_key) if c.isalnum() or c in ("-", "_")).strip()
        ext = os.path.splitext(path)[1].lower()
        dest = os.path.join(PROFILE_PHOTOS_DIR, f"{safe_key}{ext}")
        # Remove old extensions if present
        for old_ext in [".png", ".jpg", ".jpeg", ".webp"]:
            old_p = os.path.join(PROFILE_PHOTOS_DIR, f"{safe_key}{old_ext}")
            if os.path.exists(old_p) and old_p != dest:
                try:
                    os.remove(old_p)
                except Exception:
                    pass
        shutil.copy(path, dest)
        messagebox.showinfo("Photo Updated", f"Profile photo saved for {display_name}!")
        self.refresh_dashboard()

    def refresh_dashboard(self):
        # Parse Dates
        try:
            start_dt = datetime.datetime.strptime(self.start_date_var.get().strip(), "%Y-%m-%d").date()
            end_dt = datetime.datetime.strptime(self.end_date_var.get().strip(), "%Y-%m-%d").date()
        except ValueError:
            messagebox.showerror("Invalid Date", "Please use YYYY-MM-DD format.")
            return

        if end_dt < start_dt:
            messagebox.showerror("Invalid Range", "End Date must be on or after Start Date.")
            return

        total_days = (end_dt - start_dt).days + 1
        df = _load_source_dataframe()
        users_df = _load_users_dataframe()

        # Detect columns dynamically
        user_col = _find_col(df, ["updated_by", "user", "bartender", "emp_name", "username", "created_by", "emp_no"]) if not df.empty else None
        date_col = _find_col(df, ["date", "txn_date", "entry_date", "updated_date", "timestamp"]) if not df.empty else None
        outlet_col = _find_col(df, ["outlet", "outlet_name", "bar"]) if not df.empty else None
        sales_col = _find_col(df, ["sales", "total_sales", "sale_qty", "qty_sold"]) if not df.empty else None

        # Update outlet dropdown values
        outlets = ["ALL OUTLETS"]
        if not df.empty and outlet_col:
            unique_outlets = sorted({str(x).strip() for x in df[outlet_col].dropna().unique() if str(x).strip()})
            outlets.extend(unique_outlets)
        self.outlet_menu.configure(values=outlets)

        selected_outlet = self.outlet_filter_var.get()
        if selected_outlet not in outlets:
            selected_outlet = "ALL OUTLETS"
            self.outlet_filter_var.set("ALL OUTLETS")

        # Filter DataFrame
        work_df = df.copy()
        if not work_df.empty and date_col:
            work_df["_dt"] = pd.to_datetime(work_df[date_col], errors="coerce").dt.date
            work_df = work_df[(work_df["_dt"] >= start_dt) & (work_df["_dt"] <= end_dt)]

        if not work_df.empty and outlet_col and selected_outlet != "ALL OUTLETS":
            work_df = work_df[work_df[outlet_col].astype(str).str.strip() == selected_outlet]

        # Prioritize Sales records (> 0) if sales column exists
        if not work_df.empty and sales_col:
            sales_vals = pd.to_numeric(work_df[sales_col], errors="coerce").fillna(0)
            sales_df = work_df[sales_vals > 0]
            if not sales_df.empty:
                work_df = sales_df

        # Build Performance Summary Table
        rows = []
        known_users = set()

        if not work_df.empty and user_col:
            total_entries_all = len(work_df)
            for u, grp in work_df.groupby(work_df[user_col].astype(str).str.strip()):
                if not u or u.lower() == "nan":
                    continue
                known_users.add(u)
                days_done = grp["_dt"].nunique() if "_dt" in grp.columns else 0
                entries = len(grp)
                sales_total = pd.to_numeric(grp[sales_col], errors="coerce").fillna(0).sum() if sales_col else entries
                outlet_list = ", ".join(sorted(set(grp[outlet_col].astype(str).str.strip()))) if outlet_col else "All"

                comp_pct = min(100.0, (days_done / total_days) * 100.0) if total_days > 0 else 0.0
                share_pct = (entries / total_entries_all) * 100.0 if total_entries_all > 0 else 0.0

                rows.append({
                    "Bartender": u,
                    "Outlet(s)": outlet_list,
                    "Days Updated": days_done,
                    "Total Days": total_days,
                    "Sales Entries": entries,
                    "Sales Qty/Val": round(float(sales_total), 2),
                    "Compliance %": round(comp_pct, 1),
                    "Entry Share %": round(share_pct, 1),
                })

        # Include users from User Profile file even if they have 0 entries yet
        if not users_df.empty:
            uname_col = _find_col(users_df, ["username", "name", "emp_name", "full_name", "emp_no"])
            if uname_col:
                for u in users_df[uname_col].dropna().astype(str).str.strip().unique():
                    if u and u not in known_users:
                        rows.append({
                            "Bartender": u,
                            "Outlet(s)": "—",
                            "Days Updated": 0,
                            "Total Days": total_days,
                            "Sales Entries": 0,
                            "Sales Qty/Val": 0.0,
                            "Compliance %": 0.0,
                            "Entry Share %": 0.0,
                        })

        self.summary_df = pd.DataFrame(rows)
        if not self.summary_df.empty:
            self.summary_df = self.summary_df.sort_values(by=["Compliance %", "Entry Share %"], ascending=False).reset_index(drop=True)

        # Update KPIs
        self.kpi_period.configure(text=f"{total_days} Day(s)")
        self.kpi_users.configure(text=str(len(self.summary_df)))
        total_ent = int(self.summary_df["Sales Entries"].sum()) if not self.summary_df.empty else 0
        self.kpi_entries.configure(text=str(total_ent))
        top_name = self.summary_df.iloc[0]["Bartender"] if not self.summary_df.empty else "—"
        self.kpi_top.configure(text=top_name)

        self._render_chart()
        self._render_profile_cards()

    def _render_chart(self):
        for w in self.chart_container.winfo_children():
            w.destroy()

        fig, ax = plt.subplots(figsize=(6.8, 4.4), dpi=100)
        fig.patch.set_facecolor(BG_CARD)
        ax.set_facecolor("#071118")

        if self.summary_df.empty:
            ax.text(0.5, 0.5, "No Sales / DBR Records Found for Selected Period", color=TEXT_SILVER, ha="center", va="center", fontsize=11)
            ax.set_xticks([])
            ax.set_yticks([])
        else:
            names = self.summary_df["Bartender"].tolist()[::-1]
            comp = self.summary_df["Compliance %"].tolist()[::-1]
            share = self.summary_df["Entry Share %"].tolist()[::-1]

            y = range(len(names))
            h = 0.36

            b1 = ax.barh([i + h / 2 for i in y], comp, height=h, color=NEON_CYAN, label="Daily Compliance %")
            b2 = ax.barh([i - h / 2 for i in y], share, height=h, color=NEON_GOLD, label="Sales Entry Share %")

            ax.set_yticks(list(y))
            ax.set_yticklabels(names, color=TEXT_WHITE, fontsize=10, fontweight="bold")
            ax.set_xlim(0, 118)
            ax.set_xlabel("Percentage (%)", color=TEXT_SILVER, fontsize=10)
            ax.tick_params(axis="x", colors=TEXT_SILVER)
            ax.grid(axis="x", color="#1e3a4c", linestyle="--", linewidth=0.6, alpha=0.7)

            for bar in b1:
                w = bar.get_width()
                ax.text(w + 1.5, bar.get_y() + bar.get_height() / 2, f"{w:.1f}%", va="center", color=NEON_CYAN, fontsize=8, fontweight="bold")
            for bar in b2:
                w = bar.get_width()
                ax.text(w + 1.5, bar.get_y() + bar.get_height() / 2, f"{w:.1f}%", va="center", color=NEON_GOLD, fontsize=8, fontweight="bold")

            ax.legend(loc="lower right", facecolor=BG_CARD, edgecolor=BORDER_DIM, labelcolor=TEXT_WHITE, fontsize=9)
            for spine in ax.spines.values():
                spine.set_color(BORDER_DIM)

        plt.tight_layout()
        self.last_chart_path = os.path.join(REPORTS_DIR, "latest_bartender_chart.png")
        fig.savefig(self.last_chart_path, facecolor=fig.get_facecolor(), dpi=150)

        canvas = FigureCanvasTkAgg(fig, master=self.chart_container)
        canvas.draw()
        canvas.get_tk_widget().pack(fill="both", expand=True)
        plt.close(fig)

    def _render_profile_cards(self):
        for w in self.cards_scroll.winfo_children():
            w.destroy()

        if self.summary_df.empty:
            ctk.CTkLabel(
                self.cards_scroll,
                text="No bartender profiles found for this filter.",
                font=("Segoe UI", 12),
                text_color=TEXT_SILVER,
            ).pack(pady=30)
            return

        for _, row in self.summary_df.iterrows():
            name = row["Bartender"]
            comp = row["Compliance %"]
            share = row["Entry Share %"]
            accent = NEON_GREEN if comp >= 80 else (NEON_GOLD if comp >= 50 else NEON_RED)

            card = ctk.CTkFrame(self.cards_scroll, fg_color=BG_PANEL, border_color=accent, border_width=1, corner_radius=10)
            card.pack(fill="x", padx=4, pady=5)

            # Photo Box
            photo_path = _get_profile_photo_path(name)
            if photo_path:
                try:
                    pil_img = Image.open(photo_path)
                    ctk_img = ctk.CTkImage(light_image=pil_img, dark_image=pil_img, size=(60, 60))
                    img_lbl = ctk.CTkLabel(card, image=ctk_img, text="")
                    img_lbl.image = ctk_img
                    img_lbl.pack(side="left", padx=10, pady=10)
                except Exception:
                    ctk.CTkLabel(card, text="👤", font=("Segoe UI", 28), width=60).pack(side="left", padx=10, pady=10)
            else:
                ctk.CTkLabel(card, text="👤", font=("Segoe UI", 28), width=60, text_color=TEXT_SILVER).pack(side="left", padx=10, pady=10)

            info = ctk.CTkFrame(card, fg_color="transparent")
            info.pack(side="left", fill="both", expand=True, pady=8, padx=(0, 8))

            ctk.CTkLabel(info, text=name, font=("Segoe UI", 13, "bold"), text_color=TEXT_WHITE, anchor="w").pack(fill="x")
            ctk.CTkLabel(info, text=f"Outlet: {row['Outlet(s)']}", font=("Segoe UI", 10), text_color=TEXT_SILVER, anchor="w").pack(fill="x")
            ctk.CTkLabel(
                info,
                text=f"Compliance: {comp:.1f}%  •  Share: {share:.1f}%",
                font=("Segoe UI", 11, "bold"),
                text_color=accent,
                anchor="w",
            ).pack(fill="x", pady=(2, 4))

            ctk.CTkButton(
                info,
                text="📷 Upload / Change Photo",
                command=lambda u=name: self._upload_photo_for_user(u, u),
                height=24,
                font=("Segoe UI", 10, "bold"),
                fg_color="#123044",
                hover_color="#1c4c6b",
                text_color=NEON_CYAN,
                corner_radius=6,
            ).pack(anchor="w")

    def export_management_report(self):
        if self.summary_df.empty:
            messagebox.showwarning("No Data", "No performance data available to export for the selected period.")
            return

        default_name = f"Bartender_Performance_{self.start_date_var.get()}_to_{self.end_date_var.get()}.xlsx"
        save_path = filedialog.asksaveasfilename(
            title="Save Management Performance Report",
            initialdir=REPORTS_DIR,
            initialfile=default_name,
            defaultextension=".xlsx",
            filetypes=[("Excel Workbook", "*.xlsx")],
        )
        if not save_path:
            return

        wb = Workbook()
        ws = wb.active
        ws.title = "Performance Summary"

        # Title Banner
        ws.merge_cells("A1:H1")
        ws["A1"] = "SHANGRI-LA HAMBANTOTA — BARTENDER DBR PERFORMANCE REPORT"
        ws["A1"].font = Font(size=14, bold=True, color="FFFFFF")
        ws["A1"].fill = PatternFill("solid", fgColor="0C1A24")
        ws["A1"].alignment = Alignment(horizontal="center", vertical="center")
        ws.row_dimensions[1].height = 28

        ws.merge_cells("A2:H2")
        ws["A2"] = f"Period: {self.start_date_var.get()} to {self.end_date_var.get()}   |   Outlet Filter: {self.outlet_filter_var.get()}"
        ws["A2"].font = Font(size=11, bold=True, color="00F0FF")
        ws["A2"].fill = PatternFill("solid", fgColor="071118")
        ws["A2"].alignment = Alignment(horizontal="center", vertical="center")
        ws.row_dimensions[2].height = 22

        # Headers
        headers = list(self.summary_df.columns)
        for col_idx, h in enumerate(headers, start=1):
            cell = ws.cell(row=4, column=col_idx, value=h)
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = PatternFill("solid", fgColor="123044")
            cell.alignment = Alignment(horizontal="center")

        # Data Rows
        for r_idx, row in self.summary_df.iterrows():
            for c_idx, h in enumerate(headers, start=1):
                cell = ws.cell(row=5 + r_idx, column=c_idx, value=row[h])
                cell.alignment = Alignment(horizontal="center")

        # Auto column width
        for col_idx, h in enumerate(headers, start=1):
            ws.column_dimensions[chr(64 + col_idx)].width = max(16, len(str(h)) + 4)

        # Embed Chart Image below table
        if self.last_chart_path and os.path.exists(self.last_chart_path):
            img = XLImage(self.last_chart_path)
            img.width = 680
            img.height = 420
            ws.add_image(img, f"A{7 + len(self.summary_df)}")

        wb.save(save_path)
        messagebox.showinfo("Report Exported", f"Executive report saved successfully!\n\n{save_path}")