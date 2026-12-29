import os
import shutil
import json
import datetime
import pandas as pd
import customtkinter as ctk
from tkinter import messagebox

from inventory_summary_manager import load_movements_df, save_movements_df, MOVEMENT_DB_COLS

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
ARCHIVE_DIR = os.path.join(BASE_DIR, "Archive_DBR")
PERIOD_FILE = os.path.join(BASE_DIR, "active_period.json")
TRANSACTION_FILE = os.path.join(BASE_DIR, "Transaction_Data.xlsx")

# Luxury Neon Dark Palette
BG_DARK = "#060d13"
BG_CARD = "#0c1a24"
NEON_CYAN = "#00f0ff"
NEON_GREEN = "#06d6a0"
NEON_GOLD = "#ffb703"
NEON_RED = "#ef476f"
ELECTRIC_BLUE = "#38bdf8"
TEXT_WHITE = "#ffffff"
TEXT_SILVER = "#94a3b8"

MONTH_OPTIONS = [
    "01 - January",
    "02 - February",
    "03 - March",
    "04 - April",
    "05 - May",
    "06 - June",
    "07 - July",
    "08 - August",
    "09 - September",
    "10 - October",
    "11 - November",
    "12 - December",
]


def get_active_period() -> dict:
    """Returns currently active Financial Period {'year': 2026, 'month': 12}."""
    today = datetime.date.today()
    default_data = {"year": today.year, "month": today.month, "updated_at": today.strftime("%Y-%m-%d")}
    if os.path.exists(PERIOD_FILE):
        try:
            with open(PERIOD_FILE, "r", encoding="utf-8") as f:
                data = json.load(f)
                if "year" in data and "month" in data:
                    return data
        except Exception:
            pass
    return default_data


def set_active_period(year: int, month: int, user_tag: str = "Cost Controller"):
    data = {
        "year": int(year),
        "month": int(month),
        "period_key": f"{int(year)}-{int(month):02d}",
        "updated_at": datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "updated_by": user_tag,
    }
    with open(PERIOD_FILE, "w", encoding="utf-8") as f:
        json.dump(data, f, indent=2)


def get_next_month(year: int, month: int) -> tuple[int, int]:
    if month == 12:
        return year + 1, 1
    return year, month + 1


class FinancialPeriodChangeView(ctk.CTkFrame):
    """05. Financial Period Change — Month-End Archive & Fresh DBR Rollover."""

    def __init__(self, parent, user_info: dict = None, on_back=None):
        super().__init__(parent, fg_color=BG_DARK, corner_radius=0)
        self.pack(fill="both", expand=True, padx=26, pady=(10, 18))

        self.user_info = user_info or {}
        self.on_back = on_back
        self.active = get_active_period()

        self.build_ui()

    def build_ui(self):
        # Header
        top_bar = ctk.CTkFrame(self, fg_color=BG_CARD, border_color=NEON_CYAN, border_width=2, corner_radius=12)
        top_bar.pack(fill="x", pady=(0, 14))

        hdr_row = ctk.CTkFrame(top_bar, fg_color="transparent")
        hdr_row.pack(fill="x", padx=16, pady=12)

        if self.on_back:
            ctk.CTkButton(
                hdr_row,
                text="← BACK",
                command=self.on_back,
                fg_color="#122b3d",
                hover_color="#1b415c",
                border_color=NEON_CYAN,
                border_width=1,
                text_color=NEON_CYAN,
                font=("Segoe UI", 11, "bold"),
                width=95,
                height=34,
            ).pack(side="left", padx=(0, 12))

        ctk.CTkLabel(
            hdr_row,
            text="🗓️ 05. FINANCIAL PERIOD CHANGE  (MONTH-END ROLLOVER)",
            font=("Segoe UI", 18, "bold"),
            text_color=NEON_CYAN,
        ).pack(side="left")

        # Main Card
        card = ctk.CTkFrame(self, fg_color=BG_CARD, border_color=NEON_GOLD, border_width=2, corner_radius=14)
        card.pack(fill="both", expand=True, padx=10, pady=(0, 8))

        cur_y = int(self.active["year"])
        cur_m = int(self.active["month"])
        next_y, next_m = get_next_month(cur_y, cur_m)

        cur_name = f"{MONTH_OPTIONS[cur_m - 1]} {cur_y}"
        ctk.CTkLabel(
            card,
            text=f"ACTIVE FINANCIAL PERIOD:  {cur_name}",
            font=("Segoe UI", 22, "bold"),
            text_color=NEON_GREEN,
        ).pack(pady=(28, 6))

        ctk.CTkLabel(
            card,
            text="Use this on Month-End (30th / 31st) to archive the current month's DBR and start a fresh new month.",
            font=("Segoe UI", 13),
            text_color=TEXT_SILVER,
        ).pack(pady=(0, 22))

        # Target Next Month Picker Box
        pick_box = ctk.CTkFrame(card, fg_color="#071118", border_color="#1e3a4c", border_width=1, corner_radius=12)
        pick_box.pack(padx=80, pady=(0, 20), fill="x")

        p_row = ctk.CTkFrame(pick_box, fg_color="transparent")
        p_row.pack(pady=18)

        ctk.CTkLabel(p_row, text="Rollover To Year:", font=("Segoe UI", 13, "bold"), text_color=TEXT_SILVER).pack(side="left", padx=(0, 8))
        self.year_combo = ctk.CTkComboBox(
            p_row,
            values=[str(cur_y), str(cur_y + 1)],
            width=100,
            height=36,
            fg_color="#0c1a24",
            border_color=NEON_GOLD,
            button_color=NEON_GOLD,
            text_color=TEXT_WHITE,
            font=("Segoe UI", 13, "bold"),
        )
        self.year_combo.set(str(next_y))
        self.year_combo.pack(side="left", padx=(0, 20))

        ctk.CTkLabel(p_row, text="Next Month:", font=("Segoe UI", 13, "bold"), text_color=TEXT_SILVER).pack(side="left", padx=(0, 8))
        self.month_combo = ctk.CTkComboBox(
            p_row,
            values=MONTH_OPTIONS,
            width=185,
            height=36,
            fg_color="#0c1a24",
            border_color=NEON_GOLD,
            button_color=NEON_GOLD,
            text_color=TEXT_WHITE,
            font=("Segoe UI", 13, "bold"),
        )
        self.month_combo.set(MONTH_OPTIONS[next_m - 1])
        self.month_combo.pack(side="left")

        # Checklist Info
        info_box = ctk.CTkFrame(card, fg_color="#091620", border_color=NEON_RED, border_width=1, corner_radius=10)
        info_box.pack(padx=80, pady=(0, 24), fill="x")

        info_text = (
            "WHAT HAPPENS WHEN YOU CLICK ROLLOVER:\n"
            "  1.  Current Outlet_Movements & Transaction_Data.xlsx are safely backed up to Archive_DBR/\n"
            "  2.  Active DBR table is cleared fresh for the new month\n"
            "  3.  Active Financial Period is updated to the selected new month\n"
            "  4.  After this, go to '04. Monthly Open Stock Update' and upload last month's Closing Excel"
        )
        ctk.CTkLabel(
            info_box,
            text=info_text,
            font=("Segoe UI", 12, "bold"),
            text_color=NEON_GOLD,
            justify="left",
            anchor="w",
        ).pack(padx=18, pady=14, fill="x")

        # Rollover Button
        ctk.CTkButton(
            card,
            text="🔒 ARCHIVE CURRENT MONTH & START NEW MONTH",
            command=self.execute_rollover,
            fg_color="#2e1118",
            hover_color="#4a1925",
            border_color=NEON_RED,
            border_width=2,
            text_color=NEON_RED,
            font=("Segoe UI", 15, "bold"),
            height=48,
            width=420,
            corner_radius=10,
        ).pack(pady=(0, 22))

        self.status_lbl = ctk.CTkLabel(card, text="", font=("Segoe UI", 12, "bold"), text_color=NEON_GREEN)
        self.status_lbl.pack()

    def execute_rollover(self):
        cur_y = int(self.active["year"])
        cur_m = int(self.active["month"])
        cur_key = f"{cur_y}-{cur_m:02d}"

        new_y = int(self.year_combo.get().strip())
        new_m = int(self.month_combo.get().split("-")[0].strip())
        new_key = f"{new_y}-{new_m:02d}"

        if not messagebox.askyesno(
            "Confirm Month-End Rollover",
            f"Close & Archive Financial Month: {cur_key}\n"
            f"Start Fresh New Month: {new_key}\n\n"
            f"All current month data will be backed up to 'Archive_DBR/' before clearing the active DBR.\n"
            f"Do you want to proceed?",
        ):
            return

        os.makedirs(ARCHIVE_DIR, exist_ok=True)
        ts = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")

        # 1. Backup Transaction_Data.xlsx
        if os.path.exists(TRANSACTION_FILE):
            backup_tx = os.path.join(ARCHIVE_DIR, f"Transaction_Data_{cur_key}_{ts}.xlsx")
            shutil.copy2(TRANSACTION_FILE, backup_tx)

        # 2. Backup Outlet_Movements
        mov_df = load_movements_df()
        if not mov_df.empty:
            backup_mov = os.path.join(ARCHIVE_DIR, f"Outlet_Movements_{cur_key}_{ts}.xlsx")
            mov_df.to_excel(backup_mov, index=False)

        # 3. Clear active Outlet_Movements for the fresh new month
        empty_mov = pd.DataFrame(columns=mov_df.columns if not mov_df.empty else MOVEMENT_DB_COLS)
        save_movements_df(empty_mov)

        # 4. Update active_period.json
        user_tag = f"{self.user_info.get('full_name', 'Cost Controller')} ({self.user_info.get('emp_no', '')})"
        set_active_period(new_y, new_m, user_tag)
        self.active = get_active_period()

        self.status_lbl.configure(
            text=f"✅ Archived {cur_key} to Archive_DBR/  •  Active Month is now {new_key}"
        )
        messagebox.showinfo(
            "Month-End Rollover Complete",
            f"✅ Success!\n\n"
            f"• {cur_key} safely archived in 'Archive_DBR/' folder.\n"
            f"• Active DBR is now fresh for {new_key}.\n\n"
            f"Next Step: Open '04. Monthly Open Stock Update' and upload {cur_key}'s Closing Stock Excel!",
        )