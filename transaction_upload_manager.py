import os
import calendar
import datetime
import pandas as pd
import customtkinter as ctk
from tkinter import ttk, messagebox
from product_manager import load_products_df
from inventory_summary_manager import load_movements_df, save_movements_df
from excel_manager import get_outlets
from dbr_control_guard import (
    filter_soh_positive_items,
    validate_negative_transaction,
    validate_outlier_alert,
    validate_mandatory_closing,
)

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
TRANSACTION_FILE = os.path.join(BASE_DIR, "Transaction_Data.xlsx")
TX_LOG_SHEET = "Transaction_Logs"
TRANSFER_QUEUE_SHEET = "Outlet_Transfers"

# Luxury Neon Dark Palette
BG_DARK = "#060d13"
BG_CARD = "#0c1a24"
NEON_CYAN = "#00f0ff"
NEON_GREEN = "#06d6a0"
NEON_GOLD = "#ffb703"
NEON_RED = "#ef476f"
ELECTRIC_BLUE = "#38bdf8"
NEON_PURPLE = "#c084fc"
NEON_PINK = "#f472b6"
TEXT_WHITE = "#ffffff"
TEXT_SILVER = "#94a3b8"

TX_LOG_COLS = [
    "Tx_ID",
    "Date",
    "Outlet",
    "Tx_Type",
    "Item_Code",
    "Item_Name",
    "UOM",
    "Qty_UOM",
    "Unit_Cost_LKR",
    "Total_Value_LKR",
    "Entered_By",
    "Booked_Timestamp",
]

TRANSFER_COLS = [
    "Voucher_No",
    "Date",
    "From_Outlet",
    "To_Outlet",
    "Item_Code",
    "Item_Name",
    "UOM",
    "Capacity_ML",
    "Full_Units",
    "Loose_ML",
    "Total_UOM",
    "Unit_Cost_LKR",
    "Total_Value_LKR",
    "Status",
    "Dispatched_By",
    "Accepted_By",
    "Timestamp",
]


def _write_transaction_sheets(updated_sheets: dict[str, pd.DataFrame]):
    """Safely updates specific sheets in Transaction_Data.xlsx while preserving all others."""
    all_sheets = {}
    if os.path.exists(TRANSACTION_FILE):
        try:
            xl = pd.ExcelFile(TRANSACTION_FILE)
            for s in xl.sheet_names:
                all_sheets[s] = pd.read_excel(TRANSACTION_FILE, sheet_name=s, dtype=str).fillna("")
        except Exception:
            pass

    for s_name, s_df in updated_sheets.items():
        all_sheets[s_name] = s_df

    with pd.ExcelWriter(TRANSACTION_FILE, engine="openpyxl") as writer:
        for s_name, s_df in all_sheets.items():
            s_df.to_excel(writer, sheet_name=s_name, index=False)


def append_transaction_logs(records: list[dict]):
    existing_df = pd.DataFrame(columns=TX_LOG_COLS)
    if os.path.exists(TRANSACTION_FILE):
        try:
            xl = pd.ExcelFile(TRANSACTION_FILE)
            if TX_LOG_SHEET in xl.sheet_names:
                existing_df = pd.read_excel(TRANSACTION_FILE, sheet_name=TX_LOG_SHEET, dtype=str).fillna("")
        except Exception:
            pass
    new_df = pd.DataFrame(records)
    combined = pd.concat([existing_df, new_df], ignore_index=True)
    _write_transaction_sheets({TX_LOG_SHEET: combined})


def load_transfers_df() -> pd.DataFrame:
    if os.path.exists(TRANSACTION_FILE):
        try:
            xl = pd.ExcelFile(TRANSACTION_FILE)
            if TRANSFER_QUEUE_SHEET in xl.sheet_names:
                df = pd.read_excel(TRANSACTION_FILE, sheet_name=TRANSFER_QUEUE_SHEET, dtype=str).fillna("")
                for c in TRANSFER_COLS:
                    if c not in df.columns:
                        df[c] = ""
                return df[TRANSFER_COLS]
        except Exception:
            pass
    return pd.DataFrame(columns=TRANSFER_COLS)


def save_transfers_df(df: pd.DataFrame):
    _write_transaction_sheets({TRANSFER_QUEUE_SHEET: df})


def update_movement_column(date_str: str, outlet_name: str, item_code: str, col_name: str, delta_qty: float, user_tag: str):
    """Adds/subtracts delta_qty on a specific movement column in Outlet_Movements."""
    mov_df = load_movements_df()
    mask = (
        (mov_df["Date"] == date_str)
        & (mov_df["Outlet"] == outlet_name)
        & (mov_df["Item_Code"] == item_code)
    )
    if mask.any():
        r_idx = mov_df.index[mask][0]
        try:
            prev_val = float(mov_df.loc[r_idx, col_name] or 0)
        except ValueError:
            prev_val = 0.0
        new_val = max(0.0, round(prev_val + delta_qty, 2))
        mov_df.loc[r_idx, col_name] = f"{new_val:.2f}"
        mov_df.loc[r_idx, "Updated_By"] = user_tag
    else:
        init_val = max(0.0, round(delta_qty, 2))
        row_data = {
            "Date": date_str,
            "Outlet": outlet_name,
            "Item_Code": item_code,
            "Opening_Stock": "0.00",
            "Store_Issues": "0.00",
            "Transfer_In": "0.00",
            "Transfer_Out": "0.00",
            "Write_Off": "0.00",
            "BTL_Sales": "0.00",
            "Shot_Sales": "0.00",
            "Cocktail_Sales": "0.00",
            "Physical_Closing": "0.00",
            "Updated_By": user_tag,
        }
        row_data[col_name] = f"{init_val:.2f}"
        mov_df = pd.concat([mov_df, pd.DataFrame([row_data])], ignore_index=True)
    save_movements_df(mov_df)


def get_outlet_soh_map(outlet_name: str) -> dict[str, float]:
    """Calculates current Stock On Hand (SOH) per Item_Code for a given outlet."""
    mov_df = load_movements_df()
    if mov_df.empty:
        return {}
    sub = mov_df[mov_df["Outlet"].astype(str).str.strip() == str(outlet_name).strip()].copy()
    if sub.empty:
        return {}

    num_cols = (
        "Opening_Stock", "Store_Issues", "Transfer_In", "Transfer_Out",
        "Write_Off", "BTL_Sales", "Shot_Sales", "Cocktail_Sales",
    )
    for c in num_cols:
        sub[c] = pd.to_numeric(sub[c], errors="coerce").fillna(0.0) if c in sub.columns else 0.0

    soh_map = {}
    for code, gdf in sub.groupby("Item_Code"):
        code_k = str(code).strip().upper()
        soh = (
            gdf["Opening_Stock"].sum()
            + gdf["Store_Issues"].sum()
            + gdf["Transfer_In"].sum()
            - gdf["Transfer_Out"].sum()
            - gdf["Write_Off"].sum()
            - gdf["BTL_Sales"].sum()
            - gdf["Shot_Sales"].sum()
            - gdf["Cocktail_Sales"].sum()
        )
        soh_map[code_k] = round(max(0.0, float(soh)), 4)
    return soh_map


def bind_keyboard_search_navigation(search_entry, tree_widget, on_enter_callback):
    """Clean Up/Down arrow navigation from Power Search into Treeview + Enter to pick item & focus Qty."""
    inner_entry = getattr(search_entry, "_entry", search_entry)

    def _move_in_tree(delta: int):
        children = tree_widget.get_children()
        if not children:
            return "break"
        sel = tree_widget.selection()
        if not sel:
            target = children[0] if delta > 0 else children[-1]
        else:
            try:
                idx = children.index(sel[0])
            except ValueError:
                idx = -1
            new_idx = max(0, min(len(children) - 1, idx + delta))
            target = children[new_idx]

        tree_widget.selection_set(target)
        tree_widget.focus(target)
        tree_widget.see(target)
        return "break"

    def _confirm_selection(event=None):
        children = tree_widget.get_children()
        if not children:
            return "break"
        if not tree_widget.selection():
            first = children[0]
            tree_widget.selection_set(first)
            tree_widget.focus(first)
            tree_widget.see(first)
        tree_widget.after(10, lambda: on_enter_callback(None))
        return "break"

    def _global_arrow_handler(event):
        if event.keysym in ("Down", "Up", "KP_Down", "KP_Up"):
            try:
                if not tree_widget.winfo_exists() or not tree_widget.winfo_ismapped():
                    return None
            except Exception:
                return None

            focused = event.widget
            if focused in (inner_entry, search_entry, tree_widget):
                delta = 1 if "Down" in event.keysym else -1
                return _move_in_tree(delta)
        return None

    top = tree_widget.winfo_toplevel()
    top.bind_all("<KeyPress-Down>", _global_arrow_handler, add="+")
    top.bind_all("<KeyPress-Up>", _global_arrow_handler, add="+")
    top.bind_all("<KP_Down>", _global_arrow_handler, add="+")
    top.bind_all("<KP_Up>", _global_arrow_handler, add="+")

    inner_entry.bind("<Return>", _confirm_selection)
    inner_entry.bind("<KP_Enter>", _confirm_selection)
    tree_widget.bind("<Return>", _confirm_selection)
    tree_widget.bind("<KP_Enter>", _confirm_selection)
    tree_widget.bind("<Double-1>", _confirm_selection)
    tree_widget.bind("<ButtonRelease-1>", lambda e: on_enter_callback(None))
    tree_widget.bind("<Escape>", lambda e: (inner_entry.focus_set(), "break")[1])


class NoBackDatePickerDialog(ctk.CTkToplevel):
    """Interactive Calendar Date Picker that strictly blocks/voids any back-date before today."""

    def __init__(self, parent, current_date: datetime.date, on_select):
        super().__init__(parent)
        self.title("Select Transaction Date (Back-Dates Blocked)")
        self.geometry("340x360")
        self.configure(fg_color=BG_CARD)
        self.resizable(False, False)
        self.transient(parent)
        self.grab_set()

        self.today = datetime.date.today()
        base_date = current_date if current_date else self.today
        self.selected_date = max(base_date, self.today)
        self.view_year = self.selected_date.year
        self.view_month = self.selected_date.month
        self.on_select = on_select

        nav = ctk.CTkFrame(self, fg_color="#091620", corner_radius=8)
        nav.pack(fill="x", padx=14, pady=(14, 6))

        ctk.CTkButton(
            nav,
            text="◀",
            width=36,
            height=30,
            command=self.prev_month,
            fg_color="#122b3d",
            hover_color="#1b415c",
            text_color=NEON_CYAN,
            font=("Segoe UI", 12, "bold"),
        ).pack(side="left", padx=6, pady=6)

        self.month_lbl = ctk.CTkLabel(
            nav,
            text="",
            font=("Segoe UI", 14, "bold"),
            text_color=NEON_GOLD,
        )
        self.month_lbl.pack(side="left", expand=True)

        ctk.CTkButton(
            nav,
            text="▶",
            width=36,
            height=30,
            command=self.next_month,
            fg_color="#122b3d",
            hover_color="#1b415c",
            text_color=NEON_CYAN,
            font=("Segoe UI", 12, "bold"),
        ).pack(side="right", padx=6, pady=6)

        ctk.CTkLabel(
            self,
            text=f"🔒 Back-dates before {self.today.strftime('%Y-%m-%d')} are locked",
            font=("Segoe UI", 11, "bold"),
            text_color=NEON_RED,
        ).pack(pady=(0, 6))

        self.cal_grid = ctk.CTkFrame(self, fg_color="#071118", border_color="#1e3a4c", border_width=1, corner_radius=10)
        self.cal_grid.pack(fill="both", expand=True, padx=14, pady=(0, 14))

        self.render_calendar()

    def prev_month(self):
        if self.view_year == self.today.year and self.view_month <= self.today.month:
            return
        if self.view_month == 1:
            self.view_month = 12
            self.view_year -= 1
        else:
            self.view_month -= 1
        self.render_calendar()

    def next_month(self):
        if self.view_month == 12:
            self.view_month = 1
            self.view_year += 1
        else:
            self.view_month += 1
        self.render_calendar()

    def render_calendar(self):
        for w in self.cal_grid.winfo_children():
            w.destroy()

        month_name = calendar.month_name[self.view_month]
        self.month_lbl.configure(text=f"{month_name} {self.view_year}")

        days_hdr = ["Mon", "Tue", "Wed", "Thu", "Fri", "Sat", "Sun"]
        for c, d_name in enumerate(days_hdr):
            self.cal_grid.grid_columnconfigure(c, weight=1)
            ctk.CTkLabel(
                self.cal_grid,
                text=d_name,
                font=("Segoe UI", 11, "bold"),
                text_color=NEON_CYAN,
            ).grid(row=0, column=c, pady=(6, 4))

        month_matrix = calendar.monthcalendar(self.view_year, self.view_month)
        for r_idx, week in enumerate(month_matrix, start=1):
            self.cal_grid.grid_rowconfigure(r_idx, weight=1)
            for c_idx, day_num in enumerate(week):
                if day_num == 0:
                    continue
                cell_date = datetime.date(self.view_year, self.view_month, day_num)
                is_past = cell_date < self.today
                is_today = cell_date == self.today

                if is_past:
                    btn = ctk.CTkButton(
                        self.cal_grid,
                        text=str(day_num),
                        width=34,
                        height=30,
                        state="disabled",
                        fg_color="#0b131a",
                        text_color="#3b4c59",
                        font=("Segoe UI", 11),
                    )
                else:
                    btn = ctk.CTkButton(
                        self.cal_grid,
                        text=str(day_num),
                        width=34,
                        height=30,
                        command=lambda d=cell_date: self.pick_date(d),
                        fg_color="#133829" if is_today else "#102638",
                        hover_color="#1c543d",
                        border_color=NEON_GREEN if is_today else "#1e3a4c",
                        border_width=1,
                        text_color=NEON_GREEN if is_today else TEXT_WHITE,
                        font=("Segoe UI", 11, "bold"),
                    )
                btn.grid(row=r_idx, column=c_idx, padx=2, pady=2)

    def pick_date(self, picked: datetime.date):
        if picked < self.today:
            messagebox.showerror("Back-Date Blocked", "Back-dated transactions are strictly prohibited!")
            return
        self.on_select(picked)
        self.destroy()


# =============================================================================
# 01. FROM BEVERAGE STORE (FULL SEALED UOM ONLY)
# =============================================================================
class FromBeverageStoreView(ctk.CTkFrame):
    """01. From Beverage Store — Full-UOM Entry with Power Search, Staging Basket & Compulsory No-Backdate Picker."""

    def __init__(self, parent, outlet_name: str, user_info: dict = None, on_back=None):
        super().__init__(parent, fg_color=BG_DARK, corner_radius=0)
        self.pack(fill="both", expand=True, padx=16, pady=(2, 8))

        self.outlet_name = outlet_name
        self.user_info = user_info or {}
        self.on_back = on_back

        self.selected_date: datetime.date | None = None
        self.date_confirmed: bool = False
        self.products_list: list[dict] = []
        self.selected_product: dict | None = None
        self.staged_items: list[dict] = []

        self.load_active_products()
        self.build_ui()

    def load_active_products(self):
        df = load_products_df()
        if not df.empty and "Status" in df.columns:
            df = df[df["Status"] != "Inactive"].copy()
        records = []
        for _, r in df.iterrows():
            try:
                cost = float(str(r.get("Unit_Cost_LKR", "0")).replace(",", "") or 0)
            except ValueError:
                cost = 0.0
            records.append({
                "code": str(r.get("Item_Code", "")).strip().upper(),
                "type": str(r.get("Category", "")).strip(),
                "name": str(r.get("Item_Name", "")).strip(),
                "uom": str(r.get("UOM", "BTL")).strip() or "BTL",
                "cost": cost,
            })
        self.products_list = records

    def build_ui(self):
        top_bar = ctk.CTkFrame(self, fg_color=BG_CARD, border_color=NEON_CYAN, border_width=2, corner_radius=10)
        top_bar.pack(fill="x", pady=(0, 6))

        hdr_row = ctk.CTkFrame(top_bar, fg_color="transparent")
        hdr_row.pack(fill="x", padx=12, pady=7)

        if self.on_back:
            ctk.CTkButton(
                hdr_row,
                text="← TX MENU",
                command=self.on_back,
                fg_color="#122b3d",
                hover_color="#1b415c",
                border_color=NEON_CYAN,
                border_width=1,
                text_color=NEON_CYAN,
                font=("Segoe UI", 11, "bold"),
                width=105,
                height=34,
            ).pack(side="left", padx=(0, 10))

        ctk.CTkLabel(
            hdr_row,
            text=f"📦 01. FROM BEVERAGE STORE ({self.outlet_name})",
            font=("Segoe UI", 15, "bold"),
            text_color=NEON_CYAN,
        ).pack(side="left")

        ctk.CTkButton(
            hdr_row,
            text="✅ BOOK TRANSACTIONS",
            command=self.book_transactions,
            fg_color="#133829",
            hover_color="#1e5941",
            border_color=NEON_GREEN,
            border_width=2,
            text_color=NEON_GREEN,
            font=("Segoe UI", 13, "bold"),
            width=210,
            height=36,
            corner_radius=8,
        ).pack(side="right", padx=(10, 0))

        date_box = ctk.CTkFrame(hdr_row, fg_color="#071118", border_color=NEON_RED, border_width=1, corner_radius=8)
        date_box.pack(side="right")
        self.date_box = date_box

        ctk.CTkLabel(date_box, text="📅 DATE *:", font=("Segoe UI", 11, "bold"), text_color=NEON_GOLD).pack(side="left", padx=(8, 4), pady=4)

        self.date_display = ctk.CTkEntry(
            date_box,
            width=108,
            height=28,
            fg_color="#0c1a24",
            border_color=NEON_RED,
            text_color=NEON_RED,
            font=("Segoe UI", 11, "bold"),
            justify="center",
        )
        self.date_display.insert(0, "SELECT DATE")
        self.date_display.configure(state="readonly")
        self.date_display.pack(side="left", padx=(0, 4), pady=4)

        ctk.CTkButton(
            date_box,
            text="PICK",
            command=self.open_date_picker,
            fg_color="#2b210a",
            hover_color="#473610",
            border_color=NEON_GOLD,
            border_width=1,
            text_color=NEON_GOLD,
            font=("Segoe UI", 11, "bold"),
            width=58,
            height=28,
        ).pack(side="left", padx=(0, 6), pady=4)

        entry_card = ctk.CTkFrame(self, fg_color=BG_CARD, border_color="#1e3a4c", border_width=1, corner_radius=10)
        entry_card.pack(fill="x", pady=(0, 6))

        entry_grid = ctk.CTkFrame(entry_card, fg_color="transparent")
        entry_grid.pack(fill="x", padx=10, pady=7)
        entry_grid.grid_columnconfigure(0, weight=3)
        entry_grid.grid_columnconfigure(1, weight=2)

        left_search = ctk.CTkFrame(entry_grid, fg_color="#071118", border_color="#1e3a4c", border_width=1, corner_radius=8)
        left_search.grid(row=0, column=0, sticky="nsew", padx=(0, 8))

        s_bar = ctk.CTkFrame(left_search, fg_color="transparent")
        s_bar.pack(fill="x", padx=8, pady=(6, 3))

        ctk.CTkLabel(s_bar, text="⚡ POWER SEARCH:", font=("Segoe UI", 11, "bold"), text_color=NEON_CYAN).pack(side="left", padx=(0, 6))

        self.item_search_entry = ctk.CTkEntry(
            s_bar,
            placeholder_text="Search Product Code, Name, or Category...",
            fg_color="#0c1a24",
            border_color=NEON_CYAN,
            text_color=TEXT_WHITE,
            height=28,
            font=("Segoe UI", 11),
        )
        self.item_search_entry.pack(side="left", fill="x", expand=True)
        self.item_search_entry.bind("<KeyRelease>", self.filter_product_list)

        style = ttk.Style()
        style.theme_use("default")
        style.configure("StoreSearch.Treeview", background="#071118", foreground="#ffffff", rowheight=23, fieldbackground="#071118", borderwidth=0, font=("Segoe UI", 10))
        style.configure("StoreSearch.Treeview.Heading", background="#102638", foreground=NEON_CYAN, font=("Segoe UI", 10, "bold"))
        style.map("StoreSearch.Treeview", background=[("selected", "#006d8f")])

        sr_wrap = ctk.CTkFrame(left_search, fg_color="transparent", height=96)
        sr_wrap.pack(fill="x", padx=8, pady=(2, 6))
        sr_wrap.pack_propagate(False)

        sr_scroll = ttk.Scrollbar(sr_wrap, orient="vertical")
        self.search_tree = ttk.Treeview(
            sr_wrap,
            columns=("Code", "Type", "Name", "UOM", "Cost"),
            show="headings",
            style="StoreSearch.Treeview",
            yscrollcommand=sr_scroll.set,
            selectmode="browse",
        )
        sr_scroll.config(command=self.search_tree.yview)
        sr_scroll.pack(side="right", fill="y")
        self.search_tree.pack(side="left", fill="both", expand=True)

        for cid, htxt, w, al in [
            ("Code", "Product Code", 90, "center"),
            ("Type", "Type", 80, "w"),
            ("Name", "Product Name", 220, "w"),
            ("UOM", "UOM", 50, "center"),
            ("Cost", "Unit Cost", 80, "e"),
        ]:
            self.search_tree.heading(cid, text=htxt)
            self.search_tree.column(cid, width=w, anchor=al)

        bind_keyboard_search_navigation(self.item_search_entry, self.search_tree, self.on_product_picked)
        self.filter_product_list()

        right_input = ctk.CTkFrame(entry_grid, fg_color="#071118", border_color=NEON_GREEN, border_width=1, corner_radius=8)
        right_input.grid(row=0, column=1, sticky="nsew")

        ctk.CTkLabel(right_input, text="SELECTED ITEM (FULL SEALED UOM ONLY)", font=("Segoe UI", 11, "bold"), text_color=NEON_GREEN).pack(anchor="w", padx=10, pady=(6, 2))

        self.picked_info_lbl = ctk.CTkLabel(
            right_input,
            text="← Search + ↓/↑ + Enter (or Click an item)",
            font=("Segoe UI", 11, "bold"),
            text_color=NEON_GOLD,
            wraplength=350,
            justify="left",
        )
        self.picked_info_lbl.pack(anchor="w", padx=10, pady=(0, 6))

        qty_row = ctk.CTkFrame(right_input, fg_color="transparent")
        qty_row.pack(fill="x", padx=10, pady=(0, 8))

        uom_col = ctk.CTkFrame(qty_row, fg_color="transparent")
        uom_col.pack(side="left", padx=(0, 10))
        ctk.CTkLabel(uom_col, text="Default UOM:", font=("Segoe UI", 10, "bold"), text_color=TEXT_SILVER).pack(anchor="w")
        self.uom_display = ctk.CTkEntry(uom_col, width=75, height=34, fg_color="#0c1a24", border_color="#2a485c", text_color=NEON_CYAN, font=("Segoe UI", 12, "bold"), justify="center")
        self.uom_display.insert(0, "BTL")
        self.uom_display.configure(state="readonly")
        self.uom_display.pack(pady=(2, 0))

        q_col = ctk.CTkFrame(qty_row, fg_color="transparent")
        q_col.pack(side="left", padx=(0, 10))
        ctk.CTkLabel(q_col, text="Issue Qty (Full):", font=("Segoe UI", 10, "bold"), text_color=TEXT_SILVER).pack(anchor="w")
        self.qty_entry = ctk.CTkEntry(q_col, placeholder_text="e.g. 6", width=110, height=34, fg_color="#0c1a24", border_color=NEON_GREEN, border_width=2, text_color=TEXT_WHITE, font=("Segoe UI", 13, "bold"), justify="right")
        self.qty_entry.pack(pady=(2, 0))
        self.qty_entry.bind("<Return>", lambda e: self.add_to_staging_list())
        self.qty_entry.bind("<Escape>", lambda e: (self.item_search_entry.focus_set(), "break")[1])

        btn_col = ctk.CTkFrame(qty_row, fg_color="transparent")
        btn_col.pack(side="left", fill="x", expand=True)
        ctk.CTkLabel(btn_col, text=" ", font=("Segoe UI", 10)).pack()
        ctk.CTkButton(
            btn_col,
            text="➕ ADD TO LIST",
            command=self.add_to_staging_list,
            fg_color="#133829",
            hover_color="#1c543d",
            border_color=NEON_GREEN,
            border_width=2,
            text_color=NEON_GREEN,
            font=("Segoe UI", 12, "bold"),
            height=34,
        ).pack(fill="x", pady=(2, 0))

        stage_card = ctk.CTkFrame(self, fg_color=BG_CARD, border_color=NEON_GOLD, border_width=2, corner_radius=10)
        stage_card.pack(fill="both", expand=True)

        stage_hdr = ctk.CTkFrame(stage_card, fg_color="transparent")
        stage_hdr.pack(fill="x", padx=12, pady=(6, 3))

        ctk.CTkLabel(stage_hdr, text="📋 SELECTED ITEMS CROSS-CHECK LIST (VERIFY BEFORE BOOKING)", font=("Segoe UI", 13, "bold"), text_color=NEON_GOLD).pack(side="left")
        ctk.CTkButton(
            stage_hdr,
            text="🗑 REMOVE ROW",
            command=self.remove_staged_row,
            fg_color="#2e1118",
            hover_color="#4a1925",
            border_color=NEON_RED,
            border_width=1,
            text_color=NEON_RED,
            font=("Segoe UI", 10, "bold"),
            width=120,
            height=26,
        ).pack(side="right")

        st_wrap = ctk.CTkFrame(stage_card, fg_color="transparent")
        st_wrap.pack(fill="both", expand=True, padx=12, pady=(2, 4))

        st_scroll = ttk.Scrollbar(st_wrap, orient="vertical")
        stage_cols = ("Date", "Code", "Type", "Name", "UOM", "Qty", "Unit_Cost", "Total_LKR")
        self.stage_tree = ttk.Treeview(st_wrap, columns=stage_cols, show="headings", style="StoreSearch.Treeview", yscrollcommand=st_scroll.set, selectmode="browse")
        st_scroll.config(command=self.stage_tree.yview)
        st_scroll.pack(side="right", fill="y")
        self.stage_tree.pack(side="left", fill="both", expand=True)

        s_headers = {
            "Date": ("Date", 90, "center"),
            "Code": ("Product Code", 105, "center"),
            "Type": ("Type", 95, "w"),
            "Name": ("Product Name", 260, "w"),
            "UOM": ("UOM", 60, "center"),
            "Qty": ("Issue Qty", 85, "e"),
            "Unit_Cost": ("Unit Cost (LKR)", 110, "e"),
            "Total_LKR": ("Total Value (LKR)", 125, "e"),
        }
        for col_k, (h_txt, w, al) in s_headers.items():
            self.stage_tree.heading(col_k, text=h_txt)
            self.stage_tree.column(col_k, width=w, anchor=al)

        footer = ctk.CTkFrame(stage_card, fg_color="#091620", corner_radius=8, height=40)
        footer.pack(fill="x", padx=12, pady=(2, 8))
        footer.pack_propagate(False)

        self.stage_summary_lbl = ctk.CTkLabel(
            footer,
            text="ITEMS IN LIST: 0   |   TOTAL UNITS: 0.00   |   TOTAL COST VALUE: 0.00 LKR",
            font=("Segoe UI", 12, "bold"),
            text_color=NEON_CYAN,
        )
        self.stage_summary_lbl.pack(side="left", padx=12)

    def open_date_picker(self):
        NoBackDatePickerDialog(self, self.selected_date, self.on_date_picked)

    def on_date_picked(self, new_date: datetime.date):
        if new_date < datetime.date.today():
            messagebox.showerror("Back-Date Blocked", "Cannot select a date earlier than today!")
            return
        self.selected_date = new_date
        self.date_confirmed = True
        self.date_box.configure(border_color=NEON_GREEN)
        self.date_display.configure(state="normal", text_color=NEON_GREEN, border_color=NEON_GREEN)
        self.date_display.delete(0, "end")
        self.date_display.insert(0, self.selected_date.strftime("%Y-%m-%d"))
        self.date_display.configure(state="readonly")
        for item in self.staged_items:
            item["date"] = self.selected_date.strftime("%Y-%m-%d")
        self.refresh_staging_table()

    def filter_product_list(self, event=None):
        if event and event.keysym in ("Up", "Down", "KP_Up", "KP_Down", "Return", "KP_Enter", "Left", "Right", "Tab", "Escape"):
            return
        for i in self.search_tree.get_children():
            self.search_tree.delete(i)
        q = self.item_search_entry.get().strip().lower()
        for prod in self.products_list:
            blob = f"{prod['code']} {prod['type']} {prod['name']}".lower()
            if q and q not in blob:
                continue
            self.search_tree.insert("", "end", values=(prod["code"], prod["type"], prod["name"], prod["uom"], f"{prod['cost']:,.2f}"))

    def on_product_picked(self, event):
        sel = self.search_tree.selection()
        if not sel:
            return
        code = self.search_tree.item(sel[0], "values")[0]
        for prod in self.products_list:
            if prod["code"] == code:
                self.selected_product = prod
                break
        if self.selected_product:
            self.picked_info_lbl.configure(
                text=f"✔ {self.selected_product['code']} — {self.selected_product['name']} ({self.selected_product['type']}) | Cost: {self.selected_product['cost']:,.2f}"
            )
            self.uom_display.configure(state="normal")
            self.uom_display.delete(0, "end")
            self.uom_display.insert(0, self.selected_product["uom"])
            self.uom_display.configure(state="readonly")
            self.qty_entry.delete(0, "end")
            self.qty_entry.focus_set()

    def add_to_staging_list(self):
        if not self.selected_product:
            messagebox.showwarning("Select Product", "Please search and select a product first.")
            return
        raw_qty = self.qty_entry.get().strip().replace(",", "")
        try:
            qty_val = float(raw_qty)
        except ValueError:
            messagebox.showerror("Invalid Quantity", "Please enter a valid numeric quantity.")
            return
        if qty_val <= 0:
            messagebox.showwarning("Invalid Quantity", "Quantity must be greater than 0.")
            return
        if not qty_val.is_integer():
            messagebox.showwarning("Full Units Only", "Beverage Store only issues full sealed units (whole numbers like 1, 2, 6, 12).")
            return

        qty_int = int(qty_val)
        if not validate_outlier_alert(
            self.selected_product["name"],
            qty_int,
            current_soh=0.0,
            tx_type="STORE ISSUE",
            max_normal_qty=12.0,
        ):
            return

        date_str = self.selected_date.strftime("%Y-%m-%d") if self.date_confirmed and self.selected_date else "PENDING"
        code = self.selected_product["code"]

        merged = False
        for existing in self.staged_items:
            if existing["code"] == code:
                existing["qty"] += qty_int
                existing["total_val"] = round(existing["qty"] * existing["cost"], 2)
                merged = True
                break
        if not merged:
            self.staged_items.append({
                "date": date_str,
                "code": code,
                "type": self.selected_product["type"],
                "name": self.selected_product["name"],
                "uom": self.selected_product["uom"],
                "qty": qty_int,
                "cost": self.selected_product["cost"],
                "total_val": round(qty_int * self.selected_product["cost"], 2),
            })
        self.refresh_staging_table()
        self.qty_entry.delete(0, "end")
        self.item_search_entry.focus_set()

    def remove_staged_row(self):
        sel = self.stage_tree.selection()
        if not sel:
            return
        idx = self.stage_tree.index(sel[0])
        if 0 <= idx < len(self.staged_items):
            self.staged_items.pop(idx)
            self.refresh_staging_table()

    def refresh_staging_table(self):
        for i in self.stage_tree.get_children():
            self.stage_tree.delete(i)
        tot_units = 0
        tot_lkr = 0.0
        for item in self.staged_items:
            self.stage_tree.insert("", "end", values=(
                item["date"], item["code"], item["type"], item["name"], item["uom"],
                f"{item['qty']:.2f}", f"{item['cost']:,.2f}", f"{item['total_val']:,.2f}",
            ))
            tot_units += item["qty"]
            tot_lkr += item["total_val"]
        self.stage_summary_lbl.configure(
            text=f"ITEMS IN LIST: {len(self.staged_items)}   |   TOTAL UNITS: {tot_units:.2f}   |   TOTAL COST VALUE: {tot_lkr:,.2f} LKR"
        )

    def book_transactions(self):
        if not self.date_confirmed or self.selected_date is None:
            messagebox.showwarning("Date Required", "⚠️ Transaction Date is compulsory!\nPlease click 'PICK' and select a valid date before booking.")
            return
        if not self.staged_items:
            messagebox.showwarning("Empty List", "Add at least one item to the cross-check list before booking.")
            return
        if self.selected_date < datetime.date.today():
            messagebox.showerror("Back-Date Voided", "Back-dated transactions are strictly blocked!")
            return

        date_str = self.selected_date.strftime("%Y-%m-%d")
        tot_lkr = sum(x["total_val"] for x in self.staged_items)
        if not messagebox.askyesno(
            "Confirm Store Issue Booking",
            f"Book {len(self.staged_items)} Store Issue item(s) for {self.outlet_name} on {date_str}?\nTotal Cost: {tot_lkr:,.2f} LKR",
        ):
            return

        user_tag = f"{self.user_info.get('full_name', 'Bartender')} ({self.user_info.get('emp_no', '')})"
        now_ts = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        log_records = []

        for idx, item in enumerate(self.staged_items, start=1):
            update_movement_column(date_str, self.outlet_name, item["code"], "Store_Issues", float(item["qty"]), user_tag)
            log_records.append({
                "Tx_ID": f"STR-{datetime.datetime.now().strftime('%Y%m%d%H%M%S')}-{idx}",
                "Date": date_str,
                "Outlet": self.outlet_name,
                "Tx_Type": "01. From Beverage Store",
                "Item_Code": item["code"],
                "Item_Name": item["name"],
                "UOM": item["uom"],
                "Qty_UOM": f"{item['qty']:.2f}",
                "Unit_Cost_LKR": f"{item['cost']:.2f}",
                "Total_Value_LKR": f"{item['total_val']:.2f}",
                "Entered_By": user_tag,
                "Booked_Timestamp": now_ts,
            })

        append_transaction_logs(log_records)
        self.staged_items.clear()
        self.refresh_staging_table()
        messagebox.showinfo("Booked Successfully", f"✅ Store Issues booked successfully for {date_str}!")


# =============================================================================
# 02. FROM OUTLET TRANSFER IN (PENDING INBOX ACCEPT + MANUAL DUAL-BOX)
# =============================================================================
class FromOutletTransferInView(ctk.CTkFrame):
    """02. From Outlet Transfer In — One-Click Accept Pending Vouchers + Manual Dual-Box Entry."""

    def __init__(self, parent, outlet_name: str, user_info: dict = None, on_back=None):
        super().__init__(parent, fg_color=BG_DARK, corner_radius=0)
        self.pack(fill="both", expand=True, padx=16, pady=(2, 8))

        self.outlet_name = outlet_name
        self.user_info = user_info or {}
        self.on_back = on_back

        self.selected_date: datetime.date = datetime.date.today()
        self.products_list: list[dict] = []
        self.selected_product: dict | None = None
        self.other_outlets = [o for o in get_outlets() if o != self.outlet_name]

        self.load_active_products()
        self.build_ui()
        self.refresh_pending_inbox()

    def load_active_products(self):
        df = load_products_df()
        if not df.empty and "Status" in df.columns:
            df = df[df["Status"] != "Inactive"].copy()
        records = []
        for _, r in df.iterrows():
            try:
                cost = float(str(r.get("Unit_Cost_LKR", "0")).replace(",", "") or 0)
            except ValueError:
                cost = 0.0
            try:
                cap = float(str(r.get("Capacity_ML", "750")).replace(",", "") or 750)
                if cap <= 0:
                    cap = 750.0
            except ValueError:
                cap = 750.0
            records.append({
                "code": str(r.get("Item_Code", "")).strip().upper(),
                "type": str(r.get("Category", "")).strip(),
                "name": str(r.get("Item_Name", "")).strip(),
                "uom": str(r.get("UOM", "BTL")).strip() or "BTL",
                "cap_ml": cap,
                "cost": cost,
            })
        self.products_list = records

    def build_ui(self):
        top_bar = ctk.CTkFrame(self, fg_color=BG_CARD, border_color=NEON_GREEN, border_width=2, corner_radius=10)
        top_bar.pack(fill="x", pady=(0, 6))

        hdr_row = ctk.CTkFrame(top_bar, fg_color="transparent")
        hdr_row.pack(fill="x", padx=12, pady=7)

        if self.on_back:
            ctk.CTkButton(
                hdr_row,
                text="← TX MENU",
                command=self.on_back,
                fg_color="#122b3d",
                hover_color="#1b415c",
                border_color=NEON_CYAN,
                border_width=1,
                text_color=NEON_CYAN,
                font=("Segoe UI", 11, "bold"),
                width=100,
                height=34,
            ).pack(side="left", padx=(0, 10))

        ctk.CTkLabel(
            hdr_row,
            text=f"📥 02. FROM OUTLET TRANSFER IN  ({self.outlet_name})",
            font=("Segoe UI", 15, "bold"),
            text_color=NEON_GREEN,
        ).pack(side="left")

        ctk.CTkButton(
            hdr_row,
            text="🔄 REFRESH INBOX",
            command=self.refresh_pending_inbox,
            fg_color="#0e2a38",
            hover_color="#164257",
            border_color=NEON_CYAN,
            border_width=1,
            text_color=NEON_CYAN,
            font=("Segoe UI", 11, "bold"),
            width=145,
            height=34,
        ).pack(side="right")

        inbox_card = ctk.CTkFrame(self, fg_color=BG_CARD, border_color=NEON_GREEN, border_width=2, corner_radius=10)
        inbox_card.pack(fill="both", expand=True, pady=(0, 6))

        in_hdr = ctk.CTkFrame(inbox_card, fg_color="transparent")
        in_hdr.pack(fill="x", padx=12, pady=(6, 4))

        ctk.CTkLabel(
            in_hdr,
            text="🔔 INCOMING PENDING TRANSFERS FROM OTHER OUTLETS (VERIFY & ACCEPT)",
            font=("Segoe UI", 13, "bold"),
            text_color=NEON_GREEN,
        ).pack(side="left")

        ctk.CTkButton(
            in_hdr,
            text="✖ REJECT / RETURN",
            command=self.reject_selected_transfer,
            fg_color="#2e1118",
            hover_color="#4a1925",
            border_color=NEON_RED,
            border_width=1,
            text_color=NEON_RED,
            font=("Segoe UI", 11, "bold"),
            width=145,
            height=30,
        ).pack(side="right", padx=(8, 0))

        ctk.CTkButton(
            in_hdr,
            text="✅ ACCEPT SELECTED TRANSFER",
            command=self.accept_selected_transfer,
            fg_color="#133829",
            hover_color="#1e5941",
            border_color=NEON_GREEN,
            border_width=2,
            text_color=NEON_GREEN,
            font=("Segoe UI", 12, "bold"),
            width=225,
            height=32,
        ).pack(side="right")

        in_wrap = ctk.CTkFrame(inbox_card, fg_color="transparent")
        in_wrap.pack(fill="both", expand=True, padx=12, pady=(2, 8))

        in_scroll = ttk.Scrollbar(in_wrap, orient="vertical")
        in_cols = ("Voucher", "Date", "From_Outlet", "Code", "Name", "UOM", "Full", "Loose_ML", "Total_UOM", "Value")
        self.inbox_tree = ttk.Treeview(in_wrap, columns=in_cols, show="headings", style="StoreSearch.Treeview", yscrollcommand=in_scroll.set, selectmode="browse")
        in_scroll.config(command=self.inbox_tree.yview)
        in_scroll.pack(side="right", fill="y")
        self.inbox_tree.pack(side="left", fill="both", expand=True)

        for cid, htxt, w, al in [
            ("Voucher", "Voucher No", 115, "center"),
            ("Date", "Date", 85, "center"),
            ("From_Outlet", "From Outlet", 185, "w"),
            ("Code", "Code", 80, "center"),
            ("Name", "Product Name", 200, "w"),
            ("UOM", "UOM", 48, "center"),
            ("Full", "Full", 50, "e"),
            ("Loose_ML", "Loose ML", 70, "e"),
            ("Total_UOM", "Total UOM", 78, "e"),
            ("Value", "Value (LKR)", 95, "e"),
        ]:
            self.inbox_tree.heading(cid, text=htxt)
            self.inbox_tree.column(cid, width=w, anchor=al)

        man_card = ctk.CTkFrame(self, fg_color=BG_CARD, border_color="#1e3a4c", border_width=1, corner_radius=10)
        man_card.pack(fill="x")

        man_hdr = ctk.CTkFrame(man_card, fg_color="transparent")
        man_hdr.pack(fill="x", padx=12, pady=(6, 4))

        ctk.CTkLabel(
            man_hdr,
            text="✍️ DIRECT MANUAL TRANSFER-IN ENTRY (IF NOT IN INBOX ABOVE)",
            font=("Segoe UI", 12, "bold"),
            text_color=NEON_CYAN,
        ).pack(side="left")

        ctk.CTkLabel(man_hdr, text="From Outlet:", font=("Segoe UI", 11, "bold"), text_color=TEXT_SILVER).pack(side="left", padx=(16, 6))
        self.from_outlet_combo = ctk.CTkComboBox(
            man_hdr,
            values=self.other_outlets,
            width=230,
            height=28,
            fg_color="#071118",
            border_color=NEON_CYAN,
            button_color=NEON_CYAN,
            text_color=TEXT_WHITE,
            font=("Segoe UI", 11, "bold"),
        )
        if self.other_outlets:
            self.from_outlet_combo.set(self.other_outlets[0])
        self.from_outlet_combo.pack(side="left")

        man_row = ctk.CTkFrame(man_card, fg_color="transparent")
        man_row.pack(fill="x", padx=12, pady=(2, 8))

        self.man_item_combo = ctk.CTkComboBox(
            man_row,
            values=[f"{p['code']} | {p['name']} ({int(p['cap_ml'])}ml)" for p in self.products_list],
            width=360,
            height=32,
            fg_color="#071118",
            border_color=NEON_CYAN,
            button_color=NEON_CYAN,
            text_color=TEXT_WHITE,
            font=("Segoe UI", 11),
        )
        self.man_item_combo.pack(side="left", padx=(0, 10))

        ctk.CTkLabel(man_row, text="Full Units:", font=("Segoe UI", 11, "bold"), text_color=TEXT_SILVER).pack(side="left", padx=(0, 4))
        self.man_full_entry = ctk.CTkEntry(man_row, placeholder_text="0", width=70, height=32, fg_color="#071118", border_color=NEON_CYAN, text_color=TEXT_WHITE, justify="right", font=("Segoe UI", 12, "bold"))
        self.man_full_entry.pack(side="left", padx=(0, 10))

        ctk.CTkLabel(man_row, text="Loose ML:", font=("Segoe UI", 11, "bold"), text_color=TEXT_SILVER).pack(side="left", padx=(0, 4))
        self.man_ml_entry = ctk.CTkEntry(man_row, placeholder_text="0", width=80, height=32, fg_color="#071118", border_color=NEON_GOLD, text_color=NEON_GOLD, justify="right", font=("Segoe UI", 12, "bold"))
        self.man_ml_entry.pack(side="left", padx=(0, 12))

        ctk.CTkButton(
            man_row,
            text="✅ BOOK MANUAL TRANSFER IN",
            command=self.book_manual_transfer_in,
            fg_color="#133829",
            hover_color="#1c543d",
            border_color=NEON_GREEN,
            border_width=2,
            text_color=NEON_GREEN,
            font=("Segoe UI", 12, "bold"),
            height=32,
        ).pack(side="right")

    def refresh_pending_inbox(self):
        for i in self.inbox_tree.get_children():
            self.inbox_tree.delete(i)
        df = load_transfers_df()
        if df.empty:
            return
        pending = df[(df["To_Outlet"] == self.outlet_name) & (df["Status"] == "PENDING")]
        for _, r in pending.iterrows():
            self.inbox_tree.insert("", "end", values=(
                r["Voucher_No"], r["Date"], r["From_Outlet"], r["Item_Code"], r["Item_Name"],
                r["UOM"], r["Full_Units"], r["Loose_ML"], r["Total_UOM"], r["Total_Value_LKR"],
            ))

    def accept_selected_transfer(self):
        sel = self.inbox_tree.selection()
        if not sel:
            messagebox.showwarning("Select Transfer", "Click a pending transfer row in the inbox above to accept.")
            return

        vals = self.inbox_tree.item(sel[0], "values")
        voucher_no, date_str, from_outlet, code, name, uom, full_u, loose_ml, total_uom_str, val_str = vals
        qty_uom = float(total_uom_str)

        if not messagebox.askyesno(
            "Confirm Transfer Receipt",
            f"Accept Transfer '{voucher_no}' from {from_outlet}?\n\n"
            f"Item: {code} — {name}\n"
            f"Quantity: {full_u} Full + {loose_ml} ML = {qty_uom:.2f} {uom}",
        ):
            return

        user_tag = f"{self.user_info.get('full_name', 'Bartender')} ({self.user_info.get('emp_no', '')})"
        now_ts = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")

        update_movement_column(date_str, self.outlet_name, code, "Transfer_In", qty_uom, user_tag)

        df = load_transfers_df()
        mask = (
            (df["Voucher_No"] == voucher_no)
            & (df["To_Outlet"] == self.outlet_name)
            & (df["Item_Code"] == code)
            & (df["Status"] == "PENDING")
        )
        if mask.any():
            idx = df.index[mask][0]
            df.loc[idx, "Status"] = "ACCEPTED"
            df.loc[idx, "Accepted_By"] = user_tag
            save_transfers_df(df)

        append_transaction_logs([{
            "Tx_ID": f"{voucher_no}-IN",
            "Date": date_str,
            "Outlet": self.outlet_name,
            "Tx_Type": f"02. From Outlet Transfer In <- {from_outlet}",
            "Item_Code": code,
            "Item_Name": name,
            "UOM": uom,
            "Qty_UOM": f"{qty_uom:.2f}",
            "Unit_Cost_LKR": "0.00",
            "Total_Value_LKR": val_str,
            "Entered_By": user_tag,
            "Booked_Timestamp": now_ts,
        }])

        self.refresh_pending_inbox()
        messagebox.showinfo("Transfer Accepted", f"✅ Received {qty_uom:.2f} {uom} of {name} into {self.outlet_name}!")

    def reject_selected_transfer(self):
        sel = self.inbox_tree.selection()
        if not sel:
            messagebox.showwarning("Select Transfer", "Select a pending transfer row to reject/return.")
            return

        vals = self.inbox_tree.item(sel[0], "values")
        voucher_no, date_str, from_outlet, code, name, uom, _, _, total_uom_str, _ = vals
        qty_uom = float(total_uom_str)

        if not messagebox.askyesno(
            "Reject & Reverse Transfer",
            f"Reject Transfer '{voucher_no}' ({name})?\nThis will automatically reverse the Transfer-Out deduction on {from_outlet}.",
        ):
            return

        user_tag = f"{self.user_info.get('full_name', 'Bartender')} ({self.user_info.get('emp_no', '')})"
        update_movement_column(date_str, from_outlet, code, "Transfer_Out", -qty_uom, user_tag)

        df = load_transfers_df()
        mask = (
            (df["Voucher_No"] == voucher_no)
            & (df["To_Outlet"] == self.outlet_name)
            & (df["Item_Code"] == code)
            & (df["Status"] == "PENDING")
        )
        if mask.any():
            idx = df.index[mask][0]
            df.loc[idx, "Status"] = "REJECTED"
            df.loc[idx, "Accepted_By"] = f"REJECTED by {user_tag}"
            save_transfers_df(df)

        self.refresh_pending_inbox()
        messagebox.showinfo("Transfer Rejected", f"Transfer '{voucher_no}' rejected and reversed on {from_outlet}.")

    def book_manual_transfer_in(self):
        choice = self.man_item_combo.get().strip()
        if "|" not in choice:
            messagebox.showwarning("Select Item", "Please select a product from the dropdown.")
            return
        code = choice.split("|")[0].strip().upper()
        prod = next((p for p in self.products_list if p["code"] == code), None)
        if not prod:
            return

        try:
            full_val = float(self.man_full_entry.get().strip() or 0)
            ml_val = float(self.man_ml_entry.get().strip() or 0)
        except ValueError:
            messagebox.showerror("Invalid Number", "Enter valid whole numbers for Full Units and Loose ML.")
            return

        if not full_val.is_integer() or not ml_val.is_integer() or full_val < 0 or ml_val < 0:
            messagebox.showerror("Invalid Input", "Full Units and Loose ML must be positive whole numbers.")
            return
        if ml_val >= prod["cap_ml"]:
            messagebox.showerror("Capacity Exceeded", f"Loose ML cannot be >= {int(prod['cap_ml'])} ml!")
            return
        if full_val == 0 and ml_val == 0:
            messagebox.showwarning("Zero Quantity", "Enter at least 1 Full Unit or Loose ML > 0.")
            return

        total_uom = round(int(full_val) + (int(ml_val) / prod["cap_ml"]), 2)
        total_val = round(total_uom * prod["cost"], 2)
        from_outlet = self.from_outlet_combo.get().strip()
        date_str = datetime.date.today().strftime("%Y-%m-%d")
        user_tag = f"{self.user_info.get('full_name', 'Bartender')} ({self.user_info.get('emp_no', '')})"

        if not messagebox.askyesno(
            "Confirm Manual Transfer In",
            f"Record Manual Transfer In from {from_outlet}?\n\n"
            f"Item: {prod['name']}\n"
            f"Qty: {int(full_val)} Full + {int(ml_val)} ML = {total_uom:.2f} {prod['uom']}",
        ):
            return

        update_movement_column(date_str, self.outlet_name, code, "Transfer_In", total_uom, user_tag)
        append_transaction_logs([{
            "Tx_ID": f"TRFIN-{datetime.datetime.now().strftime('%Y%m%d%H%M%S')}",
            "Date": date_str,
            "Outlet": self.outlet_name,
            "Tx_Type": f"02. Manual Transfer In <- {from_outlet}",
            "Item_Code": code,
            "Item_Name": prod["name"],
            "UOM": prod["uom"],
            "Qty_UOM": f"{total_uom:.2f}",
            "Unit_Cost_LKR": f"{prod['cost']:.2f}",
            "Total_Value_LKR": f"{total_val:.2f}",
            "Entered_By": user_tag,
            "Booked_Timestamp": datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        }])

        self.man_full_entry.delete(0, "end")
        self.man_ml_entry.delete(0, "end")
        messagebox.showinfo("Booked", f"✅ Manual Transfer In ({total_uom:.2f} {prod['uom']}) booked!")


# =============================================================================
# 03. TO OUTLET TRANSFER OUT (DUAL-BOX FULL UOM + LOOSE ML + AUTO-DISPATCH)
# =============================================================================
class ToOutletTransferOutView(ctk.CTkFrame):
    """03. To Outlet Transfer Out with Poka-Yoke Dual-Box (Full Units + Loose ML) & Compulsory No-Backdate Picker."""

    def __init__(self, parent, outlet_name: str, user_info: dict = None, on_back=None):
        super().__init__(parent, fg_color=BG_DARK, corner_radius=0)
        self.pack(fill="both", expand=True, padx=16, pady=(2, 8))

        self.outlet_name = outlet_name
        self.user_info = user_info or {}
        self.on_back = on_back

        self.selected_date: datetime.date | None = None
        self.date_confirmed: bool = False
        self.products_list: list[dict] = []
        self.selected_product: dict | None = None
        self.staged_items: list[dict] = []

        self.other_outlets = [o for o in get_outlets() if o != self.outlet_name]
        self.load_active_products()
        self.build_ui()

    def load_active_products(self):
        df = load_products_df()
        if not df.empty and "Status" in df.columns:
            df = df[df["Status"] != "Inactive"].copy()
        records = []
        for _, r in df.iterrows():
            try:
                cost = float(str(r.get("Unit_Cost_LKR", "0")).replace(",", "") or 0)
            except ValueError:
                cost = 0.0
            try:
                cap = float(str(r.get("Capacity_ML", "750")).replace(",", "") or 750)
                if cap <= 0:
                    cap = 750.0
            except ValueError:
                cap = 750.0
            records.append({
                "code": str(r.get("Item_Code", "")).strip().upper(),
                "type": str(r.get("Category", "")).strip(),
                "name": str(r.get("Item_Name", "")).strip(),
                "uom": str(r.get("UOM", "BTL")).strip() or "BTL",
                "cap_ml": cap,
                "cost": cost,
            })
        self.products_list = records

    def build_ui(self):
        top_bar = ctk.CTkFrame(self, fg_color=BG_CARD, border_color=NEON_GOLD, border_width=2, corner_radius=10)
        top_bar.pack(fill="x", pady=(0, 6))

        hdr_row = ctk.CTkFrame(top_bar, fg_color="transparent")
        hdr_row.pack(fill="x", padx=12, pady=7)

        if self.on_back:
            ctk.CTkButton(
                hdr_row,
                text="← TX MENU",
                command=self.on_back,
                fg_color="#122b3d",
                hover_color="#1b415c",
                border_color=NEON_CYAN,
                border_width=1,
                text_color=NEON_CYAN,
                font=("Segoe UI", 11, "bold"),
                width=100,
                height=34,
            ).pack(side="left", padx=(0, 10))

        ctk.CTkLabel(
            hdr_row,
            text=f"📤 03. TO OUTLET TRANSFER OUT  ({self.outlet_name})",
            font=("Segoe UI", 15, "bold"),
            text_color=NEON_GOLD,
        ).pack(side="left")

        ctk.CTkButton(
            hdr_row,
            text="✅ BOOK & DISPATCH",
            command=self.book_transfer_out,
            fg_color="#133829",
            hover_color="#1e5941",
            border_color=NEON_GREEN,
            border_width=2,
            text_color=NEON_GREEN,
            font=("Segoe UI", 13, "bold"),
            width=200,
            height=36,
            corner_radius=8,
        ).pack(side="right", padx=(10, 0))

        date_box = ctk.CTkFrame(hdr_row, fg_color="#071118", border_color=NEON_RED, border_width=1, corner_radius=8)
        date_box.pack(side="right")
        self.date_box = date_box

        ctk.CTkLabel(date_box, text="📅 DATE *:", font=("Segoe UI", 11, "bold"), text_color=NEON_GOLD).pack(side="left", padx=(8, 4), pady=4)
        self.date_display = ctk.CTkEntry(date_box, width=108, height=28, fg_color="#0c1a24", border_color=NEON_RED, text_color=NEON_RED, font=("Segoe UI", 11, "bold"), justify="center")
        self.date_display.insert(0, "SELECT DATE")
        self.date_display.configure(state="readonly")
        self.date_display.pack(side="left", padx=(0, 4), pady=4)

        ctk.CTkButton(
            date_box,
            text="PICK",
            command=lambda: NoBackDatePickerDialog(self, self.selected_date, self.on_date_picked),
            fg_color="#2b210a",
            hover_color="#473610",
            border_color=NEON_GOLD,
            border_width=1,
            text_color=NEON_GOLD,
            font=("Segoe UI", 11, "bold"),
            width=55,
            height=28,
        ).pack(side="left", padx=(0, 6), pady=4)

        dest_bar = ctk.CTkFrame(self, fg_color="#091620", border_color=NEON_GOLD, border_width=1, corner_radius=8)
        dest_bar.pack(fill="x", pady=(0, 6))

        ctk.CTkLabel(dest_bar, text="🎯 RECEIVING (TO) OUTLET:", font=("Segoe UI", 12, "bold"), text_color=NEON_GOLD).pack(side="left", padx=(12, 8), pady=6)
        self.to_outlet_combo = ctk.CTkComboBox(
            dest_bar,
            values=self.other_outlets,
            width=260,
            height=30,
            fg_color="#0c1a24",
            border_color=NEON_GOLD,
            button_color=NEON_GOLD,
            text_color=TEXT_WHITE,
            font=("Segoe UI", 12, "bold"),
        )
        if self.other_outlets:
            self.to_outlet_combo.set(self.other_outlets[0])
        self.to_outlet_combo.pack(side="left", padx=(0, 16), pady=6)

        ctk.CTkLabel(dest_bar, text="🧾 VOUCHER / SLIP REF:", font=("Segoe UI", 11, "bold"), text_color=TEXT_SILVER).pack(side="left", padx=(0, 6))
        self.voucher_entry = ctk.CTkEntry(
            dest_bar,
            width=180,
            height=30,
            fg_color="#0c1a24",
            border_color=NEON_CYAN,
            text_color=NEON_CYAN,
            font=("Segoe UI", 12, "bold"),
        )
        self.voucher_entry.insert(0, f"TRF-{datetime.datetime.now().strftime('%m%d-%H%M')}")
        self.voucher_entry.pack(side="left", pady=6)

        ctk.CTkLabel(
            dest_bar,
            text="🔒 Auto-sent to Receiving Outlet's Transfer-In Inbox",
            font=("Segoe UI", 11, "bold"),
            text_color=NEON_GREEN,
        ).pack(side="right", padx=12)

        entry_card = ctk.CTkFrame(self, fg_color=BG_CARD, border_color="#1e3a4c", border_width=1, corner_radius=10)
        entry_card.pack(fill="x", pady=(0, 6))

        entry_grid = ctk.CTkFrame(entry_card, fg_color="transparent")
        entry_grid.pack(fill="x", padx=10, pady=7)
        entry_grid.grid_columnconfigure(0, weight=3)
        entry_grid.grid_columnconfigure(1, weight=3)

        left_search = ctk.CTkFrame(entry_grid, fg_color="#071118", border_color="#1e3a4c", border_width=1, corner_radius=8)
        left_search.grid(row=0, column=0, sticky="nsew", padx=(0, 8))

        s_bar = ctk.CTkFrame(left_search, fg_color="transparent")
        s_bar.pack(fill="x", padx=8, pady=(6, 3))
        ctk.CTkLabel(s_bar, text="⚡ POWER SEARCH:", font=("Segoe UI", 11, "bold"), text_color=NEON_CYAN).pack(side="left", padx=(0, 6))

        self.item_search_entry = ctk.CTkEntry(
            s_bar,
            placeholder_text="Search Product Code, Name, or Category...",
            fg_color="#0c1a24",
            border_color=NEON_CYAN,
            text_color=TEXT_WHITE,
            height=28,
            font=("Segoe UI", 11),
        )
        self.item_search_entry.pack(side="left", fill="x", expand=True)
        self.item_search_entry.bind("<KeyRelease>", self.filter_product_list)

        sr_wrap = ctk.CTkFrame(left_search, fg_color="transparent", height=96)
        sr_wrap.pack(fill="x", padx=8, pady=(2, 6))
        sr_wrap.pack_propagate(False)

        sr_scroll = ttk.Scrollbar(sr_wrap, orient="vertical")
        self.search_tree = ttk.Treeview(
            sr_wrap,
            columns=("Code", "Name", "UOM", "Cap", "Cost"),
            show="headings",
            style="StoreSearch.Treeview",
            yscrollcommand=sr_scroll.set,
            selectmode="browse",
        )
        sr_scroll.config(command=self.search_tree.yview)
        sr_scroll.pack(side="right", fill="y")
        self.search_tree.pack(side="left", fill="both", expand=True)

        for cid, htxt, w, al in [
            ("Code", "Code", 85, "center"),
            ("Name", "Product Name", 215, "w"),
            ("UOM", "UOM", 48, "center"),
            ("Cap", "Cap(ML)", 65, "e"),
            ("Cost", "Unit Cost", 78, "e"),
        ]:
            self.search_tree.heading(cid, text=htxt)
            self.search_tree.column(cid, width=w, anchor=al)

        bind_keyboard_search_navigation(self.item_search_entry, self.search_tree, self.on_product_picked)
        self.filter_product_list()

        right_input = ctk.CTkFrame(entry_grid, fg_color="#071118", border_color=NEON_GOLD, border_width=1, corner_radius=8)
        right_input.grid(row=0, column=1, sticky="nsew")

        ctk.CTkLabel(
            right_input,
            text="DUAL-BOX ENTRY (NO MANUAL DECIMAL CONVERSION NEEDED)",
            font=("Segoe UI", 11, "bold"),
            text_color=NEON_GOLD,
        ).pack(anchor="w", padx=10, pady=(6, 2))

        self.picked_info_lbl = ctk.CTkLabel(
            right_input,
            text="← Search + ↓/↑ + Enter (or Click an item)",
            font=("Segoe UI", 11, "bold"),
            text_color=NEON_CYAN,
            wraplength=420,
            justify="left",
        )
        self.picked_info_lbl.pack(anchor="w", padx=10, pady=(0, 4))

        inputs_row = ctk.CTkFrame(right_input, fg_color="transparent")
        inputs_row.pack(fill="x", padx=10, pady=(0, 4))

        b1 = ctk.CTkFrame(inputs_row, fg_color="transparent")
        b1.pack(side="left", padx=(0, 10))
        ctk.CTkLabel(b1, text="1. Full Sealed Units:", font=("Segoe UI", 10, "bold"), text_color=TEXT_SILVER).pack(anchor="w")
        self.full_units_entry = ctk.CTkEntry(
            b1,
            placeholder_text="0",
            width=105,
            height=34,
            fg_color="#0c1a24",
            border_color=NEON_CYAN,
            border_width=2,
            text_color=TEXT_WHITE,
            font=("Segoe UI", 13, "bold"),
            justify="right",
        )
        self.full_units_entry.pack(pady=(2, 0))
        self.full_units_entry.bind("<KeyRelease>", lambda e: self.update_live_conversion_preview())
        self.full_units_entry.bind("<Return>", lambda e: self.loose_ml_entry.focus_set())
        self.full_units_entry.bind("<Escape>", lambda e: (self.item_search_entry.focus_set(), "break")[1])

        b2 = ctk.CTkFrame(inputs_row, fg_color="transparent")
        b2.pack(side="left", padx=(0, 10))
        ctk.CTkLabel(b2, text="2. Open / Loose (ML):", font=("Segoe UI", 10, "bold"), text_color=TEXT_SILVER).pack(anchor="w")
        self.loose_ml_entry = ctk.CTkEntry(
            b2,
            placeholder_text="0",
            width=115,
            height=34,
            fg_color="#0c1a24",
            border_color=NEON_GOLD,
            border_width=2,
            text_color=NEON_GOLD,
            font=("Segoe UI", 13, "bold"),
            justify="right",
        )
        self.loose_ml_entry.pack(pady=(2, 0))
        self.loose_ml_entry.bind("<KeyRelease>", lambda e: self.update_live_conversion_preview())
        self.loose_ml_entry.bind("<Return>", lambda e: self.add_to_staging_list())
        self.loose_ml_entry.bind("<Escape>", lambda e: (self.item_search_entry.focus_set(), "break")[1])

        b3 = ctk.CTkFrame(inputs_row, fg_color="transparent")
        b3.pack(side="left", fill="x", expand=True)
        ctk.CTkLabel(b3, text=" ", font=("Segoe UI", 10)).pack()
        ctk.CTkButton(
            b3,
            text="➕ ADD TO LIST",
            command=self.add_to_staging_list,
            fg_color="#2b210a",
            hover_color="#473610",
            border_color=NEON_GOLD,
            border_width=2,
            text_color=NEON_GOLD,
            font=("Segoe UI", 12, "bold"),
            height=34,
        ).pack(fill="x", pady=(2, 0))

        self.conversion_preview_lbl = ctk.CTkLabel(
            right_input,
            text="Auto-Conversion Preview: 0 Full + 0 ML = 0.00 UOM",
            font=("Segoe UI", 11, "bold"),
            text_color=NEON_GREEN,
        )
        self.conversion_preview_lbl.pack(anchor="w", padx=10, pady=(2, 6))

        stage_card = ctk.CTkFrame(self, fg_color=BG_CARD, border_color=NEON_GOLD, border_width=2, corner_radius=10)
        stage_card.pack(fill="both", expand=True)

        stage_hdr = ctk.CTkFrame(stage_card, fg_color="transparent")
        stage_hdr.pack(fill="x", padx=12, pady=(6, 3))

        ctk.CTkLabel(stage_hdr, text="📋 TRANSFER OUT CROSS-CHECK LIST (VERIFY BEFORE DISPATCH)", font=("Segoe UI", 13, "bold"), text_color=NEON_GOLD).pack(side="left")
        ctk.CTkButton(
            stage_hdr,
            text="🗑 REMOVE ROW",
            command=self.remove_staged_row,
            fg_color="#2e1118",
            hover_color="#4a1925",
            border_color=NEON_RED,
            border_width=1,
            text_color=NEON_RED,
            font=("Segoe UI", 10, "bold"),
            width=120,
            height=26,
        ).pack(side="right")

        st_wrap = ctk.CTkFrame(stage_card, fg_color="transparent")
        st_wrap.pack(fill="both", expand=True, padx=12, pady=(2, 4))

        st_scroll = ttk.Scrollbar(st_wrap, orient="vertical")
        stage_cols = ("Code", "Name", "UOM", "Cap_ML", "Full_Units", "Loose_ML", "Total_UOM", "Total_LKR")
        self.stage_tree = ttk.Treeview(st_wrap, columns=stage_cols, show="headings", style="StoreSearch.Treeview", yscrollcommand=st_scroll.set, selectmode="browse")
        st_scroll.config(command=self.stage_tree.yview)
        st_scroll.pack(side="right", fill="y")
        self.stage_tree.pack(side="left", fill="both", expand=True)

        for col_k, h_txt, w, al in [
            ("Code", "Code", 95, "center"),
            ("Name", "Product Name", 245, "w"),
            ("UOM", "UOM", 55, "center"),
            ("Cap_ML", "Cap (ML)", 75, "e"),
            ("Full_Units", "Full Units", 85, "e"),
            ("Loose_ML", "Loose (ML)", 85, "e"),
            ("Total_UOM", "Total UOM", 90, "e"),
            ("Total_LKR", "Value (LKR)", 115, "e"),
        ]:
            self.stage_tree.heading(col_k, text=h_txt)
            self.stage_tree.column(col_k, width=w, anchor=al)

        footer = ctk.CTkFrame(stage_card, fg_color="#091620", corner_radius=8, height=38)
        footer.pack(fill="x", padx=12, pady=(2, 8))
        footer.pack_propagate(False)

        self.stage_summary_lbl = ctk.CTkLabel(
            footer,
            text="ITEMS: 0   |   TOTAL UOM: 0.00   |   TOTAL TRANSFER VALUE: 0.00 LKR",
            font=("Segoe UI", 12, "bold"),
            text_color=NEON_CYAN,
        )
        self.stage_summary_lbl.pack(side="left", padx=12)

    def on_date_picked(self, new_date: datetime.date):
        if new_date < datetime.date.today():
            messagebox.showerror("Back-Date Blocked", "Back-dated transfers are strictly prohibited!")
            return
        self.selected_date = new_date
        self.date_confirmed = True
        self.date_box.configure(border_color=NEON_GREEN)
        self.date_display.configure(state="normal", text_color=NEON_GREEN, border_color=NEON_GREEN)
        self.date_display.delete(0, "end")
        self.date_display.insert(0, self.selected_date.strftime("%Y-%m-%d"))
        self.date_display.configure(state="readonly")

    def filter_product_list(self, event=None):
        if event and event.keysym in ("Up", "Down", "KP_Up", "KP_Down", "Return", "KP_Enter", "Left", "Right", "Tab", "Escape"):
            return
        for i in self.search_tree.get_children():
            self.search_tree.delete(i)
        q = self.item_search_entry.get().strip().lower()
        soh_map = get_outlet_soh_map(self.outlet_name)
        for prod in self.products_list:
            if soh_map.get(prod["code"], 0.0) <= 0:
                continue
            blob = f"{prod['code']} {prod['type']} {prod['name']}".lower()
            if q and q not in blob:
                continue
            self.search_tree.insert("", "end", values=(prod["code"], prod["name"], prod["uom"], f"{prod['cap_ml']:.0f}", f"{prod['cost']:,.2f}"))

    def on_product_picked(self, event):
        sel = self.search_tree.selection()
        if not sel:
            return
        code = self.search_tree.item(sel[0], "values")[0]
        for prod in self.products_list:
            if prod["code"] == code:
                self.selected_product = prod
                break
        if self.selected_product:
            self.picked_info_lbl.configure(
                text=f"✔ {self.selected_product['code']} — {self.selected_product['name']}  |  1 {self.selected_product['uom']} = {self.selected_product['cap_ml']:.0f} ML"
            )
            self.full_units_entry.delete(0, "end")
            self.loose_ml_entry.delete(0, "end")
            self.update_live_conversion_preview()
            self.full_units_entry.focus_set()

    def update_live_conversion_preview(self):
        if not self.selected_product:
            return
        try:
            full_u = float(self.full_units_entry.get().strip() or 0)
        except ValueError:
            full_u = 0.0
        try:
            loose_ml = float(self.loose_ml_entry.get().strip() or 0)
        except ValueError:
            loose_ml = 0.0

        cap = self.selected_product["cap_ml"]
        uom = self.selected_product["uom"]
        if loose_ml >= cap:
            self.conversion_preview_lbl.configure(
                text=f"⛔ ERROR: Loose ML ({loose_ml:.0f} ml) cannot be >= Bottle Capacity ({cap:.0f} ml)!",
                text_color=NEON_RED,
            )
        else:
            total_uom = round(full_u + (loose_ml / cap), 2)
            self.conversion_preview_lbl.configure(
                text=f"✔ Auto-Conversion: {full_u:.0f} Full {uom} + {loose_ml:.0f} ML ({cap:.0f}ml) = {total_uom:.2f} {uom}",
                text_color=NEON_GREEN,
            )

    def add_to_staging_list(self):
        if not self.selected_product:
            messagebox.showwarning("Select Product", "Please select a product from the search table first.")
            return

        raw_full = self.full_units_entry.get().strip() or "0"
        raw_ml = self.loose_ml_entry.get().strip() or "0"

        try:
            full_val = float(raw_full)
            ml_val = float(raw_ml)
        except ValueError:
            messagebox.showerror("Invalid Number", "Enter valid whole numbers for Full Units and Loose ML.")
            return

        if full_val < 0 or ml_val < 0:
            messagebox.showerror("Negative Value", "Quantities cannot be negative.")
            return

        if not full_val.is_integer():
            messagebox.showwarning("Whole Numbers Only", "Enter Full Sealed Units as a whole number (e.g. 0, 1, 2). Put open liquid in Loose ML.")
            return

        if not ml_val.is_integer():
            messagebox.showwarning("Whole ML Only", "Enter Loose ML in whole milliliters (e.g. 250, 350).")
            return

        cap = self.selected_product["cap_ml"]
        if ml_val >= cap:
            messagebox.showerror(
                "Capacity Exceeded (Control Lock)",
                f"Loose ML ({int(ml_val)} ml) cannot equal or exceed 1 full unit ({int(cap)} ml)!\nAdd it to Full Sealed Units instead.",
            )
            return

        if full_val == 0 and ml_val == 0:
            messagebox.showwarning("Zero Quantity", "Enter at least 1 Full Unit or Loose ML greater than 0.")
            return

        full_int = int(full_val)
        ml_int = int(ml_val)
        total_uom = round(full_int + (ml_int / cap), 2)
        total_val = round(total_uom * self.selected_product["cost"], 2)
        code = self.selected_product["code"]

        self.staged_items.append({
            "code": code,
            "name": self.selected_product["name"],
            "uom": self.selected_product["uom"],
            "cap_ml": cap,
            "full_units": full_int,
            "loose_ml": ml_int,
            "total_uom": total_uom,
            "cost": self.selected_product["cost"],
            "total_val": total_val,
        })

        self.refresh_staging_table()
        self.full_units_entry.delete(0, "end")
        self.loose_ml_entry.delete(0, "end")
        self.item_search_entry.focus_set()

    def remove_staged_row(self):
        sel = self.stage_tree.selection()
        if not sel:
            return
        idx = self.stage_tree.index(sel[0])
        if 0 <= idx < len(self.staged_items):
            self.staged_items.pop(idx)
            self.refresh_staging_table()

    def refresh_staging_table(self):
        for i in self.stage_tree.get_children():
            self.stage_tree.delete(i)
        tot_uom = 0.0
        tot_lkr = 0.0
        for item in self.staged_items:
            self.stage_tree.insert("", "end", values=(
                item["code"], item["name"], item["uom"], f"{item['cap_ml']:.0f}",
                item["full_units"], item["loose_ml"], f"{item['total_uom']:.2f}", f"{item['total_val']:,.2f}",
            ))
            tot_uom += item["total_uom"]
            tot_lkr += item["total_val"]
        self.stage_summary_lbl.configure(
            text=f"ITEMS: {len(self.staged_items)}   |   TOTAL UOM: {tot_uom:.2f}   |   TOTAL TRANSFER VALUE: {tot_lkr:,.2f} LKR"
        )

    def book_transfer_out(self):
        if not self.date_confirmed or self.selected_date is None:
            messagebox.showwarning("Date Required", "⚠️ Transaction Date is compulsory!\nPlease click 'PICK' and select a valid date before dispatching.")
            return
        if not self.staged_items:
            messagebox.showwarning("Empty List", "Add at least one item before dispatching.")
            return
        if self.selected_date < datetime.date.today():
            messagebox.showerror("Back-Date Voided", "Back-dated transfers are strictly blocked!")
            return

        to_outlet = self.to_outlet_combo.get().strip()
        voucher_no = self.voucher_entry.get().strip().upper() or f"TRF-{datetime.datetime.now().strftime('%Y%m%d%H%M%S')}"
        date_str = self.selected_date.strftime("%Y-%m-%d")
        tot_lkr = sum(x["total_val"] for x in self.staged_items)

        confirm = messagebox.askyesno(
            "Confirm Inter-Outlet Transfer Out",
            f"Dispatch Transfer Voucher '{voucher_no}'?\n\n"
            f"From: {self.outlet_name}\n"
            f"To: {to_outlet}\n"
            f"Date: {date_str}\n"
            f"Total Value: {tot_lkr:,.2f} LKR\n\n"
            f"This will deduct from your Transfer-Out and send to {to_outlet}'s Transfer-In Inbox.",
        )
        if not confirm:
            return

        user_tag = f"{self.user_info.get('full_name', 'Bartender')} ({self.user_info.get('emp_no', '')})"
        now_ts = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")

        tr_df = load_transfers_df()
        new_tr_rows = []
        log_records = []

        for idx, item in enumerate(self.staged_items, start=1):
            update_movement_column(date_str, self.outlet_name, item["code"], "Transfer_Out", item["total_uom"], user_tag)

            new_tr_rows.append({
                "Voucher_No": voucher_no,
                "Date": date_str,
                "From_Outlet": self.outlet_name,
                "To_Outlet": to_outlet,
                "Item_Code": item["code"],
                "Item_Name": item["name"],
                "UOM": item["uom"],
                "Capacity_ML": f"{item['cap_ml']:.0f}",
                "Full_Units": str(item["full_units"]),
                "Loose_ML": str(item["loose_ml"]),
                "Total_UOM": f"{item['total_uom']:.2f}",
                "Unit_Cost_LKR": f"{item['cost']:.2f}",
                "Total_Value_LKR": f"{item['total_val']:.2f}",
                "Status": "PENDING",
                "Dispatched_By": user_tag,
                "Accepted_By": "",
                "Timestamp": now_ts,
            })

            log_records.append({
                "Tx_ID": f"{voucher_no}-{idx}",
                "Date": date_str,
                "Outlet": self.outlet_name,
                "Tx_Type": f"03. To Outlet Transfer Out -> {to_outlet}",
                "Item_Code": item["code"],
                "Item_Name": item["name"],
                "UOM": item["uom"],
                "Qty_UOM": f"{item['total_uom']:.2f}",
                "Unit_Cost_LKR": f"{item['cost']:.2f}",
                "Total_Value_LKR": f"{item['total_val']:.2f}",
                "Entered_By": user_tag,
                "Booked_Timestamp": now_ts,
            })

        tr_df = pd.concat([tr_df, pd.DataFrame(new_tr_rows)], ignore_index=True)
        save_transfers_df(tr_df)
        append_transaction_logs(log_records)

        self.staged_items.clear()
        self.refresh_staging_table()
        self.voucher_entry.delete(0, "end")
        self.voucher_entry.insert(0, f"TRF-{datetime.datetime.now().strftime('%m%d-%H%M')}")
        messagebox.showinfo("Transfer Dispatched", f"✅ Transfer '{voucher_no}' dispatched to {to_outlet}!")


# =============================================================================
# 04. INVENTORY WRITE OFF (DUAL-BOX FULL UOM + LOOSE ML + MANDATORY REASON)
# =============================================================================
class InventoryWriteOffView(ctk.CTkFrame):
    """04. Inventory Write Off — Breakage, Spoilage & Wastage with Dual-Box, Mandatory Reason & Compulsory Date."""

    def __init__(self, parent, outlet_name: str, user_info: dict = None, on_back=None):
        super().__init__(parent, fg_color=BG_DARK, corner_radius=0)
        self.pack(fill="both", expand=True, padx=16, pady=(2, 8))

        self.outlet_name = outlet_name
        self.user_info = user_info or {}
        self.on_back = on_back

        self.selected_date: datetime.date | None = None
        self.date_confirmed: bool = False
        self.products_list: list[dict] = []
        self.selected_product: dict | None = None
        self.staged_items: list[dict] = []

        self.load_active_products()
        self.build_ui()

    def load_active_products(self):
        df = load_products_df()
        if not df.empty and "Status" in df.columns:
            df = df[df["Status"] != "Inactive"].copy()
        records = []
        for _, r in df.iterrows():
            try:
                cost = float(str(r.get("Unit_Cost_LKR", "0")).replace(",", "") or 0)
            except ValueError:
                cost = 0.0
            try:
                cap = float(str(r.get("Capacity_ML", "750")).replace(",", "") or 750)
                if cap <= 0:
                    cap = 750.0
            except ValueError:
                cap = 750.0
            records.append({
                "code": str(r.get("Item_Code", "")).strip().upper(),
                "type": str(r.get("Category", "")).strip(),
                "name": str(r.get("Item_Name", "")).strip(),
                "uom": str(r.get("UOM", "BTL")).strip() or "BTL",
                "cap_ml": cap,
                "cost": cost,
            })
        self.products_list = records

    def build_ui(self):
        top_bar = ctk.CTkFrame(self, fg_color=BG_CARD, border_color=NEON_RED, border_width=2, corner_radius=10)
        top_bar.pack(fill="x", pady=(0, 6))

        hdr_row = ctk.CTkFrame(top_bar, fg_color="transparent")
        hdr_row.pack(fill="x", padx=12, pady=7)

        if self.on_back:
            ctk.CTkButton(
                hdr_row,
                text="← TX MENU",
                command=self.on_back,
                fg_color="#122b3d",
                hover_color="#1b415c",
                border_color=NEON_CYAN,
                border_width=1,
                text_color=NEON_CYAN,
                font=("Segoe UI", 11, "bold"),
                width=100,
                height=34,
            ).pack(side="left", padx=(0, 10))

        ctk.CTkLabel(
            hdr_row,
            text=f"⚠️ 04. INVENTORY WRITE OFF  ({self.outlet_name})",
            font=("Segoe UI", 15, "bold"),
            text_color=NEON_RED,
        ).pack(side="left")

        ctk.CTkButton(
            hdr_row,
            text="✅ BOOK WRITE-OFF",
            command=self.book_write_off,
            fg_color="#2e1118",
            hover_color="#4a1925",
            border_color=NEON_RED,
            border_width=2,
            text_color=NEON_RED,
            font=("Segoe UI", 13, "bold"),
            width=200,
            height=36,
            corner_radius=8,
        ).pack(side="right", padx=(10, 0))

        date_box = ctk.CTkFrame(hdr_row, fg_color="#071118", border_color=NEON_RED, border_width=1, corner_radius=8)
        date_box.pack(side="right")
        self.date_box = date_box

        ctk.CTkLabel(date_box, text="📅 DATE *:", font=("Segoe UI", 11, "bold"), text_color=NEON_GOLD).pack(side="left", padx=(8, 4), pady=4)
        self.date_display = ctk.CTkEntry(date_box, width=108, height=28, fg_color="#0c1a24", border_color=NEON_RED, text_color=NEON_RED, font=("Segoe UI", 11, "bold"), justify="center")
        self.date_display.insert(0, "SELECT DATE")
        self.date_display.configure(state="readonly")
        self.date_display.pack(side="left", padx=(0, 4), pady=4)

        ctk.CTkButton(
            date_box,
            text="PICK",
            command=lambda: NoBackDatePickerDialog(self, self.selected_date, self.on_date_picked),
            fg_color="#2b210a",
            hover_color="#473610",
            border_color=NEON_GOLD,
            border_width=1,
            text_color=NEON_GOLD,
            font=("Segoe UI", 11, "bold"),
            width=55,
            height=28,
        ).pack(side="left", padx=(0, 6), pady=4)

        reason_bar = ctk.CTkFrame(self, fg_color="#17090e", border_color=NEON_RED, border_width=1, corner_radius=8)
        reason_bar.pack(fill="x", pady=(0, 6))

        ctk.CTkLabel(reason_bar, text="🚨 WRITE-OFF REASON (MANDATORY):", font=("Segoe UI", 11, "bold"), text_color=NEON_RED).pack(side="left", padx=(12, 8), pady=6)
        self.reason_combo = ctk.CTkComboBox(
            reason_bar,
            values=[
                "Breakage — Accidental Bar Drop",
                "Spoilage / Expired Stock",
                "Corked / Defective Bottle",
                "Spillage During Service",
                "Pest / Contamination Damage",
            ],
            width=250,
            height=30,
            fg_color="#0c1a24",
            border_color=NEON_RED,
            button_color=NEON_RED,
            text_color=TEXT_WHITE,
            font=("Segoe UI", 11, "bold"),
        )
        self.reason_combo.set("Breakage — Accidental Bar Drop")
        self.reason_combo.pack(side="left", padx=(0, 14), pady=6)

        ctk.CTkLabel(reason_bar, text="📝 INCIDENT NOTE / WITNESS:", font=("Segoe UI", 11, "bold"), text_color=TEXT_SILVER).pack(side="left", padx=(0, 6))
        self.remark_entry = ctk.CTkEntry(
            reason_bar,
            placeholder_text="e.g. Verified by Outlet Manager / Shift Supervisor...",
            height=30,
            fg_color="#0c1a24",
            border_color="#2a485c",
            text_color=TEXT_WHITE,
            font=("Segoe UI", 11),
        )
        self.remark_entry.pack(side="left", fill="x", expand=True, padx=(0, 12), pady=6)

        entry_card = ctk.CTkFrame(self, fg_color=BG_CARD, border_color="#1e3a4c", border_width=1, corner_radius=10)
        entry_card.pack(fill="x", pady=(0, 6))

        entry_grid = ctk.CTkFrame(entry_card, fg_color="transparent")
        entry_grid.pack(fill="x", padx=10, pady=7)
        entry_grid.grid_columnconfigure(0, weight=3)
        entry_grid.grid_columnconfigure(1, weight=3)

        left_search = ctk.CTkFrame(entry_grid, fg_color="#071118", border_color="#1e3a4c", border_width=1, corner_radius=8)
        left_search.grid(row=0, column=0, sticky="nsew", padx=(0, 8))

        s_bar = ctk.CTkFrame(left_search, fg_color="transparent")
        s_bar.pack(fill="x", padx=8, pady=(6, 3))
        ctk.CTkLabel(s_bar, text="⚡ POWER SEARCH:", font=("Segoe UI", 11, "bold"), text_color=NEON_CYAN).pack(side="left", padx=(0, 6))

        self.item_search_entry = ctk.CTkEntry(
            s_bar,
            placeholder_text="Search Product Code, Name, or Category...",
            fg_color="#0c1a24",
            border_color=NEON_CYAN,
            text_color=TEXT_WHITE,
            height=28,
            font=("Segoe UI", 11),
        )
        self.item_search_entry.pack(side="left", fill="x", expand=True)
        self.item_search_entry.bind("<KeyRelease>", self.filter_product_list)

        sr_wrap = ctk.CTkFrame(left_search, fg_color="transparent", height=96)
        sr_wrap.pack(fill="x", padx=8, pady=(2, 6))
        sr_wrap.pack_propagate(False)

        sr_scroll = ttk.Scrollbar(sr_wrap, orient="vertical")
        self.search_tree = ttk.Treeview(
            sr_wrap,
            columns=("Code", "Name", "UOM", "Cap", "Cost"),
            show="headings",
            style="StoreSearch.Treeview",
            yscrollcommand=sr_scroll.set,
            selectmode="browse",
        )
        sr_scroll.config(command=self.search_tree.yview)
        sr_scroll.pack(side="right", fill="y")
        self.search_tree.pack(side="left", fill="both", expand=True)

        for cid, htxt, w, al in [
            ("Code", "Code", 85, "center"),
            ("Name", "Product Name", 215, "w"),
            ("UOM", "UOM", 48, "center"),
            ("Cap", "Cap(ML)", 65, "e"),
            ("Cost", "Unit Cost", 78, "e"),
        ]:
            self.search_tree.heading(cid, text=htxt)
            self.search_tree.column(cid, width=w, anchor=al)

        bind_keyboard_search_navigation(self.item_search_entry, self.search_tree, self.on_product_picked)
        self.filter_product_list()

        right_input = ctk.CTkFrame(entry_grid, fg_color="#071118", border_color=NEON_RED, border_width=1, corner_radius=8)
        right_input.grid(row=0, column=1, sticky="nsew")

        ctk.CTkLabel(
            right_input,
            text="DAMAGED / WASTED QUANTITY (DUAL-BOX INPUT)",
            font=("Segoe UI", 11, "bold"),
            text_color=NEON_RED,
        ).pack(anchor="w", padx=10, pady=(6, 2))

        self.picked_info_lbl = ctk.CTkLabel(
            right_input,
            text="← Search + ↓/↑ + Enter (or Click an item)",
            font=("Segoe UI", 11, "bold"),
            text_color=NEON_GOLD,
            wraplength=420,
            justify="left",
        )
        self.picked_info_lbl.pack(anchor="w", padx=10, pady=(0, 4))

        inputs_row = ctk.CTkFrame(right_input, fg_color="transparent")
        inputs_row.pack(fill="x", padx=10, pady=(0, 4))

        b1 = ctk.CTkFrame(inputs_row, fg_color="transparent")
        b1.pack(side="left", padx=(0, 10))
        ctk.CTkLabel(b1, text="1. Full Units Lost:", font=("Segoe UI", 10, "bold"), text_color=TEXT_SILVER).pack(anchor="w")
        self.full_units_entry = ctk.CTkEntry(
            b1,
            placeholder_text="0",
            width=105,
            height=34,
            fg_color="#0c1a24",
            border_color=NEON_CYAN,
            border_width=2,
            text_color=TEXT_WHITE,
            font=("Segoe UI", 13, "bold"),
            justify="right",
        )
        self.full_units_entry.pack(pady=(2, 0))
        self.full_units_entry.bind("<KeyRelease>", lambda e: self.update_live_conversion_preview())
        self.full_units_entry.bind("<Return>", lambda e: self.loose_ml_entry.focus_set())
        self.full_units_entry.bind("<Escape>", lambda e: (self.item_search_entry.focus_set(), "break")[1])

        b2 = ctk.CTkFrame(inputs_row, fg_color="transparent")
        b2.pack(side="left", padx=(0, 10))
        ctk.CTkLabel(b2, text="2. Loose ML Lost:", font=("Segoe UI", 10, "bold"), text_color=TEXT_SILVER).pack(anchor="w")
        self.loose_ml_entry = ctk.CTkEntry(
            b2,
            placeholder_text="0",
            width=115,
            height=34,
            fg_color="#0c1a24",
            border_color=NEON_RED,
            border_width=2,
            text_color=NEON_RED,
            font=("Segoe UI", 13, "bold"),
            justify="right",
        )
        self.loose_ml_entry.pack(pady=(2, 0))
        self.loose_ml_entry.bind("<KeyRelease>", lambda e: self.update_live_conversion_preview())
        self.loose_ml_entry.bind("<Return>", lambda e: self.add_to_staging_list())
        self.loose_ml_entry.bind("<Escape>", lambda e: (self.item_search_entry.focus_set(), "break")[1])

        b3 = ctk.CTkFrame(inputs_row, fg_color="transparent")
        b3.pack(side="left", fill="x", expand=True)
        ctk.CTkLabel(b3, text=" ", font=("Segoe UI", 10)).pack()
        ctk.CTkButton(
            b3,
            text="➕ ADD WRITE-OFF",
            command=self.add_to_staging_list,
            fg_color="#2e1118",
            hover_color="#4a1925",
            border_color=NEON_RED,
            border_width=2,
            text_color=NEON_RED,
            font=("Segoe UI", 12, "bold"),
            height=34,
        ).pack(fill="x", pady=(2, 0))

        self.conversion_preview_lbl = ctk.CTkLabel(
            right_input,
            text="Auto-Conversion Preview: 0 Full + 0 ML = 0.00 UOM",
            font=("Segoe UI", 11, "bold"),
            text_color=NEON_GREEN,
        )
        self.conversion_preview_lbl.pack(anchor="w", padx=10, pady=(2, 6))

        stage_card = ctk.CTkFrame(self, fg_color=BG_CARD, border_color=NEON_RED, border_width=2, corner_radius=10)
        stage_card.pack(fill="both", expand=True)

        stage_hdr = ctk.CTkFrame(stage_card, fg_color="transparent")
        stage_hdr.pack(fill="x", padx=12, pady=(6, 3))

        ctk.CTkLabel(stage_hdr, text="📋 WRITE-OFF ITEMS CROSS-CHECK LIST (VERIFY BEFORE BOOKING)", font=("Segoe UI", 13, "bold"), text_color=NEON_RED).pack(side="left")
        ctk.CTkButton(
            stage_hdr,
            text="🗑 REMOVE ROW",
            command=self.remove_staged_row,
            fg_color="#2e1118",
            hover_color="#4a1925",
            border_color=NEON_RED,
            border_width=1,
            text_color=NEON_RED,
            font=("Segoe UI", 10, "bold"),
            width=120,
            height=26,
        ).pack(side="right")

        st_wrap = ctk.CTkFrame(stage_card, fg_color="transparent")
        st_wrap.pack(fill="both", expand=True, padx=12, pady=(2, 4))

        st_scroll = ttk.Scrollbar(st_wrap, orient="vertical")
        stage_cols = ("Code", "Name", "Reason", "Full_Units", "Loose_ML", "Total_UOM", "Loss_LKR")
        self.stage_tree = ttk.Treeview(st_wrap, columns=stage_cols, show="headings", style="StoreSearch.Treeview", yscrollcommand=st_scroll.set, selectmode="browse")
        st_scroll.config(command=self.stage_tree.yview)
        st_scroll.pack(side="right", fill="y")
        self.stage_tree.pack(side="left", fill="both", expand=True)

        for col_k, h_txt, w, al in [
            ("Code", "Code", 90, "center"),
            ("Name", "Product Name", 230, "w"),
            ("Reason", "Write-Off Reason", 210, "w"),
            ("Full_Units", "Full Units", 80, "e"),
            ("Loose_ML", "Loose (ML)", 80, "e"),
            ("Total_UOM", "Total UOM", 85, "e"),
            ("Loss_LKR", "Loss Cost (LKR)", 115, "e"),
        ]:
            self.stage_tree.heading(col_k, text=h_txt)
            self.stage_tree.column(col_k, width=w, anchor=al)

        footer = ctk.CTkFrame(stage_card, fg_color="#091620", corner_radius=8, height=38)
        footer.pack(fill="x", padx=12, pady=(2, 8))
        footer.pack_propagate(False)

        self.stage_summary_lbl = ctk.CTkLabel(
            footer,
            text="ITEMS: 0   |   TOTAL UOM WRITTEN OFF: 0.00   |   TOTAL COST LOSS: 0.00 LKR",
            font=("Segoe UI", 12, "bold"),
            text_color=NEON_RED,
        )
        self.stage_summary_lbl.pack(side="left", padx=12)

    def on_date_picked(self, new_date: datetime.date):
        if new_date < datetime.date.today():
            messagebox.showerror("Back-Date Blocked", "Back-dated write-offs are strictly prohibited!")
            return
        self.selected_date = new_date
        self.date_confirmed = True
        self.date_box.configure(border_color=NEON_GREEN)
        self.date_display.configure(state="normal", text_color=NEON_GREEN, border_color=NEON_GREEN)
        self.date_display.delete(0, "end")
        self.date_display.insert(0, self.selected_date.strftime("%Y-%m-%d"))
        self.date_display.configure(state="readonly")

    def filter_product_list(self, event=None):
        if event and event.keysym in ("Up", "Down", "KP_Up", "KP_Down", "Return", "KP_Enter", "Left", "Right", "Tab", "Escape"):
            return
        for i in self.search_tree.get_children():
            self.search_tree.delete(i)
        q = self.item_search_entry.get().strip().lower()
        soh_map = get_outlet_soh_map(self.outlet_name)
        for prod in self.products_list:
            if soh_map.get(prod["code"], 0.0) <= 0:
                continue
            blob = f"{prod['code']} {prod['type']} {prod['name']}".lower()
            if q and q not in blob:
                continue
            self.search_tree.insert("", "end", values=(prod["code"], prod["name"], prod["uom"], f"{prod['cap_ml']:.0f}", f"{prod['cost']:,.2f}"))

    def on_product_picked(self, event):
        sel = self.search_tree.selection()
        if not sel:
            return
        code = self.search_tree.item(sel[0], "values")[0]
        for prod in self.products_list:
            if prod["code"] == code:
                self.selected_product = prod
                break
        if self.selected_product:
            self.picked_info_lbl.configure(
                text=f"✔ {self.selected_product['code']} — {self.selected_product['name']}  |  1 {self.selected_product['uom']} = {self.selected_product['cap_ml']:.0f} ML"
            )
            self.full_units_entry.delete(0, "end")
            self.loose_ml_entry.delete(0, "end")
            self.update_live_conversion_preview()
            self.full_units_entry.focus_set()

    def update_live_conversion_preview(self):
        if not self.selected_product:
            return
        try:
            full_u = float(self.full_units_entry.get().strip() or 0)
        except ValueError:
            full_u = 0.0
        try:
            loose_ml = float(self.loose_ml_entry.get().strip() or 0)
        except ValueError:
            loose_ml = 0.0

        cap = self.selected_product["cap_ml"]
        uom = self.selected_product["uom"]
        if loose_ml >= cap:
            self.conversion_preview_lbl.configure(
                text=f"⛔ ERROR: Loose ML ({loose_ml:.0f} ml) cannot be >= Bottle Capacity ({cap:.0f} ml)!",
                text_color=NEON_RED,
            )
        else:
            total_uom = round(full_u + (loose_ml / cap), 2)
            self.conversion_preview_lbl.configure(
                text=f"✔ Auto-Conversion: {full_u:.0f} Full {uom} + {loose_ml:.0f} ML ({cap:.0f}ml) = {total_uom:.2f} {uom}",
                text_color=NEON_GREEN,
            )

    def add_to_staging_list(self):
        if not self.selected_product:
            messagebox.showwarning("Select Product", "Please select a product from the search table first.")
            return

        try:
            full_val = float(self.full_units_entry.get().strip() or 0)
            ml_val = float(self.loose_ml_entry.get().strip() or 0)
        except ValueError:
            messagebox.showerror("Invalid Number", "Enter valid whole numbers for Full Units and Loose ML.")
            return

        if full_val < 0 or ml_val < 0 or not full_val.is_integer() or not ml_val.is_integer():
            messagebox.showwarning("Whole Numbers Only", "Full Units and Loose ML must be positive whole numbers.")
            return

        cap = self.selected_product["cap_ml"]
        if ml_val >= cap:
            messagebox.showerror("Capacity Exceeded", f"Loose ML ({int(ml_val)} ml) cannot equal or exceed {int(cap)} ml!")
            return

        if full_val == 0 and ml_val == 0:
            messagebox.showwarning("Zero Quantity", "Enter at least 1 Full Unit or Loose ML > 0.")
            return

        reason_txt = self.reason_combo.get().strip()
        remark_txt = self.remark_entry.get().strip()
        full_reason = f"{reason_txt} ({remark_txt})" if remark_txt else reason_txt

        full_int = int(full_val)
        ml_int = int(ml_val)
        total_uom = round(full_int + (ml_int / cap), 2)
        total_val = round(total_uom * self.selected_product["cost"], 2)

        soh_map = get_outlet_soh_map(self.outlet_name)
        cur_soh = soh_map.get(self.selected_product["code"], 0.0)
        if not validate_negative_transaction(
            self.selected_product["name"], cur_soh, total_uom, tx_type="INVENTORY WRITE OFF"
        ):
            return

        self.staged_items.append({
            "code": self.selected_product["code"],
            "name": self.selected_product["name"],
            "uom": self.selected_product["uom"],
            "reason": full_reason,
            "full_units": full_int,
            "loose_ml": ml_int,
            "total_uom": total_uom,
            "cost": self.selected_product["cost"],
            "total_val": total_val,
        })

        self.refresh_staging_table()
        self.full_units_entry.delete(0, "end")
        self.loose_ml_entry.delete(0, "end")
        self.item_search_entry.focus_set()

    def remove_staged_row(self):
        sel = self.stage_tree.selection()
        if not sel:
            return
        idx = self.stage_tree.index(sel[0])
        if 0 <= idx < len(self.staged_items):
            self.staged_items.pop(idx)
            self.refresh_staging_table()

    def refresh_staging_table(self):
        for i in self.stage_tree.get_children():
            self.stage_tree.delete(i)
        tot_uom = 0.0
        tot_lkr = 0.0
        for item in self.staged_items:
            self.stage_tree.insert("", "end", values=(
                item["code"], item["name"], item["reason"],
                item["full_units"], item["loose_ml"], f"{item['total_uom']:.2f}", f"{item['total_val']:,.2f}",
            ))
            tot_uom += item["total_uom"]
            tot_lkr += item["total_val"]
        self.stage_summary_lbl.configure(
            text=f"ITEMS: {len(self.staged_items)}   |   TOTAL UOM WRITTEN OFF: {tot_uom:.2f}   |   TOTAL COST LOSS: {tot_lkr:,.2f} LKR"
        )

    def book_write_off(self):
        if not self.date_confirmed or self.selected_date is None:
            messagebox.showwarning("Date Required", "⚠️ Transaction Date is compulsory!\nPlease click 'PICK' and select a valid date before booking write-off.")
            return
        if not self.staged_items:
            messagebox.showwarning("Empty List", "Add at least one item before booking write-off.")
            return
        if self.selected_date < datetime.date.today():
            messagebox.showerror("Back-Date Voided", "Back-dated transactions are strictly blocked!")
            return

        date_str = self.selected_date.strftime("%Y-%m-%d")
        tot_lkr = sum(x["total_val"] for x in self.staged_items)
        if not messagebox.askyesno(
            "Confirm Inventory Write-Off",
            f"Book {len(self.staged_items)} Write-Off item(s) for {self.outlet_name} on {date_str}?\nTotal Cost Loss: {tot_lkr:,.2f} LKR",
        ):
            return

        user_tag = f"{self.user_info.get('full_name', 'Bartender')} ({self.user_info.get('emp_no', '')})"
        now_ts = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        log_records = []

        for idx, item in enumerate(self.staged_items, start=1):
            update_movement_column(date_str, self.outlet_name, item["code"], "Write_Off", item["total_uom"], user_tag)
            log_records.append({
                "Tx_ID": f"WOF-{datetime.datetime.now().strftime('%Y%m%d%H%M%S')}-{idx}",
                "Date": date_str,
                "Outlet": self.outlet_name,
                "Tx_Type": f"04. Inventory Write Off [{item['reason']}]",
                "Item_Code": item["code"],
                "Item_Name": item["name"],
                "UOM": item["uom"],
                "Qty_UOM": f"{item['total_uom']:.2f}",
                "Unit_Cost_LKR": f"{item['cost']:.2f}",
                "Total_Value_LKR": f"{item['total_val']:.2f}",
                "Entered_By": user_tag,
                "Booked_Timestamp": now_ts,
            })

        append_transaction_logs(log_records)
        self.staged_items.clear()
        self.refresh_staging_table()
        messagebox.showinfo("Write-Off Booked", f"✅ Inventory Write-Off booked for {date_str} and logged for Cost Control audit!")


# =============================================================================
# 05. FULL BOTTLE SALES (FULL SEALED UOM ONLY)
# =============================================================================
class FullBottleSalesView(ctk.CTkFrame):
    """05. Full Bottle Sales — Direct Sealed Bottle/Can Sales (Whole UOM Units Only) with Compulsory Date."""

    def __init__(self, parent, outlet_name: str, user_info: dict = None, on_back=None):
        super().__init__(parent, fg_color=BG_DARK, corner_radius=0)
        self.pack(fill="both", expand=True, padx=16, pady=(2, 8))

        self.outlet_name = outlet_name
        self.user_info = user_info or {}
        self.on_back = on_back

        self.selected_date: datetime.date | None = None
        self.date_confirmed: bool = False
        self.products_list: list[dict] = []
        self.selected_product: dict | None = None
        self.staged_items: list[dict] = []

        self.load_active_products()
        self.build_ui()

    def load_active_products(self):
        df = load_products_df()
        if not df.empty and "Status" in df.columns:
            df = df[df["Status"] != "Inactive"].copy()
        records = []
        for _, r in df.iterrows():
            try:
                cost = float(str(r.get("Unit_Cost_LKR", "0")).replace(",", "") or 0)
            except ValueError:
                cost = 0.0
            records.append({
                "code": str(r.get("Item_Code", "")).strip().upper(),
                "type": str(r.get("Category", "")).strip(),
                "name": str(r.get("Item_Name", "")).strip(),
                "uom": str(r.get("UOM", "BTL")).strip() or "BTL",
                "cost": cost,
            })
        self.products_list = records

    def build_ui(self):
        top_bar = ctk.CTkFrame(self, fg_color=BG_CARD, border_color=ELECTRIC_BLUE, border_width=2, corner_radius=10)
        top_bar.pack(fill="x", pady=(0, 6))

        hdr_row = ctk.CTkFrame(top_bar, fg_color="transparent")
        hdr_row.pack(fill="x", padx=12, pady=7)

        if self.on_back:
            ctk.CTkButton(
                hdr_row,
                text="← TX MENU",
                command=self.on_back,
                fg_color="#122b3d",
                hover_color="#1b415c",
                border_color=NEON_CYAN,
                border_width=1,
                text_color=NEON_CYAN,
                font=("Segoe UI", 11, "bold"),
                width=100,
                height=34,
            ).pack(side="left", padx=(0, 10))

        ctk.CTkLabel(
            hdr_row,
            text=f"🍾 05. FULL BOTTLE SALES  ({self.outlet_name})",
            font=("Segoe UI", 15, "bold"),
            text_color=ELECTRIC_BLUE,
        ).pack(side="left")

        ctk.CTkButton(
            hdr_row,
            text="✅ BOOK BOTTLE SALES",
            command=self.book_bottle_sales,
            fg_color="#0d2138",
            hover_color="#15365c",
            border_color=ELECTRIC_BLUE,
            border_width=2,
            text_color=ELECTRIC_BLUE,
            font=("Segoe UI", 13, "bold"),
            width=210,
            height=36,
            corner_radius=8,
        ).pack(side="right", padx=(10, 0))

        date_box = ctk.CTkFrame(hdr_row, fg_color="#071118", border_color=NEON_RED, border_width=1, corner_radius=8)
        date_box.pack(side="right")
        self.date_box = date_box

        ctk.CTkLabel(date_box, text="📅 DATE *:", font=("Segoe UI", 11, "bold"), text_color=NEON_GOLD).pack(side="left", padx=(8, 4), pady=4)
        self.date_display = ctk.CTkEntry(date_box, width=108, height=28, fg_color="#0c1a24", border_color=NEON_RED, text_color=NEON_RED, font=("Segoe UI", 11, "bold"), justify="center")
        self.date_display.insert(0, "SELECT DATE")
        self.date_display.configure(state="readonly")
        self.date_display.pack(side="left", padx=(0, 4), pady=4)

        ctk.CTkButton(
            date_box,
            text="PICK",
            command=lambda: NoBackDatePickerDialog(self, self.selected_date, self.on_date_picked),
            fg_color="#2b210a",
            hover_color="#473610",
            border_color=NEON_GOLD,
            border_width=1,
            text_color=NEON_GOLD,
            font=("Segoe UI", 11, "bold"),
            width=55,
            height=28,
        ).pack(side="left", padx=(0, 6), pady=4)

        entry_card = ctk.CTkFrame(self, fg_color=BG_CARD, border_color="#1e3a4c", border_width=1, corner_radius=10)
        entry_card.pack(fill="x", pady=(0, 6))

        entry_grid = ctk.CTkFrame(entry_card, fg_color="transparent")
        entry_grid.pack(fill="x", padx=10, pady=7)
        entry_grid.grid_columnconfigure(0, weight=3)
        entry_grid.grid_columnconfigure(1, weight=2)

        left_search = ctk.CTkFrame(entry_grid, fg_color="#071118", border_color="#1e3a4c", border_width=1, corner_radius=8)
        left_search.grid(row=0, column=0, sticky="nsew", padx=(0, 8))

        s_bar = ctk.CTkFrame(left_search, fg_color="transparent")
        s_bar.pack(fill="x", padx=8, pady=(6, 3))
        ctk.CTkLabel(s_bar, text="⚡ POWER SEARCH:", font=("Segoe UI", 11, "bold"), text_color=ELECTRIC_BLUE).pack(side="left", padx=(0, 6))

        self.item_search_entry = ctk.CTkEntry(
            s_bar,
            placeholder_text="Search Product Code, Name, or Category...",
            fg_color="#0c1a24",
            border_color=ELECTRIC_BLUE,
            text_color=TEXT_WHITE,
            height=28,
            font=("Segoe UI", 11),
        )
        self.item_search_entry.pack(side="left", fill="x", expand=True)
        self.item_search_entry.bind("<KeyRelease>", self.filter_product_list)

        sr_wrap = ctk.CTkFrame(left_search, fg_color="transparent", height=96)
        sr_wrap.pack(fill="x", padx=8, pady=(2, 6))
        sr_wrap.pack_propagate(False)

        sr_scroll = ttk.Scrollbar(sr_wrap, orient="vertical")
        self.search_tree = ttk.Treeview(
            sr_wrap,
            columns=("Code", "Type", "Name", "UOM", "Cost"),
            show="headings",
            style="StoreSearch.Treeview",
            yscrollcommand=sr_scroll.set,
            selectmode="browse",
        )
        sr_scroll.config(command=self.search_tree.yview)
        sr_scroll.pack(side="right", fill="y")
        self.search_tree.pack(side="left", fill="both", expand=True)

        for cid, htxt, w, al in [
            ("Code", "Product Code", 90, "center"),
            ("Type", "Type", 80, "w"),
            ("Name", "Product Name", 220, "w"),
            ("UOM", "UOM", 50, "center"),
            ("Cost", "Unit Cost", 80, "e"),
        ]:
            self.search_tree.heading(cid, text=htxt)
            self.search_tree.column(cid, width=w, anchor=al)

        bind_keyboard_search_navigation(self.item_search_entry, self.search_tree, self.on_product_picked)
        self.filter_product_list()

        right_input = ctk.CTkFrame(entry_grid, fg_color="#071118", border_color=ELECTRIC_BLUE, border_width=1, corner_radius=8)
        right_input.grid(row=0, column=1, sticky="nsew")

        ctk.CTkLabel(right_input, text="FULL SEALED BOTTLE / CAN SALES ONLY", font=("Segoe UI", 11, "bold"), text_color=ELECTRIC_BLUE).pack(anchor="w", padx=10, pady=(6, 2))

        self.picked_info_lbl = ctk.CTkLabel(
            right_input,
            text="← Search + ↓/↑ + Enter (or Click an item)",
            font=("Segoe UI", 11, "bold"),
            text_color=NEON_GOLD,
            wraplength=360,
            justify="left",
        )
        self.picked_info_lbl.pack(anchor="w", padx=10, pady=(0, 6))

        qty_row = ctk.CTkFrame(right_input, fg_color="transparent")
        qty_row.pack(fill="x", padx=10, pady=(0, 8))

        uom_col = ctk.CTkFrame(qty_row, fg_color="transparent")
        uom_col.pack(side="left", padx=(0, 10))
        ctk.CTkLabel(uom_col, text="UOM:", font=("Segoe UI", 10, "bold"), text_color=TEXT_SILVER).pack(anchor="w")
        self.uom_display = ctk.CTkEntry(uom_col, width=70, height=34, fg_color="#0c1a24", border_color="#2a485c", text_color=ELECTRIC_BLUE, font=("Segoe UI", 12, "bold"), justify="center")
        self.uom_display.insert(0, "BTL")
        self.uom_display.configure(state="readonly")
        self.uom_display.pack(pady=(2, 0))

        q_col = ctk.CTkFrame(qty_row, fg_color="transparent")
        q_col.pack(side="left", padx=(0, 10))
        ctk.CTkLabel(q_col, text="Bottles Sold (Whole):", font=("Segoe UI", 10, "bold"), text_color=TEXT_SILVER).pack(anchor="w")
        self.qty_entry = ctk.CTkEntry(q_col, placeholder_text="e.g. 2", width=110, height=34, fg_color="#0c1a24", border_color=ELECTRIC_BLUE, border_width=2, text_color=TEXT_WHITE, font=("Segoe UI", 13, "bold"), justify="right")
        self.qty_entry.pack(pady=(2, 0))
        self.qty_entry.bind("<Return>", lambda e: self.add_to_staging_list())
        self.qty_entry.bind("<Escape>", lambda e: (self.item_search_entry.focus_set(), "break")[1])

        btn_col = ctk.CTkFrame(qty_row, fg_color="transparent")
        btn_col.pack(side="left", fill="x", expand=True)
        ctk.CTkLabel(btn_col, text=" ", font=("Segoe UI", 10)).pack()
        ctk.CTkButton(
            btn_col,
            text="➕ ADD SALE",
            command=self.add_to_staging_list,
            fg_color="#0d2138",
            hover_color="#15365c",
            border_color=ELECTRIC_BLUE,
            border_width=2,
            text_color=ELECTRIC_BLUE,
            font=("Segoe UI", 12, "bold"),
            height=34,
        ).pack(fill="x", pady=(2, 0))

        stage_card = ctk.CTkFrame(self, fg_color=BG_CARD, border_color=ELECTRIC_BLUE, border_width=2, corner_radius=10)
        stage_card.pack(fill="both", expand=True)

        stage_hdr = ctk.CTkFrame(stage_card, fg_color="transparent")
        stage_hdr.pack(fill="x", padx=12, pady=(6, 3))

        ctk.CTkLabel(stage_hdr, text="📋 FULL BOTTLE SALES CROSS-CHECK LIST (VERIFY BEFORE BOOKING)", font=("Segoe UI", 13, "bold"), text_color=ELECTRIC_BLUE).pack(side="left")
        ctk.CTkButton(
            stage_hdr,
            text="🗑 REMOVE ROW",
            command=self.remove_staged_row,
            fg_color="#2e1118",
            hover_color="#4a1925",
            border_color=NEON_RED,
            border_width=1,
            text_color=NEON_RED,
            font=("Segoe UI", 10, "bold"),
            width=120,
            height=26,
        ).pack(side="right")

        st_wrap = ctk.CTkFrame(stage_card, fg_color="transparent")
        st_wrap.pack(fill="both", expand=True, padx=12, pady=(2, 4))

        st_scroll = ttk.Scrollbar(st_wrap, orient="vertical")
        stage_cols = ("Date", "Code", "Type", "Name", "UOM", "Qty", "Unit_Cost", "Total_LKR")
        self.stage_tree = ttk.Treeview(st_wrap, columns=stage_cols, show="headings", style="StoreSearch.Treeview", yscrollcommand=st_scroll.set, selectmode="browse")
        st_scroll.config(command=self.stage_tree.yview)
        st_scroll.pack(side="right", fill="y")
        self.stage_tree.pack(side="left", fill="both", expand=True)

        for col_k, h_txt, w, al in [
            ("Date", "Date", 90, "center"),
            ("Code", "Product Code", 105, "center"),
            ("Type", "Type", 95, "w"),
            ("Name", "Product Name", 260, "w"),
            ("UOM", "UOM", 60, "center"),
            ("Qty", "Sold Qty", 85, "e"),
            ("Unit_Cost", "Unit Cost (LKR)", 110, "e"),
            ("Total_LKR", "Cost Value (LKR)", 125, "e"),
        ]:
            self.stage_tree.heading(col_k, text=h_txt)
            self.stage_tree.column(col_k, width=w, anchor=al)

        footer = ctk.CTkFrame(stage_card, fg_color="#091620", corner_radius=8, height=38)
        footer.pack(fill="x", padx=12, pady=(2, 8))
        footer.pack_propagate(False)

        self.stage_summary_lbl = ctk.CTkLabel(
            footer,
            text="ITEMS IN LIST: 0   |   TOTAL FULL BOTTLES SOLD: 0.00   |   TOTAL COST VALUE: 0.00 LKR",
            font=("Segoe UI", 12, "bold"),
            text_color=ELECTRIC_BLUE,
        )
        self.stage_summary_lbl.pack(side="left", padx=12)

    def on_date_picked(self, new_date: datetime.date):
        if new_date < datetime.date.today():
            messagebox.showerror("Back-Date Blocked", "Back-dated sales entries are strictly prohibited!")
            return
        self.selected_date = new_date
        self.date_confirmed = True
        self.date_box.configure(border_color=NEON_GREEN)
        self.date_display.configure(state="normal", text_color=NEON_GREEN, border_color=NEON_GREEN)
        self.date_display.delete(0, "end")
        self.date_display.insert(0, self.selected_date.strftime("%Y-%m-%d"))
        self.date_display.configure(state="readonly")
        for item in self.staged_items:
            item["date"] = self.selected_date.strftime("%Y-%m-%d")
        self.refresh_staging_table()

    def filter_product_list(self, event=None):
        if event and event.keysym in ("Up", "Down", "KP_Up", "KP_Down", "Return", "KP_Enter", "Left", "Right", "Tab", "Escape"):
            return
        for i in self.search_tree.get_children():
            self.search_tree.delete(i)
        q = self.item_search_entry.get().strip().lower()
        soh_map = get_outlet_soh_map(self.outlet_name)
        for prod in self.products_list:
            if soh_map.get(prod["code"], 0.0) <= 0:
                continue
            blob = f"{prod['code']} {prod['type']} {prod['name']}".lower()
            if q and q not in blob:
                continue
            self.search_tree.insert("", "end", values=(prod["code"], prod["type"], prod["name"], prod["uom"], f"{prod['cost']:,.2f}"))

    def on_product_picked(self, event):
        sel = self.search_tree.selection()
        if not sel:
            return
        code = self.search_tree.item(sel[0], "values")[0]
        for prod in self.products_list:
            if prod["code"] == code:
                self.selected_product = prod
                break
        if self.selected_product:
            self.picked_info_lbl.configure(
                text=f"✔ {self.selected_product['code']} — {self.selected_product['name']} ({self.selected_product['type']}) | Cost: {self.selected_product['cost']:,.2f}"
            )
            self.uom_display.configure(state="normal")
            self.uom_display.delete(0, "end")
            self.uom_display.insert(0, self.selected_product["uom"])
            self.uom_display.configure(state="readonly")
            self.qty_entry.delete(0, "end")
            self.qty_entry.focus_set()

    def add_to_staging_list(self):
        if not self.selected_product:
            messagebox.showwarning("Select Product", "Please search and select a product first.")
            return
        raw_qty = self.qty_entry.get().strip().replace(",", "")
        try:
            qty_val = float(raw_qty)
        except ValueError:
            messagebox.showerror("Invalid Quantity", "Please enter a valid numeric quantity.")
            return
        if qty_val <= 0 or not qty_val.is_integer():
            messagebox.showwarning("Full Bottles Only", "Full Bottle Sales accepts whole sealed units only (1, 2, 3...). Use Shot/Cocktail Sales for pours.")
            return

        qty_int = int(qty_val)
        soh_map = get_outlet_soh_map(self.outlet_name)
        cur_soh = soh_map.get(self.selected_product["code"], 0.0)

        if not validate_negative_transaction(
            self.selected_product["name"], cur_soh, qty_int, tx_type="FULL BOTTLE SALE"
        ):
            return

        if not validate_outlier_alert(
            self.selected_product["name"], qty_int, cur_soh, tx_type="FULL BOTTLE SALE", max_normal_qty=10.0
        ):
            return

        date_str = self.selected_date.strftime("%Y-%m-%d") if self.date_confirmed and self.selected_date else "PENDING"
        code = self.selected_product["code"]

        merged = False
        for existing in self.staged_items:
            if existing["code"] == code:
                existing["qty"] += qty_int
                existing["total_val"] = round(existing["qty"] * existing["cost"], 2)
                merged = True
                break
        if not merged:
            self.staged_items.append({
                "date": date_str,
                "code": code,
                "type": self.selected_product["type"],
                "name": self.selected_product["name"],
                "uom": self.selected_product["uom"],
                "qty": qty_int,
                "cost": self.selected_product["cost"],
                "total_val": round(qty_int * self.selected_product["cost"], 2),
            })
        self.refresh_staging_table()
        self.qty_entry.delete(0, "end")
        self.item_search_entry.focus_set()

    def remove_staged_row(self):
        sel = self.stage_tree.selection()
        if not sel:
            return
        idx = self.stage_tree.index(sel[0])
        if 0 <= idx < len(self.staged_items):
            self.staged_items.pop(idx)
            self.refresh_staging_table()

    def refresh_staging_table(self):
        for i in self.stage_tree.get_children():
            self.stage_tree.delete(i)
        tot_units = 0
        tot_lkr = 0.0
        for item in self.staged_items:
            self.stage_tree.insert("", "end", values=(
                item["date"], item["code"], item["type"], item["name"], item["uom"],
                f"{item['qty']:.2f}", f"{item['cost']:,.2f}", f"{item['total_val']:,.2f}",
            ))
            tot_units += item["qty"]
            tot_lkr += item["total_val"]
        self.stage_summary_lbl.configure(
            text=f"ITEMS IN LIST: {len(self.staged_items)}   |   TOTAL FULL BOTTLES SOLD: {tot_units:.2f}   |   TOTAL COST VALUE: {tot_lkr:,.2f} LKR"
        )

    def book_bottle_sales(self):
        if not self.date_confirmed or self.selected_date is None:
            messagebox.showwarning("Date Required", "⚠️ Transaction Date is compulsory!\nPlease click 'PICK' and select a valid date before booking.")
            return
        if not self.staged_items:
            messagebox.showwarning("Empty List", "Add at least one item before booking.")
            return
        if self.selected_date < datetime.date.today():
            messagebox.showerror("Back-Date Voided", "Back-dated transactions are strictly blocked!")
            return

        date_str = self.selected_date.strftime("%Y-%m-%d")
        tot_lkr = sum(x["total_val"] for x in self.staged_items)
        if not messagebox.askyesno(
            "Confirm Full Bottle Sales",
            f"Book {len(self.staged_items)} Full Bottle Sale item(s) for {self.outlet_name} on {date_str}?\nTotal Cost Value: {tot_lkr:,.2f} LKR",
        ):
            return

        user_tag = f"{self.user_info.get('full_name', 'Bartender')} ({self.user_info.get('emp_no', '')})"
        now_ts = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        log_records = []

        for idx, item in enumerate(self.staged_items, start=1):
            update_movement_column(date_str, self.outlet_name, item["code"], "BTL_Sales", float(item["qty"]), user_tag)
            log_records.append({
                "Tx_ID": f"BTL-{datetime.datetime.now().strftime('%Y%m%d%H%M%S')}-{idx}",
                "Date": date_str,
                "Outlet": self.outlet_name,
                "Tx_Type": "05. Full Bottle Sales",
                "Item_Code": item["code"],
                "Item_Name": item["name"],
                "UOM": item["uom"],
                "Qty_UOM": f"{item['qty']:.2f}",
                "Unit_Cost_LKR": f"{item['cost']:.2f}",
                "Total_Value_LKR": f"{item['total_val']:.2f}",
                "Entered_By": user_tag,
                "Booked_Timestamp": now_ts,
            })

        append_transaction_logs(log_records)
        self.staged_items.clear()
        self.refresh_staging_table()
        messagebox.showinfo("Sales Booked", f"✅ Full Bottle Sales booked for {date_str} and updated in DBR Summary!")


# =============================================================================
# 06 & 07. SHARED INGREDIENT POUR SALES VIEW (SINGLE 25ML / DOUBLE 50ML)
# =============================================================================
class PourSalesBaseView(ctk.CTkFrame):
    """Poka-Yoke Ingredient Pour Sales (Single = 25ml / Double = 50ml) with S/D Shortcuts & Compulsory Date."""

    def __init__(
        self,
        parent,
        outlet_name: str,
        user_info: dict,
        on_back,
        title_text: str,
        tx_type_label: str,
        tx_prefix: str,
        movement_col: str,
        accent_color: str,
        btn_bg: str,
        btn_hover: str,
    ):
        super().__init__(parent, fg_color=BG_DARK, corner_radius=0)
        self.pack(fill="both", expand=True, padx=16, pady=(2, 8))

        self.outlet_name = outlet_name
        self.user_info = user_info or {}
        self.on_back = on_back
        self.title_text = title_text
        self.tx_type_label = tx_type_label
        self.tx_prefix = tx_prefix
        self.movement_col = movement_col
        self.accent_color = accent_color
        self.btn_bg = btn_bg
        self.btn_hover = btn_hover

        self.selected_date: datetime.date | None = None
        self.date_confirmed: bool = False
        self.products_list: list[dict] = []
        self.selected_product: dict | None = None
        self.shot_ml: int = 25
        self.staged_items: list[dict] = []

        self.load_active_products()
        self.build_ui()

    def load_active_products(self):
        df = load_products_df()
        if not df.empty and "Status" in df.columns:
            df = df[df["Status"] != "Inactive"].copy()
        records = []
        for _, r in df.iterrows():
            try:
                cost = float(str(r.get("Unit_Cost_LKR", "0")).replace(",", "") or 0)
            except ValueError:
                cost = 0.0
            try:
                cap = float(str(r.get("Capacity_ML", "750")).replace(",", "") or 750)
                if cap <= 0:
                    cap = 750.0
            except ValueError:
                cap = 750.0
            records.append({
                "code": str(r.get("Item_Code", "")).strip().upper(),
                "type": str(r.get("Category", "")).strip(),
                "name": str(r.get("Item_Name", "")).strip(),
                "uom": str(r.get("UOM", "BTL")).strip() or "BTL",
                "cap_ml": cap,
                "cost": cost,
            })
        self.products_list = records

    def build_ui(self):
        top_bar = ctk.CTkFrame(self, fg_color=BG_CARD, border_color=self.accent_color, border_width=2, corner_radius=10)
        top_bar.pack(fill="x", pady=(0, 6))

        hdr_row = ctk.CTkFrame(top_bar, fg_color="transparent")
        hdr_row.pack(fill="x", padx=12, pady=7)

        if self.on_back:
            ctk.CTkButton(
                hdr_row,
                text="← TX MENU",
                command=self.on_back,
                fg_color="#122b3d",
                hover_color="#1b415c",
                border_color=NEON_CYAN,
                border_width=1,
                text_color=NEON_CYAN,
                font=("Segoe UI", 11, "bold"),
                width=100,
                height=34,
            ).pack(side="left", padx=(0, 10))

        ctk.CTkLabel(
            hdr_row,
            text=f"{self.title_text}  ({self.outlet_name})",
            font=("Segoe UI", 15, "bold"),
            text_color=self.accent_color,
        ).pack(side="left")

        ctk.CTkButton(
            hdr_row,
            text="✅ BOOK POUR SALES",
            command=self.book_pour_sales,
            fg_color=self.btn_bg,
            hover_color=self.btn_hover,
            border_color=self.accent_color,
            border_width=2,
            text_color=self.accent_color,
            font=("Segoe UI", 13, "bold"),
            width=205,
            height=36,
            corner_radius=8,
        ).pack(side="right", padx=(10, 0))

        date_box = ctk.CTkFrame(hdr_row, fg_color="#071118", border_color=NEON_RED, border_width=1, corner_radius=8)
        date_box.pack(side="right")
        self.date_box = date_box

        ctk.CTkLabel(date_box, text="📅 DATE *:", font=("Segoe UI", 11, "bold"), text_color=NEON_GOLD).pack(side="left", padx=(8, 4), pady=4)
        self.date_display = ctk.CTkEntry(date_box, width=108, height=28, fg_color="#0c1a24", border_color=NEON_RED, text_color=NEON_RED, font=("Segoe UI", 11, "bold"), justify="center")
        self.date_display.insert(0, "SELECT DATE")
        self.date_display.configure(state="readonly")
        self.date_display.pack(side="left", padx=(0, 4), pady=4)

        ctk.CTkButton(
            date_box,
            text="PICK",
            command=lambda: NoBackDatePickerDialog(self, self.selected_date, self.on_date_picked),
            fg_color="#2b210a",
            hover_color="#473610",
            border_color=NEON_GOLD,
            border_width=1,
            text_color=NEON_GOLD,
            font=("Segoe UI", 11, "bold"),
            width=55,
            height=28,
        ).pack(side="left", padx=(0, 6), pady=4)

        entry_card = ctk.CTkFrame(self, fg_color=BG_CARD, border_color="#1e3a4c", border_width=1, corner_radius=10)
        entry_card.pack(fill="x", pady=(0, 6))

        entry_grid = ctk.CTkFrame(entry_card, fg_color="transparent")
        entry_grid.pack(fill="x", padx=10, pady=7)
        entry_grid.grid_columnconfigure(0, weight=3)
        entry_grid.grid_columnconfigure(1, weight=3)

        left_search = ctk.CTkFrame(entry_grid, fg_color="#071118", border_color="#1e3a4c", border_width=1, corner_radius=8)
        left_search.grid(row=0, column=0, sticky="nsew", padx=(0, 8))

        s_bar = ctk.CTkFrame(left_search, fg_color="transparent")
        s_bar.pack(fill="x", padx=8, pady=(6, 3))
        ctk.CTkLabel(s_bar, text="⚡ POWER SEARCH:", font=("Segoe UI", 11, "bold"), text_color=self.accent_color).pack(side="left", padx=(0, 6))

        self.item_search_entry = ctk.CTkEntry(
            s_bar,
            placeholder_text="Search Product Code, Name, or Category...",
            fg_color="#0c1a24",
            border_color=self.accent_color,
            text_color=TEXT_WHITE,
            height=28,
            font=("Segoe UI", 11),
        )
        self.item_search_entry.pack(side="left", fill="x", expand=True)
        self.item_search_entry.bind("<KeyRelease>", self.filter_product_list)

        sr_wrap = ctk.CTkFrame(left_search, fg_color="transparent", height=106)
        sr_wrap.pack(fill="x", padx=8, pady=(2, 6))
        sr_wrap.pack_propagate(False)

        sr_scroll = ttk.Scrollbar(sr_wrap, orient="vertical")
        self.search_tree = ttk.Treeview(
            sr_wrap,
            columns=("Code", "Name", "UOM", "Cap", "Cost"),
            show="headings",
            style="StoreSearch.Treeview",
            yscrollcommand=sr_scroll.set,
            selectmode="browse",
        )
        sr_scroll.config(command=self.search_tree.yview)
        sr_scroll.pack(side="right", fill="y")
        self.search_tree.pack(side="left", fill="both", expand=True)

        for cid, htxt, w, al in [
            ("Code", "Code", 85, "center"),
            ("Name", "Product Name", 215, "w"),
            ("UOM", "UOM", 48, "center"),
            ("Cap", "Cap(ML)", 65, "e"),
            ("Cost", "Unit Cost", 78, "e"),
        ]:
            self.search_tree.heading(cid, text=htxt)
            self.search_tree.column(cid, width=w, anchor=al)

        bind_keyboard_search_navigation(self.item_search_entry, self.search_tree, self.on_product_picked)
        self.filter_product_list()

        right_input = ctk.CTkFrame(entry_grid, fg_color="#071118", border_color=self.accent_color, border_width=1, corner_radius=8)
        right_input.grid(row=0, column=1, sticky="nsew")

        ctk.CTkLabel(
            right_input,
            text="INGREDIENT POUR ENTRY (SINGLE 25ML / DOUBLE 50ML)",
            font=("Segoe UI", 11, "bold"),
            text_color=self.accent_color,
        ).pack(anchor="w", padx=10, pady=(6, 2))

        self.picked_info_lbl = ctk.CTkLabel(
            right_input,
            text="← Search + ↓/↑ + Enter (or Click an item)",
            font=("Segoe UI", 11, "bold"),
            text_color=NEON_GOLD,
            wraplength=420,
            justify="left",
        )
        self.picked_info_lbl.pack(anchor="w", padx=10, pady=(0, 6))

        toggle_row = ctk.CTkFrame(right_input, fg_color="transparent")
        toggle_row.pack(fill="x", padx=10, pady=(0, 6))

        ctk.CTkLabel(toggle_row, text="1. Pour Size:", font=("Segoe UI", 10, "bold"), text_color=TEXT_SILVER).pack(side="left", padx=(0, 8))

        self.single_btn = ctk.CTkButton(
            toggle_row,
            text="🥃 SINGLE (25 ML) [S]",
            command=lambda: self.set_shot_size(25),
            width=155,
            height=30,
            font=("Segoe UI", 11, "bold"),
            corner_radius=7,
        )
        self.single_btn.pack(side="left", padx=(0, 8))

        self.double_btn = ctk.CTkButton(
            toggle_row,
            text="🥃🥃 DOUBLE (50 ML) [D]",
            command=lambda: self.set_shot_size(50),
            width=165,
            height=30,
            font=("Segoe UI", 11, "bold"),
            corner_radius=7,
        )
        self.double_btn.pack(side="left")

        qty_row = ctk.CTkFrame(right_input, fg_color="transparent")
        qty_row.pack(fill="x", padx=10, pady=(0, 4))

        q_col = ctk.CTkFrame(qty_row, fg_color="transparent")
        q_col.pack(side="left", padx=(0, 10))
        ctk.CTkLabel(q_col, text="2. Shot Qty (Whole):", font=("Segoe UI", 10, "bold"), text_color=TEXT_SILVER).pack(anchor="w")
        self.qty_entry = ctk.CTkEntry(
            q_col,
            placeholder_text="e.g. 4",
            width=120,
            height=34,
            fg_color="#0c1a24",
            border_color=self.accent_color,
            border_width=2,
            text_color=TEXT_WHITE,
            font=("Segoe UI", 13, "bold"),
            justify="right",
        )
        self.qty_entry.pack(pady=(2, 0))
        self.qty_entry.bind("<KeyRelease>", self.on_qty_keyrelease)
        self.qty_entry.bind("<Return>", lambda e: self.add_to_staging_list())
        self.qty_entry.bind("<Escape>", lambda e: (self.item_search_entry.focus_set(), "break")[1])

        btn_col = ctk.CTkFrame(qty_row, fg_color="transparent")
        btn_col.pack(side="left", fill="x", expand=True)
        ctk.CTkLabel(btn_col, text=" ", font=("Segoe UI", 10)).pack()
        ctk.CTkButton(
            btn_col,
            text="➕ ADD TO LIST",
            command=self.add_to_staging_list,
            fg_color=self.btn_bg,
            hover_color=self.btn_hover,
            border_color=self.accent_color,
            border_width=2,
            text_color=self.accent_color,
            font=("Segoe UI", 12, "bold"),
            height=34,
        ).pack(fill="x", pady=(2, 0))

        self.conversion_preview_lbl = ctk.CTkLabel(
            right_input,
            text="Live Preview: 0 Single (25ml) = 0 ml → 0.00 BTL",
            font=("Segoe UI", 11, "bold"),
            text_color=NEON_GREEN,
        )
        self.conversion_preview_lbl.pack(anchor="w", padx=10, pady=(2, 6))

        self.set_shot_size(25)

        stage_card = ctk.CTkFrame(self, fg_color=BG_CARD, border_color=self.accent_color, border_width=2, corner_radius=10)
        stage_card.pack(fill="both", expand=True)

        stage_hdr = ctk.CTkFrame(stage_card, fg_color="transparent")
        stage_hdr.pack(fill="x", padx=12, pady=(6, 3))

        ctk.CTkLabel(stage_hdr, text=f"📋 {self.tx_type_label.upper()} CROSS-CHECK LIST (VERIFY BEFORE BOOKING)", font=("Segoe UI", 13, "bold"), text_color=self.accent_color).pack(side="left")
        ctk.CTkButton(
            stage_hdr,
            text="🗑 REMOVE ROW",
            command=self.remove_staged_row,
            fg_color="#2e1118",
            hover_color="#4a1925",
            border_color=NEON_RED,
            border_width=1,
            text_color=NEON_RED,
            font=("Segoe UI", 10, "bold"),
            width=120,
            height=26,
        ).pack(side="right")

        st_wrap = ctk.CTkFrame(stage_card, fg_color="transparent")
        st_wrap.pack(fill="both", expand=True, padx=12, pady=(2, 4))

        st_scroll = ttk.Scrollbar(st_wrap, orient="vertical")
        stage_cols = ("Date", "Code", "Name", "Shot_Type", "Shots_Qty", "Total_ML", "BTL_Deducted", "Cost_LKR")
        self.stage_tree = ttk.Treeview(st_wrap, columns=stage_cols, show="headings", style="StoreSearch.Treeview", yscrollcommand=st_scroll.set, selectmode="browse")
        st_scroll.config(command=self.stage_tree.yview)
        st_scroll.pack(side="right", fill="y")
        self.stage_tree.pack(side="left", fill="both", expand=True)

        for col_k, h_txt, w, al in [
            ("Date", "Date", 88, "center"),
            ("Code", "Code", 85, "center"),
            ("Name", "Product Name", 230, "w"),
            ("Shot_Type", "Pour Type", 115, "center"),
            ("Shots_Qty", "Shots Qty", 78, "e"),
            ("Total_ML", "Total ML", 80, "e"),
            ("BTL_Deducted", "BTL Deducted", 95, "e"),
            ("Cost_LKR", "Cost Value (LKR)", 115, "e"),
        ]:
            self.stage_tree.heading(col_k, text=h_txt)
            self.stage_tree.column(col_k, width=w, anchor=al)

        footer = ctk.CTkFrame(stage_card, fg_color="#091620", corner_radius=8, height=38)
        footer.pack(fill="x", padx=12, pady=(2, 8))
        footer.pack_propagate(False)

        self.stage_summary_lbl = ctk.CTkLabel(
            footer,
            text="ROWS: 0   |   TOTAL SHOTS: 0   |   TOTAL ML: 0 ml   |   TOTAL BTL: 0.00   |   COST VALUE: 0.00 LKR",
            font=("Segoe UI", 12, "bold"),
            text_color=self.accent_color,
        )
        self.stage_summary_lbl.pack(side="left", padx=12)

    def set_shot_size(self, ml_val: int):
        self.shot_ml = ml_val
        if ml_val == 25:
            self.single_btn.configure(fg_color=NEON_GREEN, text_color="#061017", border_color=NEON_GREEN, border_width=2)
            self.double_btn.configure(fg_color="#0c1a24", text_color=TEXT_SILVER, border_color="#2a485c", border_width=1)
        else:
            self.double_btn.configure(fg_color=NEON_GOLD, text_color="#061017", border_color=NEON_GOLD, border_width=2)
            self.single_btn.configure(fg_color="#0c1a24", text_color=TEXT_SILVER, border_color="#2a485c", border_width=1)
        self.update_live_preview()
        if self.selected_product:
            self.qty_entry.focus_set()

    def on_qty_keyrelease(self, event=None):
        if event and event.keysym.lower() == "s":
            cur = self.qty_entry.get().replace("s", "").replace("S", "")
            self.qty_entry.delete(0, "end")
            self.qty_entry.insert(0, cur)
            self.set_shot_size(25)
            return
        elif event and event.keysym.lower() == "d":
            cur = self.qty_entry.get().replace("d", "").replace("D", "")
            self.qty_entry.delete(0, "end")
            self.qty_entry.insert(0, cur)
            self.set_shot_size(50)
            return
        self.update_live_preview()

    def update_live_preview(self):
        shot_label = "Single (25ml)" if self.shot_ml == 25 else "Double (50ml)"
        try:
            qty_val = int(self.qty_entry.get().strip() or 0)
        except ValueError:
            self.conversion_preview_lbl.configure(
                text="⛔ Enter whole numbers only (e.g. 1, 2, 5, 10)",
                text_color=NEON_RED,
            )
            return

        total_ml = max(0, qty_val) * self.shot_ml
        cap = self.selected_product["cap_ml"] if self.selected_product else 750.0
        uom = self.selected_product["uom"] if self.selected_product else "BTL"
        btl_val = round(total_ml / cap, 2) if cap > 0 else 0.0

        if total_ml >= 2000:
            self.conversion_preview_lbl.configure(
                text=f"⚠️ HIGH POUR CHECK: {qty_val} × {shot_label} = {total_ml:,} ml → {btl_val:.2f} {uom}!",
                text_color=NEON_RED,
            )
        else:
            self.conversion_preview_lbl.configure(
                text=f"✔ Live Preview: {qty_val} × {shot_label} = {total_ml:,} ml ({int(cap)}ml) → {btl_val:.2f} {uom}",
                text_color=NEON_GREEN,
            )

    def on_date_picked(self, new_date: datetime.date):
        if new_date < datetime.date.today():
            messagebox.showerror("Back-Date Blocked", "Back-dated entries are strictly prohibited!")
            return
        self.selected_date = new_date
        self.date_confirmed = True
        self.date_box.configure(border_color=NEON_GREEN)
        self.date_display.configure(state="normal", text_color=NEON_GREEN, border_color=NEON_GREEN)
        self.date_display.delete(0, "end")
        self.date_display.insert(0, self.selected_date.strftime("%Y-%m-%d"))
        self.date_display.configure(state="readonly")
        for item in self.staged_items:
            item["date"] = self.selected_date.strftime("%Y-%m-%d")
        self.refresh_staging_table()

    def filter_product_list(self, event=None):
        if event and event.keysym in ("Up", "Down", "KP_Up", "KP_Down", "Return", "KP_Enter", "Left", "Right", "Tab", "Escape"):
            return
        for i in self.search_tree.get_children():
            self.search_tree.delete(i)
        q = self.item_search_entry.get().strip().lower()
        soh_map = get_outlet_soh_map(self.outlet_name)
        for prod in self.products_list:
            if soh_map.get(prod["code"], 0.0) <= 0:
                continue
            blob = f"{prod['code']} {prod['type']} {prod['name']}".lower()
            if q and q not in blob:
                continue
            self.search_tree.insert("", "end", values=(prod["code"], prod["name"], prod["uom"], f"{prod['cap_ml']:.0f}", f"{prod['cost']:,.2f}"))

    def on_product_picked(self, event):
        sel = self.search_tree.selection()
        if not sel:
            return
        code = self.search_tree.item(sel[0], "values")[0]
        for prod in self.products_list:
            if prod["code"] == code:
                self.selected_product = prod
                break
        if self.selected_product:
            self.picked_info_lbl.configure(
                text=f"✔ {self.selected_product['code']} — {self.selected_product['name']}  |  1 {self.selected_product['uom']} = {self.selected_product['cap_ml']:.0f} ML"
            )
            self.qty_entry.delete(0, "end")
            self.update_live_preview()
            self.qty_entry.focus_set()

    def add_to_staging_list(self):
        if not self.selected_product:
            messagebox.showwarning("Select Product", "Please search and select an ingredient first.")
            return

        raw_qty = self.qty_entry.get().strip().replace(",", "")
        try:
            qty_float = float(raw_qty)
        except ValueError:
            messagebox.showerror("Invalid Quantity", "Enter a valid whole number of shots.")
            return

        if qty_float <= 0 or not qty_float.is_integer():
            messagebox.showwarning("Whole Numbers Only", "Shot quantity must be a positive whole number (1, 2, 3...).")
            return

        qty_int = int(qty_float)
        cap = self.selected_product["cap_ml"]
        total_ml = qty_int * self.shot_ml
        btl_deducted = round(total_ml / cap, 2)
        total_val = round(btl_deducted * self.selected_product["cost"], 2)
        shot_label = "Single (25ml)" if self.shot_ml == 25 else "Double (50ml)"
        date_str = self.selected_date.strftime("%Y-%m-%d") if self.date_confirmed and self.selected_date else "PENDING"
        code = self.selected_product["code"]

        soh_map = get_outlet_soh_map(self.outlet_name)
        cur_soh = soh_map.get(code, 0.0)
        if not validate_negative_transaction(
            self.selected_product["name"], cur_soh, btl_deducted, tx_type=self.tx_type_label
        ):
            return

        if total_ml >= 2000:
            if not messagebox.askyesno(
                "High Pour Warning",
                f"You entered {qty_int} × {shot_label} = {total_ml:,} ml ({btl_deducted:.2f} {self.selected_product['uom']}).\n"
                f"Are you sure this quantity is correct?",
            ):
                return

        merged = False
        for existing in self.staged_items:
            if existing["code"] == code and existing["shot_ml"] == self.shot_ml:
                existing["shots_qty"] += qty_int
                existing["total_ml"] = existing["shots_qty"] * existing["shot_ml"]
                existing["btl_deducted"] = round(existing["total_ml"] / cap, 2)
                existing["total_val"] = round(existing["btl_deducted"] * existing["cost"], 2)
                merged = True
                break

        if not merged:
            self.staged_items.append({
                "date": date_str,
                "code": code,
                "name": self.selected_product["name"],
                "uom": self.selected_product["uom"],
                "cap_ml": cap,
                "shot_ml": self.shot_ml,
                "shot_label": shot_label,
                "shots_qty": qty_int,
                "total_ml": total_ml,
                "btl_deducted": btl_deducted,
                "cost": self.selected_product["cost"],
                "total_val": total_val,
            })

        self.refresh_staging_table()
        self.qty_entry.delete(0, "end")
        self.update_live_preview()
        self.item_search_entry.focus_set()

    def remove_staged_row(self):
        sel = self.stage_tree.selection()
        if not sel:
            return
        idx = self.stage_tree.index(sel[0])
        if 0 <= idx < len(self.staged_items):
            self.staged_items.pop(idx)
            self.refresh_staging_table()

    def refresh_staging_table(self):
        for i in self.stage_tree.get_children():
            self.stage_tree.delete(i)
        tot_shots = 0
        tot_ml = 0
        tot_btl = 0.0
        tot_lkr = 0.0
        for item in self.staged_items:
            self.stage_tree.insert("", "end", values=(
                item["date"], item["code"], item["name"], item["shot_label"],
                item["shots_qty"], f"{item['total_ml']:,}", f"{item['btl_deducted']:.2f}", f"{item['total_val']:,.2f}",
            ))
            tot_shots += item["shots_qty"]
            tot_ml += item["total_ml"]
            tot_btl += item["btl_deducted"]
            tot_lkr += item["total_val"]
        self.stage_summary_lbl.configure(
            text=f"ROWS: {len(self.staged_items)}   |   TOTAL SHOTS: {tot_shots}   |   TOTAL ML: {tot_ml:,} ml   |   TOTAL BTL: {tot_btl:.2f}   |   COST VALUE: {tot_lkr:,.2f} LKR"
        )

    def book_pour_sales(self):
        if not self.date_confirmed or self.selected_date is None:
            messagebox.showwarning("Date Required", "⚠️ Transaction Date is compulsory!\nPlease click 'PICK' and select a valid date before booking.")
            return
        if not self.staged_items:
            messagebox.showwarning("Empty List", "Add at least one item to the cross-check list before booking.")
            return
        if self.selected_date < datetime.date.today():
            messagebox.showerror("Back-Date Voided", "Back-dated transactions are strictly blocked!")
            return

        date_str = self.selected_date.strftime("%Y-%m-%d")
        tot_btl = sum(x["btl_deducted"] for x in self.staged_items)
        tot_lkr = sum(x["total_val"] for x in self.staged_items)
        if not messagebox.askyesno(
            f"Confirm {self.tx_type_label}",
            f"Book {len(self.staged_items)} row(s) for {self.outlet_name} on {date_str}?\n\n"
            f"Total Deducted: {tot_btl:.2f} BTL\nTotal Cost Value: {tot_lkr:,.2f} LKR",
        ):
            return

        user_tag = f"{self.user_info.get('full_name', 'Bartender')} ({self.user_info.get('emp_no', '')})"
        now_ts = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        log_records = []

        for idx, item in enumerate(self.staged_items, start=1):
            update_movement_column(date_str, self.outlet_name, item["code"], self.movement_col, item["btl_deducted"], user_tag)
            log_records.append({
                "Tx_ID": f"{self.tx_prefix}-{datetime.datetime.now().strftime('%Y%m%d%H%M%S')}-{idx}",
                "Date": date_str,
                "Outlet": self.outlet_name,
                "Tx_Type": f"{self.tx_type_label} [{item['shot_label']} x {item['shots_qty']}]",
                "Item_Code": item["code"],
                "Item_Name": item["name"],
                "UOM": item["uom"],
                "Qty_UOM": f"{item['btl_deducted']:.2f}",
                "Unit_Cost_LKR": f"{item['cost']:.2f}",
                "Total_Value_LKR": f"{item['total_val']:.2f}",
                "Entered_By": user_tag,
                "Booked_Timestamp": now_ts,
            })

        append_transaction_logs(log_records)
        self.staged_items.clear()
        self.refresh_staging_table()
        messagebox.showinfo("Booked Successfully", f"✅ {self.tx_type_label} booked for {date_str} and updated in DBR Summary!")


class ShotSalesView(PourSalesBaseView):
    """06. Shot Sales — Ingredient Pour Sales (Single 25ml / Double 50ml)."""

    def __init__(self, parent, outlet_name: str, user_info: dict = None, on_back=None):
        super().__init__(
            parent,
            outlet_name=outlet_name,
            user_info=user_info,
            on_back=on_back,
            title_text="🥃 06. SHOT SALES",
            tx_type_label="06. Shot Sales",
            tx_prefix="SHT",
            movement_col="Shot_Sales",
            accent_color=NEON_PURPLE,
            btn_bg="#211136",
            btn_hover="#351b57",
        )


class CocktailSalesView(PourSalesBaseView):
    """07. Cocktails Sales — Ingredient Pour Sales (Single 25ml / Double 50ml)."""

    def __init__(self, parent, outlet_name: str, user_info: dict = None, on_back=None):
        super().__init__(
            parent,
            outlet_name=outlet_name,
            user_info=user_info,
            on_back=on_back,
            title_text="🍸 07. COCKTAILS SALES",
            tx_type_label="07. Cocktails Sales",
            tx_prefix="CKT",
            movement_col="Cocktail_Sales",
            accent_color=NEON_PINK,
            btn_bg="#2e1022",
            btn_hover="#4a1937",
        )


# =============================================================================
# 02. TRANSACTION UPLOAD PANEL HUB (7 NEON COLOR CARDS)
# =============================================================================
class TransactionUploadHubView(ctk.CTkFrame):
    """02. Transaction Upload Panel — 7 Distinct Neon Color Buttons for Each Transaction Type."""

    def __init__(self, parent, outlet_name: str, user_info: dict = None):
        super().__init__(parent, fg_color=BG_DARK, corner_radius=0)
        self.pack(fill="both", expand=True, padx=26, pady=(6, 16))

        self.outlet_name = outlet_name
        self.user_info = user_info or {}
        self.show_menu()

    def clear_inner(self):
        for w in self.winfo_children():
            w.destroy()

    def show_menu(self):
        self.clear_inner()

        hdr = ctk.CTkFrame(self, fg_color="transparent")
        hdr.pack(fill="x", pady=(2, 12))

        ctk.CTkLabel(
            hdr,
            text=f"📤 {self.outlet_name} — 02. TRANSACTION UPLOAD PANEL",
            font=("Segoe UI", 22, "bold"),
            text_color=NEON_GREEN,
        ).pack()

        ctk.CTkLabel(
            hdr,
            text="Select a Transaction Category below to enter and book daily beverage movements",
            font=("Segoe UI", 13),
            text_color=TEXT_SILVER,
        ).pack(pady=(3, 0))

        grid_box = ctk.CTkFrame(
            self,
            fg_color="#08121a",
            border_color="#163245",
            border_width=1,
            corner_radius=16,
        )
        grid_box.pack(fill="both", expand=True, padx=10, pady=(4, 6))

        for c in range(4):
            grid_box.grid_columnconfigure(c, weight=1, uniform="tx_cards")
        for r in range(2):
            grid_box.grid_rowconfigure(r, weight=1, uniform="tx_rows")

        tx_types = [
            {
                "key": "01",
                "icon": "📦",
                "title": "01. From Beverage\nStore",
                "sub": "Main Store Full-Unit Issues",
                "accent": NEON_CYAN,
                "bg": "#0b2533",
                "hover": "#133d54",
            },
            {
                "key": "02",
                "icon": "📥",
                "title": "02. From Outlet\nTransfer In",
                "sub": "Accept / Enter Inter-Bar Stock",
                "accent": NEON_GREEN,
                "bg": "#0c2b21",
                "hover": "#144737",
            },
            {
                "key": "03",
                "icon": "📤",
                "title": "03. To Outlet\nTransfer Out",
                "sub": "Dispatch Full + Loose ML Stock",
                "accent": NEON_GOLD,
                "bg": "#2b2009",
                "hover": "#45330e",
            },
            {
                "key": "04",
                "icon": "⚠️",
                "title": "04. Inventory\nWrite Off",
                "sub": "Breakage, Spoilage & Wastage",
                "accent": NEON_RED,
                "bg": "#2b0d15",
                "hover": "#471522",
            },
            {
                "key": "05",
                "icon": "🍾",
                "title": "05. Full Bottle\nSales",
                "sub": "Direct Sealed Bottle Sales",
                "accent": ELECTRIC_BLUE,
                "bg": "#0d2138",
                "hover": "#15365c",
            },
            {
                "key": "06",
                "icon": "🥃",
                "title": "06. Shot\nSales",
                "sub": "Single (25ml) / Double (50ml)",
                "accent": NEON_PURPLE,
                "bg": "#211136",
                "hover": "#351b57",
            },
            {
                "key": "07",
                "icon": "🍸",
                "title": "07. Cocktails\nSales",
                "sub": "Single (25ml) / Double (50ml)",
                "accent": NEON_PINK,
                "bg": "#2e1022",
                "hover": "#4a1937",
            },
        ]

        for idx, item in enumerate(tx_types):
            r = idx // 4
            c = idx % 4

            card = ctk.CTkFrame(
                grid_box,
                fg_color=BG_CARD,
                border_color=item["accent"],
                border_width=2,
                corner_radius=14,
            )
            card.grid(row=r, column=c, sticky="nsew", padx=12, pady=12)

            ctk.CTkLabel(card, text=item["icon"], font=("Segoe UI", 36)).pack(pady=(16, 4))
            ctk.CTkLabel(
                card,
                text=item["title"],
                font=("Segoe UI", 16, "bold"),
                text_color=TEXT_WHITE,
                justify="center",
            ).pack(pady=(2, 4))
            ctk.CTkLabel(
                card,
                text=item["sub"],
                font=("Segoe UI", 11),
                text_color=TEXT_SILVER,
            ).pack(pady=(0, 10))

            ctk.CTkButton(
                card,
                text="OPEN  →",
                command=lambda t=item: self.open_tx_type(t),
                fg_color=item["bg"],
                hover_color=item["hover"],
                border_color=item["accent"],
                border_width=2,
                text_color=item["accent"],
                font=("Segoe UI", 12, "bold"),
                height=34,
                width=145,
                corner_radius=9,
            ).pack(side="bottom", pady=(0, 14))

    def open_tx_type(self, item: dict):
        if item["key"] == "01":
            self.clear_inner()
            FromBeverageStoreView(self, outlet_name=self.outlet_name, user_info=self.user_info, on_back=self.show_menu)
        elif item["key"] == "02":
            self.clear_inner()
            FromOutletTransferInView(self, outlet_name=self.outlet_name, user_info=self.user_info, on_back=self.show_menu)
        elif item["key"] == "03":
            self.clear_inner()
            ToOutletTransferOutView(self, outlet_name=self.outlet_name, user_info=self.user_info, on_back=self.show_menu)
        elif item["key"] == "04":
            self.clear_inner()
            InventoryWriteOffView(self, outlet_name=self.outlet_name, user_info=self.user_info, on_back=self.show_menu)
        elif item["key"] == "05":
            self.clear_inner()
            FullBottleSalesView(self, outlet_name=self.outlet_name, user_info=self.user_info, on_back=self.show_menu)
        elif item["key"] == "06":
            self.clear_inner()
            ShotSalesView(self, outlet_name=self.outlet_name, user_info=self.user_info, on_back=self.show_menu)
        elif item["key"] == "07":
            self.clear_inner()
            CocktailSalesView(self, outlet_name=self.outlet_name, user_info=self.user_info, on_back=self.show_menu)
