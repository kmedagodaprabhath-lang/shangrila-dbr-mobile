import os
import datetime
import pandas as pd
import customtkinter as ctk
from tkinter import ttk, filedialog, messagebox
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from product_manager import load_products_df

# Lock Transaction_Data.xlsx to the exact script folder
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
TRANSACTION_FILE = os.path.join(BASE_DIR, "Transaction_Data.xlsx")
MOVEMENT_SHEET = "Outlet_Movements"

# Luxury Neon Dark Palette
BG_DARK = "#060d13"
BG_CARD = "#0c1a24"
NEON_CYAN = "#00f0ff"
NEON_GOLD = "#ffb703"
NEON_GREEN = "#06d6a0"
NEON_RED = "#ef476f"
TEXT_WHITE = "#ffffff"
TEXT_SILVER = "#94a3b8"

SUMMARY_HEADERS = [
    "Product Code",
    "Type",
    "Product Name",
    "UOM",
    "Unit Cost",
    "Opening Stock",
    "From Beverage Store",
    "From Outlet Transfer In",
    "To Outlet Transfer Out",
    "Inventory Write Off",
    "Theoretical Closing Stock",
    "Physical Closing Stock",
    "Consumption",
    "BTL Sales",
    "Shot Sales",
    "Cocktails Sales",
    "Quantity Variance",
    "Value Variance",
]

# Compact Wrapped Header Labels so columns stay tight and fit more on screen
WRAPPED_HEADER_TEXT = {
    "Product Code": "Product\nCode",
    "Type": "Type",
    "Product Name": "Product Name",
    "UOM": "UOM",
    "Unit Cost": "Unit\nCost",
    "Opening Stock": "Opening\nStock",
    "From Beverage Store": "From Bev\nStore",
    "From Outlet Transfer In": "Outlet\nTrans In",
    "To Outlet Transfer Out": "Outlet\nTrans Out",
    "Inventory Write Off": "Write\nOff",
    "Theoretical Closing Stock": "Theoretical\nClosing",
    "Physical Closing Stock": "Physical\nClosing",
    "Consumption": "Consump-\ntion",
    "BTL Sales": "BTL\nSales",
    "Shot Sales": "Shot\nSales",
    "Cocktails Sales": "Cocktail\nSales",
    "Quantity Variance": "Qty\nVariance",
    "Value Variance": "Value\nVariance",
}

COMPACT_COL_WIDTHS = {
    "Product Code": 95,
    "Type": 80,
    "Product Name": 205,
    "UOM": 46,
    "Unit Cost": 78,
    "Opening Stock": 72,
    "From Beverage Store": 74,
    "From Outlet Transfer In": 74,
    "To Outlet Transfer Out": 74,
    "Inventory Write Off": 68,
    "Theoretical Closing Stock": 82,
    "Physical Closing Stock": 80,
    "Consumption": 76,
    "BTL Sales": 66,
    "Shot Sales": 66,
    "Cocktails Sales": 68,
    "Quantity Variance": 78,
    "Value Variance": 92,
}

NUMERIC_COLS = {
    "Unit Cost",
    "Opening Stock",
    "From Beverage Store",
    "From Outlet Transfer In",
    "To Outlet Transfer Out",
    "Inventory Write Off",
    "Theoretical Closing Stock",
    "Physical Closing Stock",
    "Consumption",
    "BTL Sales",
    "Shot Sales",
    "Cocktails Sales",
    "Quantity Variance",
    "Value Variance",
}

MOVEMENT_DB_COLS = [
    "Date",
    "Outlet",
    "Item_Code",
    "Opening_Stock",
    "Store_Issues",
    "Transfer_In",
    "Transfer_Out",
    "Write_Off",
    "BTL_Sales",
    "Shot_Sales",
    "Cocktail_Sales",
    "Physical_Closing",
    "Updated_By",
]


def ensure_movement_sheet():
    if not os.path.exists(TRANSACTION_FILE):
        df = pd.DataFrame(columns=MOVEMENT_DB_COLS)
        with pd.ExcelWriter(TRANSACTION_FILE, engine="openpyxl") as writer:
            df.to_excel(writer, sheet_name=MOVEMENT_SHEET, index=False)
        return

    try:
        xl = pd.ExcelFile(TRANSACTION_FILE)
        if MOVEMENT_SHEET not in xl.sheet_names:
            df = pd.DataFrame(columns=MOVEMENT_DB_COLS)
            with pd.ExcelWriter(TRANSACTION_FILE, engine="openpyxl", mode="a") as writer:
                df.to_excel(writer, sheet_name=MOVEMENT_SHEET, index=False)
    except Exception:
        pass


def load_movements_df() -> pd.DataFrame:
    ensure_movement_sheet()
    try:
        df = pd.read_excel(TRANSACTION_FILE, sheet_name=MOVEMENT_SHEET, dtype=str).fillna("")
        for col in MOVEMENT_DB_COLS:
            if col not in df.columns:
                df[col] = ""
        return df[MOVEMENT_DB_COLS]
    except Exception:
        return pd.DataFrame(columns=MOVEMENT_DB_COLS)


def save_movements_df(df: pd.DataFrame):
    ensure_movement_sheet()
    other_sheets = {}
    if os.path.exists(TRANSACTION_FILE):
        try:
            xl = pd.ExcelFile(TRANSACTION_FILE)
            for s in xl.sheet_names:
                if s != MOVEMENT_SHEET:
                    other_sheets[s] = pd.read_excel(TRANSACTION_FILE, sheet_name=s)
        except Exception:
            pass

    with pd.ExcelWriter(TRANSACTION_FILE, engine="openpyxl") as writer:
        for s_name, s_df in other_sheets.items():
            s_df.to_excel(writer, sheet_name=s_name, index=False)
        df.to_excel(writer, sheet_name=MOVEMENT_SHEET, index=False)


class ColumnFilterPopup(ctk.CTkToplevel):
    """Excel-style interactive column filter dialog for any header."""

    def __init__(self, parent, col_name: str, all_values: list, active_set: set | None, on_apply):
        super().__init__(parent)
        self.title(f"Filter — {col_name}")
        self.geometry("330x420")
        self.configure(fg_color=BG_CARD)
        self.resizable(False, False)
        self.transient(parent)
        self.grab_set()

        self.col_name = col_name
        self.all_values = sorted(list(set(all_values)), key=lambda x: str(x))
        self.on_apply = on_apply
        self.check_vars = {}

        ctk.CTkLabel(
            self,
            text=f"FILTER: {col_name.upper()}",
            font=("Segoe UI", 13, "bold"),
            text_color=NEON_CYAN,
        ).pack(pady=(12, 6), padx=14, anchor="w")

        self.search_entry = ctk.CTkEntry(
            self,
            placeholder_text="🔍 Search value...",
            fg_color="#071118",
            border_color=NEON_CYAN,
            text_color=TEXT_WHITE,
            height=30,
        )
        self.search_entry.pack(fill="x", padx=14, pady=(0, 8))
        self.search_entry.bind("<KeyRelease>", lambda e: self.render_checkboxes())

        top_btns = ctk.CTkFrame(self, fg_color="transparent")
        top_btns.pack(fill="x", padx=14, pady=(0, 6))

        ctk.CTkButton(
            top_btns,
            text="Select All",
            command=lambda: self.toggle_all(True),
            fg_color="#122b3d",
            hover_color="#1b415c",
            text_color=NEON_CYAN,
            font=("Segoe UI", 11, "bold"),
            width=90,
            height=26,
        ).pack(side="left", padx=(0, 6))

        ctk.CTkButton(
            top_btns,
            text="Clear All",
            command=lambda: self.toggle_all(False),
            fg_color="#122b3d",
            hover_color="#1b415c",
            text_color=TEXT_SILVER,
            font=("Segoe UI", 11, "bold"),
            width=90,
            height=26,
        ).pack(side="left")

        self.scroll = ctk.CTkScrollableFrame(self, fg_color="#071118", border_color="#1e3a4c", border_width=1)
        self.scroll.pack(fill="both", expand=True, padx=14, pady=(0, 10))

        for val in self.all_values:
            is_checked = True if active_set is None else (val in active_set)
            self.check_vars[val] = ctk.BooleanVar(value=is_checked)

        self.render_checkboxes()

        bottom_btns = ctk.CTkFrame(self, fg_color="transparent")
        bottom_btns.pack(fill="x", padx=14, pady=(0, 12))

        ctk.CTkButton(
            bottom_btns,
            text="APPLY FILTER",
            command=self.apply_filter,
            fg_color="#133829",
            hover_color="#1c543d",
            border_color=NEON_GREEN,
            border_width=1,
            text_color=NEON_GREEN,
            font=("Segoe UI", 12, "bold"),
            height=32,
        ).pack(side="left", fill="x", expand=True, padx=(0, 6))

        ctk.CTkButton(
            bottom_btns,
            text="RESET",
            command=self.reset_filter,
            fg_color="#2e1118",
            hover_color="#4a1925",
            border_color=NEON_RED,
            border_width=1,
            text_color=NEON_RED,
            font=("Segoe UI", 12, "bold"),
            width=80,
            height=32,
        ).pack(side="right")

    def render_checkboxes(self):
        for w in self.scroll.winfo_children():
            w.destroy()
        q = self.search_entry.get().strip().lower()
        for val in self.all_values:
            if q and q not in str(val).lower():
                continue
            cb = ctk.CTkCheckBox(
                self.scroll,
                text=str(val) if str(val) != "" else "(Blank)",
                variable=self.check_vars[val],
                font=("Segoe UI", 11),
                text_color=TEXT_WHITE,
                fg_color=NEON_CYAN,
                checkmark_color="#000000",
            )
            cb.pack(anchor="w", pady=2, padx=6)

    def toggle_all(self, state: bool):
        q = self.search_entry.get().strip().lower()
        for val, var in self.check_vars.items():
            if not q or q in str(val).lower():
                var.set(state)

    def apply_filter(self):
        selected = {val for val, var in self.check_vars.items() if var.get()}
        if len(selected) == len(self.all_values):
            self.on_apply(self.col_name, None)
        else:
            self.on_apply(self.col_name, selected)
        self.destroy()

    def reset_filter(self):
        self.on_apply(self.col_name, None)
        self.destroy()


class ColumnVisibilityPopup(ctk.CTkToplevel):
    """Show / Hide Columns dialog so users can hide unneeded columns anytime."""

    def __init__(self, parent, visible_cols: list, on_apply):
        super().__init__(parent)
        self.title("Show / Hide Columns")
        self.geometry("360x500")
        self.configure(fg_color=BG_CARD)
        self.resizable(False, False)
        self.transient(parent)
        self.grab_set()

        self.on_apply = on_apply
        self.vars = {}

        ctk.CTkLabel(
            self,
            text="👁️ SHOW / HIDE TABLE COLUMNS",
            font=("Segoe UI", 14, "bold"),
            text_color=NEON_GOLD,
        ).pack(pady=(12, 4), padx=14, anchor="w")

        ctk.CTkLabel(
            self,
            text="Uncheck columns you want to hide from view:",
            font=("Segoe UI", 11),
            text_color=TEXT_SILVER,
        ).pack(pady=(0, 8), padx=14, anchor="w")

        preset_row = ctk.CTkFrame(self, fg_color="transparent")
        preset_row.pack(fill="x", padx=14, pady=(0, 8))

        ctk.CTkButton(
            preset_row,
            text="Show All (18)",
            command=self.select_all,
            fg_color="#0e2a38",
            hover_color="#164257",
            border_color=NEON_CYAN,
            border_width=1,
            text_color=NEON_CYAN,
            font=("Segoe UI", 11, "bold"),
            height=28,
        ).pack(side="left", fill="x", expand=True, padx=(0, 6))

        ctk.CTkButton(
            preset_row,
            text="⚡ Variance Focus",
            command=self.select_variance_focus,
            fg_color="#2b210a",
            hover_color="#473610",
            border_color=NEON_GOLD,
            border_width=1,
            text_color=NEON_GOLD,
            font=("Segoe UI", 11, "bold"),
            height=28,
        ).pack(side="left", fill="x", expand=True)

        scroll = ctk.CTkScrollableFrame(self, fg_color="#071118", border_color="#1e3a4c", border_width=1)
        scroll.pack(fill="both", expand=True, padx=14, pady=(0, 10))

        visible_set = set(visible_cols)
        for col in SUMMARY_HEADERS:
            var = ctk.BooleanVar(value=(col in visible_set))
            self.vars[col] = var
            cb = ctk.CTkCheckBox(
                scroll,
                text=col,
                variable=var,
                font=("Segoe UI", 12, "bold" if col in ("Product Code", "Product Name", "Quantity Variance", "Value Variance") else "normal"),
                text_color=TEXT_WHITE,
                fg_color=NEON_CYAN,
                checkmark_color="#000000",
            )
            cb.pack(anchor="w", pady=3, padx=8)

        ctk.CTkButton(
            self,
            text="✔ APPLY COLUMN LAYOUT",
            command=self.apply,
            fg_color="#133829",
            hover_color="#1c543d",
            border_color=NEON_GREEN,
            border_width=2,
            text_color=NEON_GREEN,
            font=("Segoe UI", 12, "bold"),
            height=36,
        ).pack(fill="x", padx=14, pady=(0, 12))

    def select_all(self):
        for var in self.vars.values():
            var.set(True)

    def select_variance_focus(self):
        focus = {
            "Product Code",
            "Type",
            "Product Name",
            "UOM",
            "Unit Cost",
            "Opening Stock",
            "Theoretical Closing Stock",
            "Physical Closing Stock",
            "Consumption",
            "Quantity Variance",
            "Value Variance",
        }
        for col, var in self.vars.items():
            var.set(col in focus)

    def apply(self):
        chosen = [col for col in SUMMARY_HEADERS if self.vars[col].get()]
        if not chosen:
            messagebox.showwarning("At Least One", "Please keep at least one column visible.")
            return
        self.on_apply(chosen)
        self.destroy()


class TotalInventoryMovementView(ctk.CTkFrame):
    """01. Smooth Single-Table Inventory Movement Summary with Power Search, Column Hide/Show & Wrapped Headers."""

    def __init__(self, parent, outlet_name: str, user_info: dict = None):
        super().__init__(parent, fg_color=BG_DARK, corner_radius=0)
        self.pack(fill="both", expand=True, padx=18, pady=(4, 12))

        self.outlet_name = outlet_name
        self.user_info = user_info or {}
        self.active_filters: dict[str, set] = {}
        self.visible_columns: list[str] = list(SUMMARY_HEADERS)
        self.full_rows: list[dict] = []
        self.filtered_rows: list[dict] = []
        self._last_highlighted_iid: str | None = None
        self._last_highlighted_base_tag: str = "even"

        self.build_ui()
        self.load_and_compute_data()

    def build_ui(self):
        # Top Control & Search Card
        top_bar = ctk.CTkFrame(
            self,
            fg_color=BG_CARD,
            border_color="#1e3a4c",
            border_width=1,
            corner_radius=12,
        )
        top_bar.pack(fill="x", pady=(0, 8))

        # Row 1: Title + Power Search Bar
        row1 = ctk.CTkFrame(top_bar, fg_color="transparent")
        row1.pack(fill="x", padx=14, pady=(10, 6))

        ctk.CTkLabel(
            row1,
            text=f"📊 {self.outlet_name} — INVENTORY MOVEMENT SUMMARY",
            font=("Segoe UI", 17, "bold"),
            text_color=NEON_CYAN,
        ).pack(side="left")

        # Power Search Box on Top Right
        search_box = ctk.CTkFrame(row1, fg_color="transparent")
        search_box.pack(side="right")

        ctk.CTkLabel(
            search_box,
            text="⚡ POWER SEARCH:",
            font=("Segoe UI", 12, "bold"),
            text_color=NEON_GOLD,
        ).pack(side="left", padx=(0, 6))

        self.power_search_entry = ctk.CTkEntry(
            search_box,
            placeholder_text="Type Code, Product Name, Type, or UOM...",
            width=310,
            height=32,
            fg_color="#071118",
            border_color=NEON_GOLD,
            border_width=1,
            text_color=TEXT_WHITE,
            font=("Segoe UI", 12),
        )
        self.power_search_entry.pack(side="left", padx=(0, 4))
        self.power_search_entry.bind("<KeyRelease>", lambda e: self.apply_all_filters())

        ctk.CTkButton(
            search_box,
            text="✕",
            command=self.clear_power_search,
            fg_color="#162836",
            hover_color="#254257",
            text_color=TEXT_SILVER,
            font=("Segoe UI", 11, "bold"),
            width=30,
            height=32,
        ).pack(side="left")

        # Row 2: Period Filter + Column Hide/Show + Reset + Export/Import/Print
        row2 = ctk.CTkFrame(top_bar, fg_color="transparent")
        row2.pack(fill="x", padx=14, pady=(2, 10))

        today = datetime.date.today()
        month_start = today.replace(day=1).strftime("%Y-%m-%d")
        today_str = today.strftime("%Y-%m-%d")

        ctk.CTkLabel(row2, text="From:", font=("Segoe UI", 11, "bold"), text_color=TEXT_SILVER).pack(side="left", padx=(0, 4))
        self.from_date_entry = ctk.CTkEntry(
            row2, width=98, height=30, fg_color="#071118", border_color=NEON_CYAN, text_color=TEXT_WHITE, font=("Segoe UI", 11, "bold")
        )
        self.from_date_entry.insert(0, month_start)
        self.from_date_entry.pack(side="left", padx=(0, 8))

        ctk.CTkLabel(row2, text="To:", font=("Segoe UI", 11, "bold"), text_color=TEXT_SILVER).pack(side="left", padx=(0, 4))
        self.to_date_entry = ctk.CTkEntry(
            row2, width=98, height=30, fg_color="#071118", border_color=NEON_CYAN, text_color=TEXT_WHITE, font=("Segoe UI", 11, "bold")
        )
        self.to_date_entry.insert(0, today_str)
        self.to_date_entry.pack(side="left", padx=(0, 8))

        ctk.CTkButton(
            row2,
            text="🔄 LOAD",
            command=self.load_and_compute_data,
            fg_color="#0e2a38",
            hover_color="#164257",
            border_color=NEON_CYAN,
            border_width=1,
            text_color=NEON_CYAN,
            font=("Segoe UI", 11, "bold"),
            width=80,
            height=30,
        ).pack(side="left", padx=(0, 6))

        ctk.CTkButton(
            row2,
            text="👁️ HIDE / SHOW COLS",
            command=self.open_column_visibility,
            fg_color="#1a1f36",
            hover_color="#293257",
            border_color="#818cf8",
            border_width=1,
            text_color="#a5b4fc",
            font=("Segoe UI", 11, "bold"),
            width=145,
            height=30,
        ).pack(side="left", padx=(0, 6))

        ctk.CTkButton(
            row2,
            text="✖ RESET FILTERS",
            command=self.clear_all_filters,
            fg_color="#2e1118",
            hover_color="#4a1925",
            border_color=NEON_RED,
            border_width=1,
            text_color=NEON_RED,
            font=("Segoe UI", 11, "bold"),
            width=115,
            height=30,
        ).pack(side="left", padx=(0, 6))

        # Right-side Action Buttons
        ctk.CTkButton(
            row2,
            text="🖨️ PRINT A4",
            command=self.print_a4_summary,
            fg_color="#2b210a",
            hover_color="#473610",
            border_color=NEON_GOLD,
            border_width=1,
            text_color=NEON_GOLD,
            font=("Segoe UI", 11, "bold"),
            width=105,
            height=30,
        ).pack(side="right", padx=(5, 0))

        ctk.CTkButton(
            row2,
            text="📥 IMPORT COUNT",
            command=self.import_physical_count_sheet,
            fg_color="#133829",
            hover_color="#1c543d",
            border_color=NEON_GREEN,
            border_width=1,
            text_color=NEON_GREEN,
            font=("Segoe UI", 11, "bold"),
            width=125,
            height=30,
        ).pack(side="right", padx=(5, 0))

        ctk.CTkButton(
            row2,
            text="📤 EXPORT COUNT",
            command=self.export_physical_count_sheet,
            fg_color="#0e2a38",
            hover_color="#164257",
            border_color=NEON_CYAN,
            border_width=1,
            text_color=NEON_CYAN,
            font=("Segoe UI", 11, "bold"),
            width=125,
            height=30,
        ).pack(side="right", padx=(5, 0))

        # Single Smooth Treeview Container
        table_card = ctk.CTkFrame(
            self,
            fg_color=BG_CARD,
            border_color="#1e3a4c",
            border_width=2,
            corner_radius=12,
        )
        table_card.pack(fill="both", expand=True)

        style = ttk.Style()
        style.theme_use("default")
        style.configure(
            "Smooth.Treeview",
            background="#071118",
            foreground="#ffffff",
            rowheight=27,
            fieldbackground="#071118",
            borderwidth=0,
            font=("Segoe UI", 10),
        )
        style.configure(
            "Smooth.Treeview.Heading",
            background="#102638",
            foreground=NEON_CYAN,
            font=("Segoe UI", 9, "bold"),
            borderwidth=1,
            relief="raised",
        )
        style.map(
            "Smooth.Treeview",
            background=[("selected", "#006d8f")],
            foreground=[("selected", "#ffffff")],
        )

        tree_wrap = ctk.CTkFrame(table_card, fg_color="transparent")
        tree_wrap.pack(fill="both", expand=True, padx=8, pady=(8, 4))

        y_scroll = ttk.Scrollbar(tree_wrap, orient="vertical")
        x_scroll = ttk.Scrollbar(tree_wrap, orient="horizontal")

        self.tree = ttk.Treeview(
            tree_wrap,
            columns=SUMMARY_HEADERS,
            displaycolumns=self.visible_columns,
            show="headings",
            style="Smooth.Treeview",
            yscrollcommand=y_scroll.set,
            xscrollcommand=x_scroll.set,
            selectmode="browse",
        )
        y_scroll.config(command=self.tree.yview)
        x_scroll.config(command=self.tree.xview)

        y_scroll.pack(side="right", fill="y")
        x_scroll.pack(side="bottom", fill="x")
        self.tree.pack(side="left", fill="both", expand=True)

        # Row visual tags + unmistakable full-row active highlight tag
        self.tree.tag_configure("even", background="#071118", foreground="#ffffff")
        self.tree.tag_configure("odd", background="#0b1a26", foreground="#ffffff")
        self.tree.tag_configure("shortage", background="#260e16", foreground="#ff758f")
        self.tree.tag_configure("overage", background="#0b261e", foreground="#6ef2c8")
        self.tree.tag_configure("active_highlight", background="#006d8f", foreground="#ffffff")

        for col in SUMMARY_HEADERS:
            self.tree.heading(
                col,
                text=self._format_header_label(col, False),
                command=lambda c=col: self.open_column_filter(c),
            )
            align = "e" if col in NUMERIC_COLS else ("center" if col in ("Product Code", "UOM") else "w")
            self.tree.column(
                col,
                width=COMPACT_COL_WIDTHS.get(col, 80),
                minwidth=42,
                anchor=align,
                stretch=False,
            )

        # Bottom Grand Totals & Selected Row Inspector Bar
        bottom_bar = ctk.CTkFrame(
            table_card,
            fg_color="#091620",
            border_color="#1e3a4c",
            border_width=1,
            corner_radius=8,
            height=38,
        )
        bottom_bar.pack(fill="x", padx=8, pady=(2, 8))
        bottom_bar.pack_propagate(False)

        self.totals_lbl = ctk.CTkLabel(
            bottom_bar,
            text="GRAND TOTALS: Loading...",
            font=("Segoe UI", 11, "bold"),
            text_color=NEON_GOLD,
        )
        self.totals_lbl.pack(side="left", padx=12)

        self.selected_lbl = ctk.CTkLabel(
            bottom_bar,
            text="Click any row to highlight",
            font=("Segoe UI", 11, "bold"),
            text_color=NEON_CYAN,
        )
        self.selected_lbl.pack(side="right", padx=12)

        self.tree.bind("<<TreeviewSelect>>", self.on_row_select_highlight)

    def on_row_select_highlight(self, event):
        # Restore previous row's original color tag
        if self._last_highlighted_iid and self.tree.exists(self._last_highlighted_iid):
            self.tree.item(self._last_highlighted_iid, tags=(self._last_highlighted_base_tag,))

        sel = self.tree.selection()
        if not sel:
            self._last_highlighted_iid = None
            return

        iid = sel[0]
        current_tags = self.tree.item(iid, "tags")
        base_tag = current_tags[0] if current_tags and current_tags[0] != "active_highlight" else "even"
        self._last_highlighted_iid = iid
        self._last_highlighted_base_tag = base_tag

        # Apply full-row bright highlight tag
        self.tree.item(iid, tags=("active_highlight",))

        vals = self.tree.item(iid, "values")
        if vals:
            self.selected_lbl.configure(
                text=f"★ {vals[0]} | {vals[2]} | Theo: {vals[10]} | Phys: {vals[11]} | Var: {vals[16]} ({vals[17]} LKR)"
            )

    def clear_power_search(self):
        self.power_search_entry.delete(0, "end")
        self.apply_all_filters()

    def open_column_visibility(self):
        ColumnVisibilityPopup(self, self.visible_columns, self.apply_column_visibility)

    def apply_column_visibility(self, chosen_cols: list[str]):
        self.visible_columns = chosen_cols
        self.tree["displaycolumns"] = chosen_cols

    def _format_header_label(self, col_name: str, is_filtered: bool) -> str:
        base = WRAPPED_HEADER_TEXT.get(col_name, col_name)
        suffix = " 🌪️" if is_filtered else " ▼"
        return f"{base}{suffix}"

    def load_and_compute_data(self):
        from_dt = self.from_date_entry.get().strip()
        to_dt = self.to_date_entry.get().strip()

        products_df = load_products_df()
        if not products_df.empty and "Status" in products_df.columns:
            products_df = products_df[products_df["Status"] != "Inactive"].copy()

        mov_df = load_movements_df()
        if not mov_df.empty:
            mov_df = mov_df[mov_df["Outlet"] == self.outlet_name].copy()
            if from_dt:
                mov_df = mov_df[mov_df["Date"] >= from_dt]
            if to_dt:
                mov_df = mov_df[mov_df["Date"] <= to_dt]

        for num_col in [
            "Opening_Stock", "Store_Issues", "Transfer_In", "Transfer_Out",
            "Write_Off", "BTL_Sales", "Shot_Sales", "Cocktail_Sales", "Physical_Closing"
        ]:
            if not mov_df.empty:
                mov_df[num_col] = pd.to_numeric(mov_df[num_col], errors="coerce").fillna(0.0)

        rows = []
        for _, prod in products_df.iterrows():
            code = str(prod["Item_Code"]).strip()
            b_type = str(prod["Category"]).strip()
            name = str(prod["Item_Name"]).strip()
            uom = str(prod["UOM"]).strip()
            try:
                unit_cost = float(str(prod["Unit_Cost_LKR"]).replace(",", ""))
            except ValueError:
                unit_cost = 0.0

            item_mov = mov_df[mov_df["Item_Code"] == code].sort_values("Date") if not mov_df.empty else pd.DataFrame()

            if not item_mov.empty:
                opening = float(item_mov.iloc[0]["Opening_Stock"])
                store_in = float(item_mov["Store_Issues"].sum())
                tr_in = float(item_mov["Transfer_In"].sum())
                tr_out = float(item_mov["Transfer_Out"].sum())
                write_off = float(item_mov["Write_Off"].sum())
                btl_sales = float(item_mov["BTL_Sales"].sum())
                shot_sales = float(item_mov["Shot_Sales"].sum())
                cocktail_sales = float(item_mov["Cocktail_Sales"].sum())
                physical_closing = float(item_mov.iloc[-1]["Physical_Closing"])
            else:
                opening = store_in = tr_in = tr_out = write_off = 0.0
                btl_sales = shot_sales = cocktail_sales = physical_closing = 0.0

            theo_closing = round(
                opening + store_in + tr_in - tr_out - write_off - btl_sales - shot_sales - cocktail_sales,
                2,
            )
            consumption = round(
                opening + store_in + tr_in - tr_out - write_off - physical_closing,
                2,
            )
            qty_var = round(physical_closing - theo_closing, 2)
            val_var = round(qty_var * unit_cost, 2)

            rows.append({
                "Product Code": code,
                "Type": b_type,
                "Product Name": name,
                "UOM": uom,
                "Unit Cost": f"{unit_cost:,.2f}",
                "Opening Stock": f"{opening:.2f}",
                "From Beverage Store": f"{store_in:.2f}",
                "From Outlet Transfer In": f"{tr_in:.2f}",
                "To Outlet Transfer Out": f"{tr_out:.2f}",
                "Inventory Write Off": f"{write_off:.2f}",
                "Theoretical Closing Stock": f"{theo_closing:.2f}",
                "Physical Closing Stock": f"{physical_closing:.2f}",
                "Consumption": f"{consumption:.2f}",
                "BTL Sales": f"{btl_sales:.2f}",
                "Shot Sales": f"{shot_sales:.2f}",
                "Cocktails Sales": f"{cocktail_sales:.2f}",
                "Quantity Variance": f"{qty_var:+.2f}" if qty_var != 0 else "0.00",
                "Value Variance": f"{val_var:+,.2f}" if val_var != 0 else "0.00",
                "_search_blob": f"{code} {b_type} {name} {uom}".lower(),
                "_raw_opening": opening,
                "_raw_theo": theo_closing,
                "_raw_phys": physical_closing,
                "_raw_cons": consumption,
                "_raw_qvar": qty_var,
                "_raw_vvar": val_var,
            })

        self.full_rows = rows
        self.apply_all_filters()

    def open_column_filter(self, col_name: str):
        values = [r[col_name] for r in self.full_rows]
        current_set = self.active_filters.get(col_name, None)
        ColumnFilterPopup(self, col_name, values, current_set, self.on_filter_updated)

    def on_filter_updated(self, col_name: str, selected_set: set | None):
        if selected_set is None:
            self.active_filters.pop(col_name, None)
            self.tree.heading(col_name, text=self._format_header_label(col_name, False))
        else:
            self.active_filters[col_name] = selected_set
            self.tree.heading(col_name, text=self._format_header_label(col_name, True))
        self.apply_all_filters()

    def clear_all_filters(self):
        self.active_filters.clear()
        self.power_search_entry.delete(0, "end")
        for col in SUMMARY_HEADERS:
            self.tree.heading(col, text=self._format_header_label(col, False))
        self.apply_all_filters()

    def apply_all_filters(self):
        self._last_highlighted_iid = None
        for item in self.tree.get_children():
            self.tree.delete(item)

        search_q = self.power_search_entry.get().strip().lower()

        filtered = []
        for r in self.full_rows:
            if search_q and search_q not in r["_search_blob"]:
                continue
            match = True
            for col_name, allowed_vals in self.active_filters.items():
                if r[col_name] not in allowed_vals:
                    match = False
                    break
            if match:
                filtered.append(r)

        self.filtered_rows = filtered

        tot_open = tot_theo = tot_phys = tot_cons = tot_qvar = tot_vvar = 0.0
        for idx, r in enumerate(filtered):
            qvar = r["_raw_qvar"]
            if qvar < -0.009:
                tag = "shortage"
            elif qvar > 0.009:
                tag = "overage"
            else:
                tag = "even" if idx % 2 == 0 else "odd"

            vals = [r[h] for h in SUMMARY_HEADERS]
            self.tree.insert("", "end", values=vals, tags=(tag,))

            tot_open += r["_raw_opening"]
            tot_theo += r["_raw_theo"]
            tot_phys += r["_raw_phys"]
            tot_cons += r["_raw_cons"]
            tot_qvar += qvar
            tot_vvar += r["_raw_vvar"]

        self.totals_lbl.configure(
            text=(
                f"ROWS: {len(filtered)}  |  OPEN: {tot_open:.2f}  |  THEO: {tot_theo:.2f}  |  "
                f"PHYS: {tot_phys:.2f}  |  CONS: {tot_cons:.2f}  |  "
                f"QTY VAR: {tot_qvar:+.2f}  |  VAL VAR: {tot_vvar:+,.2f} LKR"
            )
        )

    # =========================================================================
    # EXPORT PROFESSIONAL PHYSICAL INVENTORY COUNT SHEET (.xlsx)
    # =========================================================================
    def export_physical_count_sheet(self):
        products_df = load_products_df()
        if products_df.empty:
            messagebox.showwarning("No Products", "Master Product List is empty. Add products first.")
            return

        active_df = products_df[products_df["Status"] != "Inactive"].copy()
        today_str = datetime.date.today().strftime("%Y-%m-%d")
        clean_outlet = self.outlet_name.replace(".", "").replace(" ", "_")

        save_path = filedialog.asksaveasfilename(
            title="Export Physical Inventory Count Sheet",
            defaultextension=".xlsx",
            initialfile=f"Physical_Count_{clean_outlet}_{today_str}.xlsx",
            filetypes=[("Excel Workbook", "*.xlsx")],
        )
        if not save_path:
            return

        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Physical_Count"

        ws.page_setup.paperSize = ws.PAPERSIZE_A4
        ws.page_setup.orientation = ws.ORIENTATION_PORTRAIT
        ws.sheet_properties.pageSetUpPr.fitToPage = True
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 0

        ws.merge_cells("A1:H1")
        ws["A1"] = "SHANGRI-LA HAMBANTOTA — PHYSICAL BEVERAGE INVENTORY COUNT SHEET"
        ws["A1"].font = Font(name="Calibri", size=14, bold=True, color="FFFFFF")
        ws["A1"].fill = PatternFill("solid", fgColor="0F293A")
        ws["A1"].alignment = Alignment(horizontal="center", vertical="center")
        ws.row_dimensions[1].height = 28

        ws.merge_cells("A2:D2")
        ws["A2"] = f"OUTLET: {self.outlet_name}"
        ws["A2"].font = Font(name="Calibri", size=11, bold=True)

        ws.merge_cells("E2:H2")
        ws["E2"] = f"COUNT DATE: {today_str}    |    BARTENDER: {self.user_info.get('full_name', '')}"
        ws["E2"].font = Font(name="Calibri", size=11, bold=True)
        ws["E2"].alignment = Alignment(horizontal="right")
        ws.row_dimensions[2].height = 22

        ws.merge_cells("A3:H3")
        ws["A3"] = "INSTRUCTIONS: Enter Full Sealed Units in Column F and Open/Loose ML in Column G. Do NOT modify Product Codes."
        ws["A3"].font = Font(name="Calibri", size=10, italic=True, color="333333")
        ws.row_dimensions[3].height = 18

        headers = [
            "Product Code",
            "Type",
            "Product Description",
            "UOM",
            "Capacity (ML)",
            "Full Units Count",
            "Loose / Open (ML)",
            "Total UOM Count (Auto)",
        ]
        header_fill = PatternFill("solid", fgColor="1B4965")
        input_fill = PatternFill("solid", fgColor="FFFBEB")
        thin_side = Side(style="thin", color="888888")
        cell_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

        ws.row_dimensions[4].height = 26
        for col_idx, h_text in enumerate(headers, start=1):
            cell = ws.cell(row=4, column=col_idx, value=h_text)
            cell.font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
            cell.fill = header_fill
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            cell.border = cell_border

        for idx, (_, prod) in enumerate(active_df.iterrows(), start=5):
            ws.row_dimensions[idx].height = 21
            cap_val = float(prod["Capacity_ML"]) if str(prod["Capacity_ML"]).strip() else 750.0

            row_vals = [
                prod["Item_Code"],
                prod["Category"],
                prod["Item_Name"],
                prod["UOM"],
                cap_val,
                0,
                0,
                f"=ROUND(F{idx}+(G{idx}/E{idx}), 2)",
            ]
            for c_idx, val in enumerate(row_vals, start=1):
                cell = ws.cell(row=idx, column=c_idx, value=val)
                cell.font = Font(name="Calibri", size=10, bold=(c_idx in (1, 6, 7, 8)))
                cell.border = cell_border
                if c_idx in (6, 7):
                    cell.fill = input_fill
                    cell.alignment = Alignment(horizontal="right", vertical="center")
                elif c_idx in (1, 4):
                    cell.alignment = Alignment(horizontal="center", vertical="center")
                elif c_idx in (5, 8):
                    cell.alignment = Alignment(horizontal="right", vertical="center")
                    if c_idx == 8:
                        cell.number_format = "0.00"
                else:
                    cell.alignment = Alignment(horizontal="left", vertical="center")

        sig_row = len(active_df) + 7
        ws.cell(row=sig_row, column=1, value="Counted By (Bartender): ______________________").font = Font(bold=True)
        ws.cell(row=sig_row, column=5, value="Verified By (Cost Control): ______________________").font = Font(bold=True)

        col_widths = [16, 15, 42, 8, 14, 16, 17, 18]
        for i, w in enumerate(col_widths, start=1):
            ws.column_dimensions[get_column_letter(i)].width = w

        wb.save(save_path)
        messagebox.showinfo(
            "Count Sheet Exported",
            f"Physical Inventory Count Sheet saved successfully!\n\nFile: {save_path}\n\nBartenders can update Columns F & G and import back anytime to check mid-month variance.",
        )

    # =========================================================================
    # IMPORT UPDATED PHYSICAL COUNT SHEET (.xlsx) & DETECT VARIANCE IMMEDIATELY
    # =========================================================================
    def import_physical_count_sheet(self):
        file_path = filedialog.askopenfilename(
            title="Select Completed Physical Count Sheet (.xlsx)",
            filetypes=[("Excel Files", "*.xlsx *.xls")],
        )
        if not file_path:
            return

        try:
            raw_df = pd.read_excel(file_path, header=3, dtype=str).fillna("")
            if "Product Code" not in raw_df.columns:
                raw_df = pd.read_excel(file_path, header=0, dtype=str).fillna("")

            if "Product Code" not in raw_df.columns:
                messagebox.showerror("Invalid Format", "Could not find 'Product Code' column in the selected Excel file.")
                return

            products_df = load_products_df().set_index("Item_Code")
            mov_df = load_movements_df()
            target_date = self.to_date_entry.get().strip() or datetime.date.today().strftime("%Y-%m-%d")
            user_tag = self.user_info.get("emp_no", "Bartender")

            updated_count = 0
            for _, row in raw_df.iterrows():
                code = str(row.get("Product Code", "")).strip().upper()
                if not code or code not in products_df.index:
                    continue

                try:
                    full_units = float(str(row.get("Full Units Count", "0")).replace(",", "") or 0)
                except ValueError:
                    full_units = 0.0

                try:
                    loose_ml = float(str(row.get("Loose / Open (ML)", "0")).replace(",", "") or 0)
                except ValueError:
                    loose_ml = 0.0

                try:
                    cap_ml = float(products_df.loc[code, "Capacity_ML"])
                    if cap_ml <= 0:
                        cap_ml = 750.0
                except Exception:
                    cap_ml = 750.0

                total_uom_phys = round(full_units + (loose_ml / cap_ml), 2)

                mask = (
                    (mov_df["Date"] == target_date)
                    & (mov_df["Outlet"] == self.outlet_name)
                    & (mov_df["Item_Code"] == code)
                )
                if mask.any():
                    idx = mov_df.index[mask][0]
                    mov_df.loc[idx, "Physical_Closing"] = f"{total_uom_phys:.2f}"
                    mov_df.loc[idx, "Updated_By"] = user_tag
                else:
                    new_rec = pd.DataFrame([{
                        "Date": target_date,
                        "Outlet": self.outlet_name,
                        "Item_Code": code,
                        "Opening_Stock": "0.00",
                        "Store_Issues": "0.00",
                        "Transfer_In": "0.00",
                        "Transfer_Out": "0.00",
                        "Write_Off": "0.00",
                        "BTL_Sales": "0.00",
                        "Shot_Sales": "0.00",
                        "Cocktail_Sales": "0.00",
                        "Physical_Closing": f"{total_uom_phys:.2f}",
                        "Updated_By": user_tag,
                    }])
                    mov_df = pd.concat([mov_df, new_rec], ignore_index=True)

                updated_count += 1

            save_movements_df(mov_df)
            self.load_and_compute_data()
            messagebox.showinfo(
                "Physical Count Imported",
                f"Successfully imported physical counts for {updated_count} items (Date: {target_date})!\n\nQuantity & Value Variances have been updated on screen.",
            )

        except Exception as e:
            messagebox.showerror("Import Error", f"Failed to import Physical Count Sheet:\n{e}")

    # =========================================================================
    # PRINT SUMMARY IN PROFESSIONAL A4 LANDSCAPE FORMAT
    # =========================================================================
    def print_a4_summary(self):
        if not self.filtered_rows:
            messagebox.showwarning("No Data", "There are no rows to print.")
            return

        from_dt = self.from_date_entry.get().strip()
        to_dt = self.to_date_entry.get().strip()
        clean_outlet = self.outlet_name.replace(".", "").replace(" ", "_")

        save_path = filedialog.asksaveasfilename(
            title="Save / Print A4 Inventory Movement Summary",
            defaultextension=".xlsx",
            initialfile=f"A4_Movement_Summary_{clean_outlet}_{from_dt}_to_{to_dt}.xlsx",
            filetypes=[("Excel Workbook", "*.xlsx")],
        )
        if not save_path:
            return

        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Movement_Summary"

        ws.page_setup.paperSize = ws.PAPERSIZE_A4
        ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
        ws.sheet_properties.pageSetUpPr.fitToPage = True
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 0
        ws.page_margins.left = 0.25
        ws.page_margins.right = 0.25
        ws.page_margins.top = 0.35
        ws.page_margins.bottom = 0.35
        ws.print_title_rows = "1:4"

        last_col_letter = get_column_letter(len(SUMMARY_HEADERS))

        ws.merge_cells(f"A1:{last_col_letter}1")
        ws["A1"] = "SHANGRI-LA HAMBANTOTA — TOTAL BEVERAGE INVENTORY MOVEMENT SUMMARY"
        ws["A1"].font = Font(name="Calibri", size=14, bold=True, color="FFFFFF")
        ws["A1"].fill = PatternFill("solid", fgColor="0F293A")
        ws["A1"].alignment = Alignment(horizontal="center", vertical="center")
        ws.row_dimensions[1].height = 28

        ws.merge_cells("A2:I2")
        ws["A2"] = f"OUTLET: {self.outlet_name}   |   PERIOD: {from_dt} to {to_dt}"
        ws["A2"].font = Font(name="Calibri", size=10, bold=True)

        ws.merge_cells(f"J2:{last_col_letter}2")
        ws["J2"] = f"PRINTED BY: {self.user_info.get('full_name', 'System')}   |   PRINTED ON: {datetime.datetime.now().strftime('%Y-%m-%d %H:%M')}"
        ws["J2"].font = Font(name="Calibri", size=10, bold=True)
        ws["J2"].alignment = Alignment(horizontal="right")
        ws.row_dimensions[2].height = 20

        header_fill = PatternFill("solid", fgColor="1B4965")
        thin_side = Side(style="thin", color="777777")
        border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

        ws.row_dimensions[4].height = 30
        for c_idx, h_text in enumerate(SUMMARY_HEADERS, start=1):
            cell = ws.cell(row=4, column=c_idx, value=h_text)
            cell.font = Font(name="Calibri", size=9, bold=True, color="FFFFFF")
            cell.fill = header_fill
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            cell.border = border

        shortage_fill = PatternFill("solid", fgColor="FFE5EC")
        zebra_fill = PatternFill("solid", fgColor="F4F8FB")

        for r_idx, row_dict in enumerate(self.filtered_rows, start=5):
            ws.row_dimensions[r_idx].height = 19
            is_shortage = row_dict["_raw_qvar"] < -0.009

            for c_idx, h_text in enumerate(SUMMARY_HEADERS, start=1):
                raw_str = str(row_dict[h_text]).replace(",", "").replace("+", "")
                if h_text in NUMERIC_COLS:
                    try:
                        val = float(raw_str)
                    except ValueError:
                        val = 0.0
                else:
                    val = row_dict[h_text]

                cell = ws.cell(row=r_idx, column=c_idx, value=val)
                cell.font = Font(
                    name="Calibri",
                    size=9,
                    bold=(h_text in ("Product Code", "Quantity Variance", "Value Variance")),
                    color="B00020" if (is_shortage and h_text in ("Quantity Variance", "Value Variance")) else "000000",
                )
                cell.border = border
                if is_shortage:
                    cell.fill = shortage_fill
                elif r_idx % 2 == 0:
                    cell.fill = zebra_fill

                if h_text in NUMERIC_COLS:
                    cell.alignment = Alignment(horizontal="right", vertical="center")
                    cell.number_format = "#,##0.00"
                elif h_text in ("Product Code", "UOM"):
                    cell.alignment = Alignment(horizontal="center", vertical="center")
                else:
                    cell.alignment = Alignment(horizontal="left", vertical="center")

        tot_row = len(self.filtered_rows) + 5
        ws.row_dimensions[tot_row].height = 24
        tot_fill = PatternFill("solid", fgColor="E2ECE9")

        ws.cell(row=tot_row, column=1, value="GRAND TOTAL").font = Font(name="Calibri", size=10, bold=True)
        for c_idx, h_text in enumerate(SUMMARY_HEADERS, start=1):
            cell = ws.cell(row=tot_row, column=c_idx)
            cell.fill = tot_fill
            cell.border = Border(top=Side(style="medium"), bottom=Side(style="double"), left=thin_side, right=thin_side)
            if h_text in NUMERIC_COLS and h_text != "Unit Cost":
                col_let = get_column_letter(c_idx)
                cell.value = f"=SUM({col_let}5:{col_let}{tot_row - 1})"
                cell.font = Font(name="Calibri", size=9, bold=True)
                cell.number_format = "#,##0.00"
                cell.alignment = Alignment(horizontal="right", vertical="center")

        sig_row = tot_row + 2
        ws.cell(row=sig_row, column=1, value="Prepared By (Bartender): _____________________").font = Font(size=9, bold=True)
        ws.cell(row=sig_row, column=7, value="Outlet Manager: _____________________").font = Font(size=9, bold=True)
        ws.cell(row=sig_row, column=13, value="Cost Controller: _____________________").font = Font(size=9, bold=True)

        widths = [14, 12, 30, 6, 10, 10, 11, 11, 11, 10, 12, 12, 10, 9, 9, 10, 11, 13]
        for idx, w in enumerate(widths, start=1):
            ws.column_dimensions[get_column_letter(idx)].width = w

        wb.save(save_path)
        try:
            os.startfile(save_path)
        except Exception:
            pass
        messagebox.showinfo(
            "A4 Summary Ready",
            f"A4 Landscape Movement Summary generated and opened!\n\nPress Ctrl + P in Excel to print directly on A4 paper.\nSaved at: {save_path}",
        )