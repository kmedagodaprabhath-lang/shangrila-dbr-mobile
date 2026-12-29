import os
import re
import datetime
import pandas as pd
import customtkinter as ctk
from tkinter import ttk, filedialog, messagebox

from product_manager import load_products_df
from inventory_summary_manager import load_movements_df, save_movements_df
from excel_manager import get_outlets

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


def parse_scm_stock_count_excel(filepath: str) -> tuple[dict, list[dict]]:
    """
    Parses SCM - East Asia (STCCOUNT) Excel export (e.g. Stock Count(21).xlsx).
    Returns (metadata_dict, parsed_items_list).
    """
    raw_df = pd.read_excel(filepath, sheet_name=0, header=None, dtype=str).fillna("")

    meta = {
        "cost_centre": "",
        "stock_count_date": "",
        "financial_year": "",
        "financial_period": "",
        "status": "",
    }

    header_row_idx = None

    # Scan top 30 rows for metadata and table header row
    for r_idx in range(min(30, len(raw_df))):
        row_vals = [str(v).strip() for v in raw_df.iloc[r_idx].tolist()]
        row_upper = [v.upper() for v in row_vals]

        # Detect data table header row ("Product" ... "Description" ... "Quantity")
        if "PRODUCT" in row_upper and "DESCRIPTION" in row_upper and "QUANTITY" in row_upper:
            header_row_idx = r_idx
            break

        # Extract metadata opportunistically
        for c_idx, cell_u in enumerate(row_upper):
            if cell_u == "COST CENTRE" and not meta["cost_centre"]:
                for next_c in range(c_idx + 1, min(c_idx + 6, len(row_vals))):
                    if row_vals[next_c]:
                        meta["cost_centre"] = row_vals[next_c]
                        break
            elif cell_u == "STOCK COUNT DATE" and not meta["stock_count_date"]:
                for next_c in range(c_idx + 1, min(c_idx + 6, len(row_vals))):
                    if row_vals[next_c]:
                        meta["stock_count_date"] = row_vals[next_c].split(" ")[0]
                        break
            elif cell_u == "FINANCIAL YEAR" and not meta["financial_year"]:
                for next_c in range(c_idx + 1, min(c_idx + 7, len(row_vals))):
                    if row_vals[next_c]:
                        meta["financial_year"] = row_vals[next_c]
                        break
            elif cell_u == "FINANCIAL PERIOD" and not meta["financial_period"]:
                for next_c in range(c_idx + 1, min(c_idx + 7, len(row_vals))):
                    if row_vals[next_c]:
                        meta["financial_period"] = row_vals[next_c]
                        break
            elif cell_u == "STATUS" and not meta["status"]:
                for next_c in range(c_idx + 1, min(c_idx + 6, len(row_vals))):
                    if row_vals[next_c]:
                        meta["status"] = row_vals[next_c]
                        break

    if header_row_idx is None:
        raise ValueError("Could not find 'Product / Description / Quantity' header row in this Excel file.")

    hdr_row = [str(v).strip().upper() for v in raw_df.iloc[header_row_idx].tolist()]

    def _find_col(keywords: list[str]) -> int | None:
        for i, h in enumerate(hdr_row):
            for kw in keywords:
                if kw in h:
                    return i
        return None

    col_prod = _find_col(["PRODUCT"])
    col_desc = _find_col(["DESCRIPTION"])
    col_group = _find_col(["GROUP"])
    col_type = _find_col(["TYPE"])
    col_size = _find_col(["SIZE"])
    col_qty = _find_col(["QUANTITY", "QTY"])
    col_cost = _find_col(["UNIT COST"])
    col_amt = _find_col(["AMOUNT"])

    if col_prod is None or col_qty is None:
        raise ValueError("Required columns ('Product' and 'Quantity') were not found in the table.")

    items = []
    for r_idx in range(header_row_idx + 1, len(raw_df)):
        row = [str(v).strip() for v in raw_df.iloc[r_idx].tolist()]
        code = row[col_prod].upper() if col_prod < len(row) else ""

        # Skip blank lines, totals, and footer rows
        if not code or code.startswith("TOTAL") or code.startswith("SUBTOTAL") or "PAGE" in code:
            continue
        if not re.match(r"^[A-Z0-9\-_]{3,25}$", code):
            continue

        desc = row[col_desc] if col_desc is not None and col_desc < len(row) else ""
        grp = row[col_group] if col_group is not None and col_group < len(row) else ""
        typ = row[col_type] if col_type is not None and col_type < len(row) else ""
        size = row[col_size] if col_size is not None and col_size < len(row) else ""

        def _to_float(val_str: str) -> float:
            try:
                return float(str(val_str).replace(",", "").strip() or 0)
            except ValueError:
                return 0.0

        qty = _to_float(row[col_qty]) if col_qty < len(row) else 0.0
        unit_cost = _to_float(row[col_cost]) if col_cost is not None and col_cost < len(row) else 0.0
        amount = _to_float(row[col_amt]) if col_amt is not None and col_amt < len(row) else round(qty * unit_cost, 2)

        items.append({
            "code": code,
            "name": desc,
            "group": grp,
            "type": typ,
            "size": size,
            "qty": round(qty, 2),
            "unit_cost": round(unit_cost, 2),
            "amount": round(amount, 2),
        })

    return meta, items


class MonthlyOpeningStockView(ctk.CTkFrame):
    """Cost Controller Panel — Monthly Opening Stock Uploader (SCM East Asia STCCOUNT Format)."""

    def __init__(self, parent, user_info: dict = None, on_back=None):
        super().__init__(parent, fg_color=BG_DARK, corner_radius=0)
        self.pack(fill="both", expand=True, padx=18, pady=(6, 12))

        self.user_info = user_info or {}
        self.on_back = on_back
        self.outlets = get_outlets()
        self.parsed_items: list[dict] = []
        self.parsed_meta: dict = {}
        self.loaded_filepath: str = ""
        self.master_codes: set[str] = set()

        self._load_master_codes()
        self.build_ui()

    def _load_master_codes(self):
        df = load_products_df()
        if not df.empty and "Item_Code" in df.columns:
            self.master_codes = set(df["Item_Code"].astype(str).str.strip().str.upper().tolist())

    def build_ui(self):
        # Top Header Bar
        top_bar = ctk.CTkFrame(self, fg_color=BG_CARD, border_color=NEON_GOLD, border_width=2, corner_radius=12)
        top_bar.pack(fill="x", pady=(0, 8))

        hdr_row = ctk.CTkFrame(top_bar, fg_color="transparent")
        hdr_row.pack(fill="x", padx=14, pady=10)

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
            text="📅 COST CONTROLLER — MONTHLY OPENING STOCK UPLOADER",
            font=("Segoe UI", 16, "bold"),
            text_color=NEON_GOLD,
        ).pack(side="left")

        ctk.CTkLabel(
            hdr_row,
            text="Format: SCM - East Asia (STCCOUNT)",
            font=("Segoe UI", 11, "bold"),
            text_color=NEON_CYAN,
        ).pack(side="right")

        # Controls Card
        ctrl_card = ctk.CTkFrame(self, fg_color=BG_CARD, border_color="#1e3a4c", border_width=1, corner_radius=12)
        ctrl_card.pack(fill="x", pady=(0, 8))

        ctrl_row = ctk.CTkFrame(ctrl_card, fg_color="transparent")
        ctrl_row.pack(fill="x", padx=14, pady=10)

        # Year
        ctk.CTkLabel(ctrl_row, text="Financial Year:", font=("Segoe UI", 11, "bold"), text_color=TEXT_SILVER).pack(side="left", padx=(0, 6))
        cur_year = datetime.date.today().year
        self.year_combo = ctk.CTkComboBox(
            ctrl_row,
            values=[str(cur_year - 1), str(cur_year), str(cur_year + 1)],
            width=90,
            height=32,
            fg_color="#071118",
            border_color=NEON_GOLD,
            button_color=NEON_GOLD,
            text_color=TEXT_WHITE,
            font=("Segoe UI", 12, "bold"),
        )
        self.year_combo.set(str(cur_year))
        self.year_combo.pack(side="left", padx=(0, 14))

        # Month
        ctk.CTkLabel(ctrl_row, text="Opening Month:", font=("Segoe UI", 11, "bold"), text_color=TEXT_SILVER).pack(side="left", padx=(0, 6))
        self.month_combo = ctk.CTkComboBox(
            ctrl_row,
            values=MONTH_OPTIONS,
            width=155,
            height=32,
            fg_color="#071118",
            border_color=NEON_GOLD,
            button_color=NEON_GOLD,
            text_color=TEXT_WHITE,
            font=("Segoe UI", 12, "bold"),
        )
        self.month_combo.set(MONTH_OPTIONS[datetime.date.today().month - 1])
        self.month_combo.pack(side="left", padx=(0, 14))

        # Outlet
        ctk.CTkLabel(ctrl_row, text="Target Outlet:", font=("Segoe UI", 11, "bold"), text_color=TEXT_SILVER).pack(side="left", padx=(0, 6))
        self.outlet_combo = ctk.CTkComboBox(
            ctrl_row,
            values=self.outlets,
            width=230,
            height=32,
            fg_color="#071118",
            border_color=NEON_CYAN,
            button_color=NEON_CYAN,
            text_color=TEXT_WHITE,
            font=("Segoe UI", 12, "bold"),
        )
        if self.outlets:
            self.outlet_combo.set(self.outlets[0])
        self.outlet_combo.pack(side="left", padx=(0, 14))

        # Browse Excel Button
        ctk.CTkButton(
            ctrl_row,
            text="📂 BROWSE CLOSING EXCEL",
            command=self.browse_and_parse_excel,
            fg_color="#0d2138",
            hover_color="#15365c",
            border_color=ELECTRIC_BLUE,
            border_width=2,
            text_color=ELECTRIC_BLUE,
            font=("Segoe UI", 12, "bold"),
            height=34,
            width=210,
        ).pack(side="right")

        # Metadata Banner
        self.meta_lbl = ctk.CTkLabel(
            ctrl_card,
            text="ℹ️ Select Financial Year, Opening Month (saves as YYYY-MM-01), Outlet, then browse last month's Stock Count Excel file.",
            font=("Segoe UI", 11, "bold"),
            text_color=NEON_CYAN,
            anchor="w",
        )
        self.meta_lbl.pack(fill="x", padx=14, pady=(0, 8))

        # Preview Table Card
        tbl_card = ctk.CTkFrame(self, fg_color=BG_CARD, border_color=NEON_GREEN, border_width=2, corner_radius=12)
        tbl_card.pack(fill="both", expand=True)

        t_hdr = ctk.CTkFrame(tbl_card, fg_color="transparent")
        t_hdr.pack(fill="x", padx=14, pady=(8, 4))

        ctk.CTkLabel(
            t_hdr,
            text="📋 PARSED OPENING STOCK PREVIEW (LAST MONTH CLOSING → CURRENT MONTH OPENING)",
            font=("Segoe UI", 13, "bold"),
            text_color=NEON_GREEN,
        ).pack(side="left")

        ctk.CTkButton(
            t_hdr,
            text="✅ UPLOAD & OVERWRITE OPENING STOCK",
            command=self.save_opening_stock,
            fg_color="#133829",
            hover_color="#1e5941",
            border_color=NEON_GREEN,
            border_width=2,
            text_color=NEON_GREEN,
            font=("Segoe UI", 12, "bold"),
            height=34,
            width=285,
        ).pack(side="right")

        wrap = ctk.CTkFrame(tbl_card, fg_color="transparent")
        wrap.pack(fill="both", expand=True, padx=14, pady=(2, 6))

        style = ttk.Style()
        style.theme_use("default")
        style.configure("OpenStock.Treeview", background="#071118", foreground="#ffffff", rowheight=24, fieldbackground="#071118", borderwidth=0, font=("Segoe UI", 10))
        style.configure("OpenStock.Treeview.Heading", background="#102638", foreground=NEON_CYAN, font=("Segoe UI", 10, "bold"))
        style.map("OpenStock.Treeview", background=[("selected", "#006d8f")])

        scroll = ttk.Scrollbar(wrap, orient="vertical")
        cols = ("Code", "Name", "Type", "Size", "Qty", "Unit_Cost", "Amount", "Master_Status")
        self.tree = ttk.Treeview(wrap, columns=cols, show="headings", style="OpenStock.Treeview", yscrollcommand=scroll.set, selectmode="browse")
        scroll.config(command=self.tree.yview)
        scroll.pack(side="right", fill="y")
        self.tree.pack(side="left", fill="both", expand=True)

        for cid, htxt, w, al in [
            ("Code", "Item Code", 110, "center"),
            ("Name", "Product Description", 290, "w"),
            ("Type", "Type", 75, "center"),
            ("Size", "Size", 90, "center"),
            ("Qty", "Opening Qty", 90, "e"),
            ("Unit_Cost", "Unit Cost (LKR)", 105, "e"),
            ("Amount", "Amount (LKR)", 115, "e"),
            ("Master_Status", "Master Check", 110, "center"),
        ]:
            self.tree.heading(cid, text=htxt)
            self.tree.column(cid, width=w, anchor=al)

        footer = ctk.CTkFrame(tbl_card, fg_color="#091620", corner_radius=8, height=40)
        footer.pack(fill="x", padx=14, pady=(2, 10))
        footer.pack_propagate(False)

        self.summary_lbl = ctk.CTkLabel(
            footer,
            text="ROWS: 0   |   TOTAL QTY: 0.00   |   TOTAL VALUE: 0.00 LKR   |   UNMATCHED IN MASTER: 0",
            font=("Segoe UI", 12, "bold"),
            text_color=NEON_GOLD,
        )
        self.summary_lbl.pack(side="left", padx=14)

    def browse_and_parse_excel(self):
        filepath = filedialog.askopenfilename(
            title="Select Last Month Closing Stock Excel (SCM STCCOUNT)",
            filetypes=[("Excel Files", "*.xlsx *.xls")],
        )
        if not filepath:
            return

        try:
            meta, items = parse_scm_stock_count_excel(filepath)
        except Exception as e:
            messagebox.showerror("Excel Parse Error", f"Failed to read Stock Count Excel:\n{e}")
            return

        if not items:
            messagebox.showwarning("No Items Found", "No valid beverage rows were detected in this Excel file.")
            return

        self.loaded_filepath = filepath
        self.parsed_meta = meta
        self.parsed_items = items
        self._load_master_codes()

        self.meta_lbl.configure(
            text=f"✔ File: {os.path.basename(filepath)}   |   Cost Centre: {meta.get('cost_centre') or 'N/A'}   |   "
                 f"Count Date: {meta.get('stock_count_date') or 'N/A'}   |   Period: {meta.get('financial_period') or 'N/A'}   |   "
                 f"Status: {meta.get('status') or 'N/A'}",
            text_color=NEON_GREEN,
        )

        for i in self.tree.get_children():
            self.tree.delete(i)

        tot_qty = 0.0
        tot_amt = 0.0
        unmatched = 0

        for it in items:
            in_master = it["code"] in self.master_codes
            if not in_master:
                unmatched += 1
            self.tree.insert("", "end", values=(
                it["code"],
                it["name"],
                it["type"],
                it["size"],
                f"{it['qty']:.2f}",
                f"{it['unit_cost']:,.2f}",
                f"{it['amount']:,.2f}",
                "✔ Matched" if in_master else "⚠ New Code",
            ))
            tot_qty += it["qty"]
            tot_amt += it["amount"]

        self.summary_lbl.configure(
            text=f"ROWS: {len(items)}   |   TOTAL QTY: {tot_qty:,.2f}   |   TOTAL VALUE: {tot_amt:,.2f} LKR   |   UNMATCHED IN MASTER: {unmatched}"
        )

    def save_opening_stock(self):
        if not self.parsed_items:
            messagebox.showwarning("No Data", "Please browse and load a Stock Count Excel file first.")
            return

        year_str = self.year_combo.get().strip()
        month_num = self.month_combo.get().split("-")[0].strip().zfill(2)
        opening_date_str = f"{year_str}-{month_num}-01"
        outlet_name = self.outlet_combo.get().strip()

        if not outlet_name:
            messagebox.showwarning("Select Outlet", "Please select a Target Outlet.")
            return

        confirm = messagebox.askyesno(
            "Confirm Opening Stock Overwrite",
            f"Upload {len(self.parsed_items)} item(s) as Opening Stock?\n\n"
            f"Target Outlet: {outlet_name}\n"
            f"Opening Date: {opening_date_str}\n\n"
            f"Note: Any existing Opening_Stock for this outlet on {opening_date_str} will be OVERWRITTEN.",
        )
        if not confirm:
            return

        user_tag = f"{self.user_info.get('full_name', 'Cost Controller')} ({self.user_info.get('emp_no', '')})"
        mov_df = load_movements_df()

        # Overwrite existing Opening_Stock rows for this exact (Date + Outlet)
        for it in self.parsed_items:
            code = it["code"]
            qty_str = f"{it['qty']:.2f}"

            mask = (
                (mov_df["Date"] == opening_date_str)
                & (mov_df["Outlet"] == outlet_name)
                & (mov_df["Item_Code"] == code)
            )
            if mask.any():
                r_idx = mov_df.index[mask][0]
                mov_df.loc[r_idx, "Opening_Stock"] = qty_str
                mov_df.loc[r_idx, "Updated_By"] = user_tag
            else:
                row_data = {
                    "Date": opening_date_str,
                    "Outlet": outlet_name,
                    "Item_Code": code,
                    "Opening_Stock": qty_str,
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
                mov_df = pd.concat([mov_df, pd.DataFrame([row_data])], ignore_index=True)

        save_movements_df(mov_df)
        messagebox.showinfo(
            "Opening Stock Updated",
            f"✅ Successfully uploaded & overwritten Opening Stock!\n\n"
            f"Outlet: {outlet_name}\n"
            f"Opening Date: {opening_date_str}\n"
            f"Items Updated: {len(self.parsed_items)}",
        )