import os
import datetime
import pandas as pd
import customtkinter as ctk
from tkinter import ttk, messagebox

MASTER_FILE = "Master_Data.xlsx"
PRODUCT_SHEET = "Beverage_Master"

# Luxury Neon Dark Palette
BG_DARK = "#060d13"
BG_CARD = "#0c1a24"
NEON_CYAN = "#00f0ff"
NEON_GOLD = "#ffb703"
NEON_GREEN = "#06d6a0"
NEON_RED = "#ef476f"
TEXT_WHITE = "#ffffff"
TEXT_SILVER = "#94a3b8"

BEVERAGE_TYPES = [
    "Whisky",
    "Vodka",
    "Gin",
    "Rum",
    "Tequila",
    "Brandy",
    "Red Wine",
    "White Wine",
    "Sparkling wine",
    "Beer",
    "Liqueurs",
    "Soft Drinks",
    "Water",
    "Syrup",
    "Puree",
    "Cider",
    "Aperethife",
    "Sake",
    "Toddy & Juices",
    "Other",
]

UOM_TYPES = ["BTL", "CAN", "DRUM", "PKT"]

PRODUCT_COLUMNS = [
    "Item_Code",
    "Item_Name",
    "Category",
    "UOM",
    "Capacity_ML",
    "Unit_Cost_LKR",
    "Status",
    "Last_Updated",
]


def ensure_product_sheet():
    """Ensures Beverage_Master sheet exists with the exact schema while keeping other sheets intact."""
    if not os.path.exists(MASTER_FILE):
        df = pd.DataFrame(columns=PRODUCT_COLUMNS)
        with pd.ExcelWriter(MASTER_FILE, engine="openpyxl") as writer:
            df.to_excel(writer, sheet_name=PRODUCT_SHEET, index=False)
        return

    try:
        xl = pd.ExcelFile(MASTER_FILE)
        if PRODUCT_SHEET not in xl.sheet_names:
            df = pd.DataFrame(columns=PRODUCT_COLUMNS)
            with pd.ExcelWriter(MASTER_FILE, engine="openpyxl", mode="a") as writer:
                df.to_excel(writer, sheet_name=PRODUCT_SHEET, index=False)
    except Exception:
        pass


def load_products_df() -> pd.DataFrame:
    ensure_product_sheet()
    try:
        df = pd.read_excel(MASTER_FILE, sheet_name=PRODUCT_SHEET, dtype=str)
        df = df.fillna("")
        for col in PRODUCT_COLUMNS:
            if col not in df.columns:
                if col == "UOM":
                    df[col] = "BTL"
                elif col == "Capacity_ML":
                    df[col] = "750"
                elif col == "Status":
                    df[col] = "Active"
                else:
                    df[col] = ""
        return df[PRODUCT_COLUMNS]
    except Exception:
        return pd.DataFrame(columns=PRODUCT_COLUMNS)


def save_products_df(df: pd.DataFrame):
    """Safely writes updated Beverage_Master sheet into Master_Data.xlsx without touching Outlets or User_Profiles."""
    ensure_product_sheet()
    other_sheets = {}
    if os.path.exists(MASTER_FILE):
        try:
            xl = pd.ExcelFile(MASTER_FILE)
            for s in xl.sheet_names:
                if s != PRODUCT_SHEET:
                    other_sheets[s] = pd.read_excel(MASTER_FILE, sheet_name=s)
        except Exception:
            pass

    with pd.ExcelWriter(MASTER_FILE, engine="openpyxl") as writer:
        for s_name, s_df in other_sheets.items():
            s_df.to_excel(writer, sheet_name=s_name, index=False)
        df.to_excel(writer, sheet_name=PRODUCT_SHEET, index=False)


class ProductCodeCreationView(ctk.CTkFrame):
    """Module 02: Product Code Creation & Master Product Editor."""

    def __init__(self, parent):
        super().__init__(parent, fg_color=BG_DARK, corner_radius=0)
        self.pack(fill="both", expand=True, padx=35, pady=(5, 20))

        self.editing_original_code = None
        self.build_ui()
        self.refresh_table()

    def build_ui(self):
        # Header Row
        title_frame = ctk.CTkFrame(self, fg_color="transparent")
        title_frame.pack(fill="x", pady=(0, 10))

        ctk.CTkLabel(
            title_frame,
            text="02. PRODUCT CODE CREATION & MASTER EDITOR",
            font=("Segoe UI", 24, "bold"),
            text_color=NEON_GOLD,
        ).pack(side="left")

        ctk.CTkLabel(
            title_frame,
            text="Updates Master_Data.xlsx (Beverage_Master) Directly",
            font=("Segoe UI", 12, "bold"),
            text_color=NEON_GREEN,
        ).pack(side="right")

        # Main Split Container: Left Form + Right Master Table
        body = ctk.CTkFrame(self, fg_color="transparent")
        body.pack(fill="both", expand=True)
        body.grid_columnconfigure(0, weight=2, uniform="prod_split")
        body.grid_columnconfigure(1, weight=3, uniform="prod_split")
        body.grid_rowconfigure(0, weight=1)

        # ==================== LEFT CARD: PRODUCT FORM ====================
        form_card = ctk.CTkFrame(
            body,
            fg_color=BG_CARD,
            border_color=NEON_GOLD,
            border_width=2,
            corner_radius=14,
        )
        form_card.grid(row=0, column=0, sticky="nsew", padx=(0, 14))

        ctk.CTkLabel(
            form_card,
            text="CREATE / EDIT BEVERAGE ITEM",
            font=("Segoe UI", 16, "bold"),
            text_color=TEXT_WHITE,
        ).pack(pady=(14, 10))

        # 1. Product Code (Manual Entry / Copy-Paste)
        self._add_label(form_card, "Product Code (Manual / Copy-Paste) *")
        self.code_entry = ctk.CTkEntry(
            form_card,
            placeholder_text="e.g. B060800160CP",
            fg_color="#071118",
            border_color=NEON_GOLD,
            border_width=1,
            text_color=TEXT_WHITE,
            font=("Segoe UI", 13, "bold"),
            height=35,
        )
        self.code_entry.pack(fill="x", padx=22, pady=(2, 8))

        # 2. Product Description (Manual Entry / Copy-Paste)
        self._add_label(form_card, "Product Description *")
        self.desc_entry = ctk.CTkEntry(
            form_card,
            placeholder_text="e.g. WHI (JOHNNIE WALKER) RED LABEL 750ML SCO",
            fg_color="#071118",
            border_color="#2a485c",
            text_color=TEXT_WHITE,
            font=("Segoe UI", 12, "bold"),
            height=35,
        )
        self.desc_entry.pack(fill="x", padx=22, pady=(2, 8))

        # 3. Beverage Type Dropdown
        self._add_label(form_card, "Beverage Type *")
        self.type_var = ctk.StringVar(value=BEVERAGE_TYPES[0])
        self.type_menu = ctk.CTkOptionMenu(
            form_card,
            values=BEVERAGE_TYPES,
            variable=self.type_var,
            fg_color="#071118",
            button_color=NEON_GOLD,
            button_hover_color="#d99b02",
            text_color=TEXT_WHITE,
            dropdown_fg_color=BG_CARD,
            font=("Segoe UI", 13, "bold"),
            height=35,
        )
        self.type_menu.pack(fill="x", padx=22, pady=(2, 8))

        # 4. UOM Dropdown (BTL, CAN, DRUM, PKT) & Capacity (ML) side-by-side
        row_split = ctk.CTkFrame(form_card, fg_color="transparent")
        row_split.pack(fill="x", padx=22, pady=(2, 8))
        row_split.grid_columnconfigure(0, weight=1)
        row_split.grid_columnconfigure(1, weight=1)

        left_sub = ctk.CTkFrame(row_split, fg_color="transparent")
        left_sub.grid(row=0, column=0, sticky="nsew", padx=(0, 8))
        ctk.CTkLabel(
            left_sub,
            text="Pack Type (UOM) *",
            font=("Segoe UI", 12, "bold"),
            text_color=TEXT_SILVER,
        ).pack(anchor="w")

        self.uom_var = ctk.StringVar(value="BTL")
        self.uom_menu = ctk.CTkOptionMenu(
            left_sub,
            values=UOM_TYPES,
            variable=self.uom_var,
            fg_color="#071118",
            button_color=NEON_CYAN,
            button_hover_color="#00b8c4",
            text_color=TEXT_WHITE,
            dropdown_fg_color=BG_CARD,
            font=("Segoe UI", 13, "bold"),
            height=35,
        )
        self.uom_menu.pack(fill="x", pady=(2, 0))

        right_sub = ctk.CTkFrame(row_split, fg_color="transparent")
        right_sub.grid(row=0, column=1, sticky="nsew", padx=(8, 0))
        ctk.CTkLabel(
            right_sub,
            text="Capacity (ML) *",
            font=("Segoe UI", 12, "bold"),
            text_color=TEXT_SILVER,
        ).pack(anchor="w")

        self.capacity_entry = ctk.CTkEntry(
            right_sub,
            placeholder_text="e.g. 750",
            fg_color="#071118",
            border_color="#2a485c",
            text_color=TEXT_WHITE,
            font=("Segoe UI", 13, "bold"),
            height=35,
        )
        self.capacity_entry.pack(fill="x", pady=(2, 0))

        # 5. Unit Cost (LKR) & Status side-by-side
        row_split2 = ctk.CTkFrame(form_card, fg_color="transparent")
        row_split2.pack(fill="x", padx=22, pady=(2, 14))
        row_split2.grid_columnconfigure(0, weight=1)
        row_split2.grid_columnconfigure(1, weight=1)

        cost_sub = ctk.CTkFrame(row_split2, fg_color="transparent")
        cost_sub.grid(row=0, column=0, sticky="nsew", padx=(0, 8))
        ctk.CTkLabel(
            cost_sub,
            text="Unit Cost (LKR)",
            font=("Segoe UI", 12, "bold"),
            text_color=TEXT_SILVER,
        ).pack(anchor="w")

        self.cost_entry = ctk.CTkEntry(
            cost_sub,
            placeholder_text="e.g. 14500.00",
            fg_color="#071118",
            border_color="#2a485c",
            text_color=TEXT_WHITE,
            font=("Segoe UI", 13, "bold"),
            height=35,
        )
        self.cost_entry.pack(fill="x", pady=(2, 0))

        status_sub = ctk.CTkFrame(row_split2, fg_color="transparent")
        status_sub.grid(row=0, column=1, sticky="nsew", padx=(8, 0))
        ctk.CTkLabel(
            status_sub,
            text="Item Status",
            font=("Segoe UI", 12, "bold"),
            text_color=TEXT_SILVER,
        ).pack(anchor="w")

        self.status_var = ctk.StringVar(value="Active")
        self.status_menu = ctk.CTkOptionMenu(
            status_sub,
            values=["Active", "Inactive"],
            variable=self.status_var,
            fg_color="#071118",
            button_color="#1d3b4d",
            text_color=NEON_GREEN,
            dropdown_fg_color=BG_CARD,
            font=("Segoe UI", 13, "bold"),
            height=35,
        )
        self.status_menu.pack(fill="x", pady=(2, 0))

        # Action Buttons
        btn_row = ctk.CTkFrame(form_card, fg_color="transparent")
        btn_row.pack(fill="x", padx=22, pady=(4, 14))

        ctk.CTkButton(
            btn_row,
            text="SAVE / UPDATE ITEM",
            command=self.save_product,
            fg_color="#133829",
            hover_color="#1c543d",
            border_color=NEON_GREEN,
            border_width=2,
            text_color=NEON_GREEN,
            font=("Segoe UI", 13, "bold"),
            height=40,
        ).pack(side="left", fill="x", expand=True, padx=(0, 6))

        ctk.CTkButton(
            btn_row,
            text="CLEAR",
            command=self.clear_form,
            fg_color="#16242f",
            hover_color="#233747",
            text_color=TEXT_SILVER,
            font=("Segoe UI", 13, "bold"),
            width=90,
            height=40,
        ).pack(side="right")

        # ==================== RIGHT CARD: MASTER PRODUCT TABLE ====================
        table_card = ctk.CTkFrame(
            body,
            fg_color=BG_CARD,
            border_color="#1e3a4c",
            border_width=2,
            corner_radius=14,
        )
        table_card.grid(row=0, column=1, sticky="nsew")

        top_bar = ctk.CTkFrame(table_card, fg_color="transparent")
        top_bar.pack(fill="x", padx=16, pady=(12, 8))

        self.search_entry = ctk.CTkEntry(
            top_bar,
            placeholder_text="🔍 Search by Product Code, Description or Type...",
            fg_color="#071118",
            border_color=NEON_CYAN,
            border_width=1,
            text_color=TEXT_WHITE,
            font=("Segoe UI", 12),
            height=34,
        )
        self.search_entry.pack(side="left", fill="x", expand=True, padx=(0, 10))
        self.search_entry.bind("<KeyRelease>", lambda e: self.refresh_table())

        ctk.CTkButton(
            top_bar,
            text="DELETE ITEM",
            command=self.delete_selected_product,
            fg_color="#2e1118",
            hover_color="#4a1925",
            border_color=NEON_RED,
            border_width=1,
            text_color=NEON_RED,
            font=("Segoe UI", 11, "bold"),
            width=115,
            height=34,
        ).pack(side="right")

        # Treeview Styling
        style = ttk.Style()
        style.theme_use("default")
        style.configure(
            "Prod.Treeview",
            background="#08121a",
            foreground="#ffffff",
            rowheight=30,
            fieldbackground="#08121a",
            borderwidth=0,
            font=("Segoe UI", 11),
        )
        style.configure(
            "Prod.Treeview.Heading",
            background="#112636",
            foreground=NEON_GOLD,
            font=("Segoe UI", 11, "bold"),
            borderwidth=1,
        )
        style.map("Prod.Treeview", background=[("selected", "#1a3c54")])

        cols = ("Item_Code", "Item_Name", "Category", "UOM", "Capacity_ML", "Unit_Cost_LKR", "Status")
        self.tree = ttk.Treeview(
            table_card,
            columns=cols,
            show="headings",
            style="Prod.Treeview",
        )

        headers = {
            "Item_Code": ("Product Code", 115),
            "Item_Name": ("Description", 235),
            "Category": ("Type", 105),
            "UOM": ("UOM", 55),
            "Capacity_ML": ("ML", 60),
            "Unit_Cost_LKR": ("Cost (LKR)", 85),
            "Status": ("Status", 65),
        }
        for col_id, (title, width) in headers.items():
            self.tree.heading(col_id, text=title)
            align = "center" if col_id in ("Item_Code", "UOM", "Capacity_ML", "Status") else ("e" if col_id == "Unit_Cost_LKR" else "w")
            self.tree.column(col_id, width=width, anchor=align)

        self.tree.pack(fill="both", expand=True, padx=16, pady=(2, 14))
        self.tree.bind("<<TreeviewSelect>>", self.on_row_select)

    def _add_label(self, parent, text):
        ctk.CTkLabel(
            parent,
            text=text,
            font=("Segoe UI", 12, "bold"),
            text_color=TEXT_SILVER,
        ).pack(anchor="w", padx=24)

    def save_product(self):
        code = self.code_entry.get().strip().upper()
        desc = self.desc_entry.get().strip()
        bev_type = self.type_var.get().strip()
        uom = self.uom_var.get().strip()
        cap_raw = self.capacity_entry.get().strip()
        cost_raw = self.cost_entry.get().strip() or "0"
        status = self.status_var.get().strip()

        if not code or not desc or not cap_raw:
            messagebox.showwarning("Missing Fields", "Please fill Product Code, Description, and Capacity (ML).")
            return

        # Validate Capacity is numeric
        try:
            cap_val = float(cap_raw)
            if cap_val <= 0:
                raise ValueError
            cap_str = str(int(cap_val)) if cap_val.is_integer() else str(cap_val)
        except ValueError:
            messagebox.showerror("Invalid Capacity", "Capacity (ML) must be a valid positive number (e.g. 750).")
            return

        # Validate Cost is numeric
        try:
            cost_val = float(cost_raw.replace(",", ""))
            cost_str = f"{cost_val:.2f}"
        except ValueError:
            messagebox.showerror("Invalid Cost", "Unit Cost (LKR) must be a valid number (e.g. 14500.00).")
            return

        df = load_products_df()
        today_str = datetime.date.today().strftime("%Y-%m-%d")

        # Support updating existing item (even if Controller edited the Product Code)
        target_code = self.editing_original_code if self.editing_original_code else code

        if target_code in df["Item_Code"].values:
            # Prevent duplicate if renamed to another existing code
            if code != target_code and code in df["Item_Code"].values:
                messagebox.showerror("Duplicate Code", f"Product Code '{code}' already exists in Master File!")
                return

            idx = df.index[df["Item_Code"] == target_code][0]
            df.loc[idx, "Item_Code"] = code
            df.loc[idx, "Item_Name"] = desc
            df.loc[idx, "Category"] = bev_type
            df.loc[idx, "UOM"] = uom
            df.loc[idx, "Capacity_ML"] = cap_str
            df.loc[idx, "Unit_Cost_LKR"] = cost_str
            df.loc[idx, "Status"] = status
            df.loc[idx, "Last_Updated"] = today_str
            msg = f"Product '{code}' updated in Master_Data.xlsx!"
        else:
            new_row = pd.DataFrame([{
                "Item_Code": code,
                "Item_Name": desc,
                "Category": bev_type,
                "UOM": uom,
                "Capacity_ML": cap_str,
                "Unit_Cost_LKR": cost_str,
                "Status": status,
                "Last_Updated": today_str,
            }])
            df = pd.concat([df, new_row], ignore_index=True)
            msg = f"New Product '{code}' saved to Master_Data.xlsx!"

        save_products_df(df)
        self.refresh_table()
        self.clear_form()
        messagebox.showinfo("Master File Updated", msg)

    def clear_form(self):
        self.editing_original_code = None
        self.code_entry.delete(0, "end")
        self.desc_entry.delete(0, "end")
        self.type_var.set(BEVERAGE_TYPES[0])
        self.uom_var.set("BTL")
        self.capacity_entry.delete(0, "end")
        self.cost_entry.delete(0, "end")
        self.status_var.set("Active")

    def refresh_table(self):
        for item in self.tree.get_children():
            self.tree.delete(item)

        query = self.search_entry.get().strip().lower()
        df = load_products_df()

        for _, row in df.iterrows():
            if query:
                haystack = f"{row['Item_Code']} {row['Item_Name']} {row['Category']}".lower()
                if query not in haystack:
                    continue
            self.tree.insert(
                "",
                "end",
                values=(
                    row["Item_Code"],
                    row["Item_Name"],
                    row["Category"],
                    row["UOM"],
                    row["Capacity_ML"],
                    row["Unit_Cost_LKR"],
                    row["Status"],
                ),
            )

    def on_row_select(self, event):
        selected = self.tree.selection()
        if not selected:
            return
        values = self.tree.item(selected[0], "values")
        code, desc, bev_type, uom, cap_ml, cost_lkr, status = values

        self.editing_original_code = code

        self.code_entry.delete(0, "end")
        self.code_entry.insert(0, code)

        self.desc_entry.delete(0, "end")
        self.desc_entry.insert(0, desc)

        if bev_type in BEVERAGE_TYPES:
            self.type_var.set(bev_type)
        if uom in UOM_TYPES:
            self.uom_var.set(uom)

        self.capacity_entry.delete(0, "end")
        self.capacity_entry.insert(0, cap_ml)

        self.cost_entry.delete(0, "end")
        self.cost_entry.insert(0, cost_lkr)

        self.status_var.set(status)

    def delete_selected_product(self):
        selected = self.tree.selection()
        if not selected:
            messagebox.showinfo("Select Item", "Please click an item row in the table first.")
            return
        code = self.tree.item(selected[0], "values")[0]
        if messagebox.askyesno("Confirm Delete", f"Remove Product '{code}' from Master Product File?"):
            df = load_products_df()
            df = df[df["Item_Code"] != code]
            save_products_df(df)
            self.refresh_table()
            self.clear_form()