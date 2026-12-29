import os
import datetime
import pandas as pd
import customtkinter as ctk
from tkinter import ttk, filedialog, messagebox
from product_manager import (
    PRODUCT_COLUMNS,
    BEVERAGE_TYPES,
    UOM_TYPES,
    load_products_df,
    save_products_df,
)

# Luxury Neon Dark Palette
BG_DARK = "#060d13"
BG_CARD = "#0c1a24"
NEON_CYAN = "#00f0ff"
NEON_GOLD = "#ffb703"
NEON_GREEN = "#06d6a0"
NEON_RED = "#ef476f"
TEXT_WHITE = "#ffffff"
TEXT_SILVER = "#94a3b8"


# Flexible header aliases so BirchStreet / custom Excel exports map automatically
COLUMN_ALIASES = {
    "Item_Code": ["item_code", "product_code", "code", "item code", "product code", "sku", "id"],
    "Item_Name": ["item_name", "description", "item_description", "product_name", "name", "item description", "product description", "item"],
    "Category": ["category", "type", "beverage_type", "group", "bev_type", "class"],
    "UOM": ["uom", "unit", "pack", "pack_type", "unit_of_measure"],
    "Capacity_ML": ["capacity_ml", "capacity", "ml", "volume", "size", "bottle_size", "vol"],
    "Unit_Cost_LKR": ["unit_cost_lkr", "unit_cost", "cost", "price", "unit_price", "cost_lkr", "rate"],
    "Status": ["status", "active", "state"],
}


def map_uploaded_dataframe(raw_df: pd.DataFrame) -> pd.DataFrame:
    """Normalizes uploaded Excel/CSV columns into the exact Beverage_Master schema."""
    raw_df = raw_df.dropna(how="all").fillna("")
    lower_cols = {str(c).strip().lower(): c for c in raw_df.columns}

    mapped = {}
    for target_col, aliases in COLUMN_ALIASES.items():
        found_col = None
        for alias in aliases:
            if alias in lower_cols:
                found_col = lower_cols[alias]
                break
        if found_col is not None:
            mapped[target_col] = raw_df[found_col].astype(str).str.strip()
        else:
            mapped[target_col] = pd.Series([""] * len(raw_df))

    clean_df = pd.DataFrame(mapped)

    # Filter out rows without Item_Code or Item_Name
    clean_df["Item_Code"] = clean_df["Item_Code"].str.upper()
    clean_df = clean_df[(clean_df["Item_Code"] != "") & (clean_df["Item_Name"] != "")].copy()

    # Standardize Category
    valid_cat_map = {c.lower(): c for c in BEVERAGE_TYPES}
    clean_df["Category"] = clean_df["Category"].apply(
        lambda x: valid_cat_map.get(x.lower(), x if x else "Other")
    )

    # Standardize UOM (BTL, CAN, DRUM, PKT)
    clean_df["UOM"] = clean_df["UOM"].str.upper().apply(
        lambda x: x if x in UOM_TYPES else "BTL"
    )

    # Standardize Capacity_ML
    def clean_ml(val):
        try:
            num = float(str(val).lower().replace("ml", "").strip())
            if num <= 0:
                return "750"
            return str(int(num)) if num.is_integer() else str(num)
        except ValueError:
            return "750"

    clean_df["Capacity_ML"] = clean_df["Capacity_ML"].apply(clean_ml)

    # Standardize Unit_Cost_LKR
    def clean_cost(val):
        try:
            num = float(str(val).replace(",", "").strip())
            return f"{num:.2f}"
        except ValueError:
            return "0.00"

    clean_df["Unit_Cost_LKR"] = clean_df["Unit_Cost_LKR"].apply(clean_cost)

    # Standardize Status
    clean_df["Status"] = clean_df["Status"].apply(
        lambda x: "Inactive" if str(x).strip().lower() == "inactive" else "Active"
    )

    today_str = datetime.date.today().strftime("%Y-%m-%d")
    clean_df["Last_Updated"] = today_str

    # Drop duplicate codes within the uploaded file itself (keep last)
    clean_df = clean_df.drop_duplicates(subset=["Item_Code"], keep="last").reset_index(drop=True)
    return clean_df[PRODUCT_COLUMNS]


class MasterProductUploadView(ctk.CTkFrame):
    """Module 03: Bulk Excel/CSV Upload & Preview for Master Beverage File."""

    def __init__(self, parent):
        super().__init__(parent, fg_color=BG_DARK, corner_radius=0)
        self.pack(fill="both", expand=True, padx=35, pady=(5, 20))

        self.staged_df = pd.DataFrame(columns=PRODUCT_COLUMNS)
        self.build_ui()

    def build_ui(self):
        # Header Row
        title_frame = ctk.CTkFrame(self, fg_color="transparent")
        title_frame.pack(fill="x", pady=(0, 10))

        ctk.CTkLabel(
            title_frame,
            text="03. MASTER PRODUCT FILE UPLOAD (BULK IMPORT)",
            font=("Segoe UI", 24, "bold"),
            text_color=NEON_GOLD,
        ).pack(side="left")

        ctk.CTkButton(
            title_frame,
            text="⬇  DOWNLOAD SAMPLE TEMPLATE (.xlsx)",
            command=self.download_template,
            fg_color="#0e2a38",
            hover_color="#164257",
            border_color=NEON_CYAN,
            border_width=1,
            text_color=NEON_CYAN,
            font=("Segoe UI", 12, "bold"),
            height=36,
            width=270,
        ).pack(side="right")

        # Top Control Card (File Picker + Import Mode + Summary)
        control_card = ctk.CTkFrame(
            self,
            fg_color=BG_CARD,
            border_color=NEON_GOLD,
            border_width=2,
            corner_radius=14,
        )
        control_card.pack(fill="x", pady=(0, 12))

        row1 = ctk.CTkFrame(control_card, fg_color="transparent")
        row1.pack(fill="x", padx=20, pady=(14, 8))

        ctk.CTkButton(
            row1,
            text="📂  SELECT EXCEL / CSV FILE",
            command=self.select_and_preview_file,
            fg_color="#2b210a",
            hover_color="#473610",
            border_color=NEON_GOLD,
            border_width=2,
            text_color=NEON_GOLD,
            font=("Segoe UI", 13, "bold"),
            height=40,
            width=230,
        ).pack(side="left", padx=(0, 14))

        self.file_lbl = ctk.CTkLabel(
            row1,
            text="No file selected yet. Click 'Select Excel / CSV File' to preview items.",
            font=("Segoe UI", 13),
            text_color=TEXT_SILVER,
        )
        self.file_lbl.pack(side="left", fill="x", expand=True)

        # Row 2: Import Mode Radio Buttons + Confirm Button
        row2 = ctk.CTkFrame(control_card, fg_color="transparent")
        row2.pack(fill="x", padx=20, pady=(4, 14))

        ctk.CTkLabel(
            row2,
            text="Import Mode:",
            font=("Segoe UI", 13, "bold"),
            text_color=TEXT_WHITE,
        ).pack(side="left", padx=(0, 12))

        self.mode_var = ctk.StringVar(value="merge")
        ctk.CTkRadioButton(
            row2,
            text="Merge (Update Existing + Add New)",
            variable=self.mode_var,
            value="merge",
            command=self.update_stats_banner,
            font=("Segoe UI", 12, "bold"),
            text_color=NEON_GREEN,
            fg_color=NEON_GREEN,
        ).pack(side="left", padx=(0, 20))

        ctk.CTkRadioButton(
            row2,
            text="Full Replace (Overwrite Master List)",
            variable=self.mode_var,
            value="replace",
            command=self.update_stats_banner,
            font=("Segoe UI", 12, "bold"),
            text_color=NEON_RED,
            fg_color=NEON_RED,
        ).pack(side="left", padx=(0, 20))

        self.import_btn = ctk.CTkButton(
            row2,
            text="✔  CONFIRM & IMPORT TO MASTER",
            command=self.confirm_import,
            state="disabled",
            fg_color="#133829",
            hover_color="#1c543d",
            border_color=NEON_GREEN,
            border_width=2,
            text_color=NEON_GREEN,
            font=("Segoe UI", 13, "bold"),
            height=40,
            width=260,
        )
        self.import_btn.pack(side="right")

        # Preview Table Card
        table_card = ctk.CTkFrame(
            self,
            fg_color=BG_CARD,
            border_color="#1e3a4c",
            border_width=2,
            corner_radius=14,
        )
        table_card.pack(fill="both", expand=True)

        self.stats_lbl = ctk.CTkLabel(
            table_card,
            text="PREVIEW TABLE — Ready for File Upload (Required Columns: Item_Code, Item_Name, Category, UOM, Capacity_ML, Unit_Cost_LKR)",
            font=("Segoe UI", 12, "bold"),
            text_color=NEON_CYAN,
        )
        self.stats_lbl.pack(anchor="w", padx=18, pady=(12, 8))

        style = ttk.Style()
        style.theme_use("default")
        style.configure(
            "Upload.Treeview",
            background="#08121a",
            foreground="#ffffff",
            rowheight=30,
            fieldbackground="#08121a",
            borderwidth=0,
            font=("Segoe UI", 11),
        )
        style.configure(
            "Upload.Treeview.Heading",
            background="#112636",
            foreground=NEON_GOLD,
            font=("Segoe UI", 11, "bold"),
            borderwidth=1,
        )
        style.map("Upload.Treeview", background=[("selected", "#1a3c54")])

        cols = ("Action", "Item_Code", "Item_Name", "Category", "UOM", "Capacity_ML", "Unit_Cost_LKR", "Status")
        self.tree = ttk.Treeview(
            table_card,
            columns=cols,
            show="headings",
            style="Upload.Treeview",
        )

        headers = {
            "Action": ("Action", 95),
            "Item_Code": ("Product Code", 135),
            "Item_Name": ("Description", 330),
            "Category": ("Type", 120),
            "UOM": ("UOM", 65),
            "Capacity_ML": ("ML", 70),
            "Unit_Cost_LKR": ("Cost (LKR)", 100),
            "Status": ("Status", 75),
        }
        for col_id, (title, width) in headers.items():
            self.tree.heading(col_id, text=title)
            align = "center" if col_id in ("Action", "Item_Code", "UOM", "Capacity_ML", "Status") else ("e" if col_id == "Unit_Cost_LKR" else "w")
            self.tree.column(col_id, width=width, anchor=align)

        self.tree.pack(fill="both", expand=True, padx=16, pady=(0, 14))

    def download_template(self):
        save_path = filedialog.asksaveasfilename(
            title="Save Sample Master Product Template",
            defaultextension=".xlsx",
            initialfile="ShangriLa_Master_Product_Template.xlsx",
            filetypes=[("Excel Workbook", "*.xlsx")],
        )
        if not save_path:
            return

        sample_data = pd.DataFrame([
            {
                "Item_Code": "B060800160CP",
                "Item_Name": "WHI (JOHNNIE WALKER) RED LABEL 750ML SCO",
                "Category": "Whisky",
                "UOM": "BTL",
                "Capacity_ML": 750,
                "Unit_Cost_LKR": 14500.00,
                "Status": "Active",
            },
            {
                "Item_Code": "B060800215CP",
                "Item_Name": "VOD (ABSOLUT) BLUE 750ML SWE",
                "Category": "Vodka",
                "UOM": "BTL",
                "Capacity_ML": 750,
                "Unit_Cost_LKR": 11200.00,
                "Status": "Active",
            },
            {
                "Item_Code": "B060800310CP",
                "Item_Name": "BEER LION LAGER CAN 330ML",
                "Category": "Beer",
                "UOM": "CAN",
                "Capacity_ML": 330,
                "Unit_Cost_LKR": 420.00,
                "Status": "Active",
            },
        ])

        try:
            with pd.ExcelWriter(save_path, engine="openpyxl") as writer:
                sample_data.to_excel(writer, sheet_name="Beverage_Master", index=False)
            messagebox.showinfo("Template Saved", f"Sample Excel Template saved to:\n{save_path}")
        except Exception as e:
            messagebox.showerror("Save Error", f"Could not save template:\n{e}")

    def select_and_preview_file(self):
        file_path = filedialog.askopenfilename(
            title="Select Master Product File",
            filetypes=[
                ("Excel & CSV Files", "*.xlsx *.xls *.csv"),
                ("Excel Files", "*.xlsx *.xls"),
                ("CSV Files", "*.csv"),
            ],
        )
        if not file_path:
            return

        try:
            if file_path.lower().endswith(".csv"):
                raw_df = pd.read_csv(file_path, dtype=str)
            else:
                raw_df = pd.read_excel(file_path, dtype=str)

            cleaned = map_uploaded_dataframe(raw_df)
            if cleaned.empty:
                messagebox.showwarning(
                    "No Valid Items Found",
                    "Could not find valid rows with 'Item_Code' and 'Item_Name'.\nDownload the Sample Template to check column headers.",
                )
                return

            self.staged_df = cleaned
            self.file_lbl.configure(
                text=f"Selected: {os.path.basename(file_path)}  ({len(cleaned)} valid items ready)",
                text_color=NEON_GREEN,
            )
            self.import_btn.configure(state="normal")
            self.update_stats_banner()

        except Exception as e:
            messagebox.showerror("File Read Error", f"Failed to read file:\n{e}")

    def update_stats_banner(self):
        if self.staged_df.empty:
            return

        for item in self.tree.get_children():
            self.tree.delete(item)

        existing_df = load_products_df()
        existing_codes = set(existing_df["Item_Code"].values)
        mode = self.mode_var.get()

        new_count = 0
        update_count = 0

        for _, row in self.staged_df.iterrows():
            code = row["Item_Code"]
            if mode == "replace":
                action = "REPLACE"
                new_count += 1
            else:
                if code in existing_codes:
                    action = "UPDATE"
                    update_count += 1
                else:
                    action = "NEW ADD"
                    new_count += 1

            self.tree.insert(
                "",
                "end",
                values=(
                    action,
                    row["Item_Code"],
                    row["Item_Name"],
                    row["Category"],
                    row["UOM"],
                    row["Capacity_ML"],
                    row["Unit_Cost_LKR"],
                    row["Status"],
                ),
            )

        if mode == "replace":
            self.stats_lbl.configure(
                text=f"PREVIEW: {len(self.staged_df)} Total Items  •  FULL REPLACE MODE (Existing {len(existing_codes)} items will be overwritten)",
                text_color=NEON_RED,
            )
        else:
            self.stats_lbl.configure(
                text=f"PREVIEW: {len(self.staged_df)} Total Items  •  {new_count} New Items to Add  •  {update_count} Existing Items to Update",
                text_color=NEON_CYAN,
            )

    def confirm_import(self):
        if self.staged_df.empty:
            return

        mode = self.mode_var.get()
        if mode == "replace":
            if not messagebox.askyesno(
                "Confirm Full Replace",
                "WARNING: Full Replace will erase all existing products in Master_Data.xlsx and replace them with this file.\n\nProceed?",
            ):
                return
            final_df = self.staged_df.copy()
        else:
            existing_df = load_products_df()
            if existing_df.empty:
                final_df = self.staged_df.copy()
            else:
                existing_df = existing_df.set_index("Item_Code")
                staged_indexed = self.staged_df.set_index("Item_Code")
                existing_df.update(staged_indexed)
                new_items = staged_indexed[~staged_indexed.index.isin(existing_df.index)]
                final_df = pd.concat([existing_df, new_items]).reset_index()
                final_df = final_df[PRODUCT_COLUMNS]

        save_products_df(final_df)
        messagebox.showinfo(
            "Import Complete",
            f"Successfully imported {len(self.staged_df)} items!\nTotal Active Master Products: {len(final_df)}",
        )
        self.staged_df = pd.DataFrame(columns=PRODUCT_COLUMNS)
        self.import_btn.configure(state="disabled")
        self.file_lbl.configure(text="Import complete! Select another file or open '02. Product Code Creation' to view.", text_color=NEON_GREEN)
        for item in self.tree.get_children():
            self.tree.delete(item)