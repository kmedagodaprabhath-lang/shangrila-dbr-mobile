import os
import datetime
import pandas as pd
try:
    import customtkinter as ctk
except ImportError:
    class _DummyCTk:
        CTkFrame = object
        CTk = object
        CTkToplevel = object
    ctk = _DummyCTk()
try:
    from tkinter import ttk, messagebox
except ImportError:
    ttk = None
    messagebox = None

# Always lock Master_Data.xlsx to the exact folder where this script lives (e.g., j:\DBR\)
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
MASTER_FILE = os.path.join(BASE_DIR, "Master_Data.xlsx")
USER_SHEET = "User_Profiles"

# Luxury Neon Dark Palette
BG_DARK = "#060d13"
BG_CARD = "#0c1a24"
NEON_CYAN = "#00f0ff"
NEON_GOLD = "#ffb703"
NEON_GREEN = "#06d6a0"
NEON_RED = "#ef476f"
TEXT_WHITE = "#ffffff"
TEXT_SILVER = "#94a3b8"

USER_COLUMNS = [
    "Emp_No",
    "Full_Name",
    "Category",
    "Assigned_Outlet",
    "Password",
    "Status",
    "Created_Date",
]

OUTLET_OPTIONS = [
    "ALL OUTLETS (Finance)",
    "01. HT BOJUNHALA SERVICE",
    "02. HT GOLF PUB SERVICE",
    "03. HT POOL BAR SERVICE",
    "04. HT SERA SERVICE",
    "05. HT GIMANHALA SERVICE",
    "06. HT BANQUET SERVICE",
    "07. HT IN ROOM DINING SERVICE",
    "08. HT MINI BAR SERVICE",
]


def ensure_user_sheet():
    if not os.path.exists(MASTER_FILE):
        df = pd.DataFrame(columns=USER_COLUMNS)
        with pd.ExcelWriter(MASTER_FILE, engine="openpyxl") as writer:
            df.to_excel(writer, sheet_name=USER_SHEET, index=False)
        return

    try:
        xl = pd.ExcelFile(MASTER_FILE)
        if USER_SHEET not in xl.sheet_names:
            df = pd.DataFrame(columns=USER_COLUMNS)
            with pd.ExcelWriter(MASTER_FILE, engine="openpyxl", mode="a") as writer:
                df.to_excel(writer, sheet_name=USER_SHEET, index=False)
    except Exception:
        pass


def load_users_df() -> pd.DataFrame:
    ensure_user_sheet()
    try:
        df = pd.read_excel(MASTER_FILE, sheet_name=USER_SHEET, dtype=str).fillna("")
        for col in USER_COLUMNS:
            if col not in df.columns:
                df[col] = ""
        return df[USER_COLUMNS]
    except Exception:
        return pd.DataFrame(columns=USER_COLUMNS)


def save_users_df(df: pd.DataFrame):
    ensure_user_sheet()
    other_sheets = {}
    if os.path.exists(MASTER_FILE):
        try:
            xl = pd.ExcelFile(MASTER_FILE)
            for s in xl.sheet_names:
                if s != USER_SHEET:
                    other_sheets[s] = pd.read_excel(MASTER_FILE, sheet_name=s)
        except Exception:
            pass

    with pd.ExcelWriter(MASTER_FILE, engine="openpyxl") as writer:
        for s_name, s_df in other_sheets.items():
            s_df.to_excel(writer, sheet_name=s_name, index=False)
        df.to_excel(writer, sheet_name=USER_SHEET, index=False)



class UserManagementView(ctk.CTkFrame):
    """Module 01: Permanent User Profile Management (Finance & F&B Outlet Access)."""

    def __init__(self, parent):
        super().__init__(parent, fg_color=BG_DARK, corner_radius=0)
        self.pack(fill="both", expand=True, padx=35, pady=(5, 20))
        self.build_ui()
        self.refresh_table()

    def build_ui(self):
        header_row = ctk.CTkFrame(self, fg_color="transparent")
        header_row.pack(fill="x", pady=(0, 10))

        ctk.CTkLabel(
            header_row,
            text="01. USER PROFILE MANAGEMENT (PERMANENT ACCESS CONTROL)",
            font=("Segoe UI", 22, "bold"),
            text_color=NEON_GOLD,
        ).pack(side="left")

        ctk.CTkLabel(
            header_row,
            text=f"💾 Database: {MASTER_FILE}",
            font=("Segoe UI", 11, "bold"),
            text_color=NEON_CYAN,
        ).pack(side="right")

        # Form Card
        form_card = ctk.CTkFrame(
            self,
            fg_color=BG_CARD,
            border_color=NEON_GOLD,
            border_width=2,
            corner_radius=14,
        )
        form_card.pack(fill="x", pady=(0, 12))

        grid = ctk.CTkFrame(form_card, fg_color="transparent")
        grid.pack(fill="x", padx=20, pady=14)

        for c in range(4):
            grid.grid_columnconfigure(c, weight=1)

        # Row 0: Emp No, Full Name, Category, Assigned Outlet
        ctk.CTkLabel(grid, text="Employee No (ID):", font=("Segoe UI", 12, "bold"), text_color=TEXT_SILVER).grid(row=0, column=0, sticky="w", padx=6)
        self.emp_entry = ctk.CTkEntry(grid, placeholder_text="e.g. SLH1045", fg_color="#071118", border_color=NEON_CYAN, text_color=TEXT_WHITE, height=34)
        self.emp_entry.grid(row=1, column=0, sticky="ew", padx=6, pady=(2, 10))

        ctk.CTkLabel(grid, text="Full Name:", font=("Segoe UI", 12, "bold"), text_color=TEXT_SILVER).grid(row=0, column=1, sticky="w", padx=6)
        self.name_entry = ctk.CTkEntry(grid, placeholder_text="e.g. Kasun Perera", fg_color="#071118", border_color=NEON_CYAN, text_color=TEXT_WHITE, height=34)
        self.name_entry.grid(row=1, column=1, sticky="ew", padx=6, pady=(2, 10))

        ctk.CTkLabel(grid, text="Department / Category:", font=("Segoe UI", 12, "bold"), text_color=TEXT_SILVER).grid(row=0, column=2, sticky="w", padx=6)
        self.cat_combo = ctk.CTkComboBox(
            grid,
            values=["F&B", "Finance"],
            command=self.on_category_change,
            fg_color="#071118",
            border_color=NEON_CYAN,
            button_color=NEON_CYAN,
            text_color=TEXT_WHITE,
            height=34,
        )
        self.cat_combo.set("F&B")
        self.cat_combo.grid(row=1, column=2, sticky="ew", padx=6, pady=(2, 10))

        ctk.CTkLabel(grid, text="Assigned Outlet:", font=("Segoe UI", 12, "bold"), text_color=TEXT_SILVER).grid(row=0, column=3, sticky="w", padx=6)
        self.outlet_combo = ctk.CTkComboBox(
            grid,
            values=OUTLET_OPTIONS[1:],
            fg_color="#071118",
            border_color=NEON_CYAN,
            button_color=NEON_CYAN,
            text_color=TEXT_WHITE,
            height=34,
        )
        self.outlet_combo.set(OUTLET_OPTIONS[1])
        self.outlet_combo.grid(row=1, column=3, sticky="ew", padx=6, pady=(2, 10))

        # Row 2: Password, Status, Action Buttons
        ctk.CTkLabel(grid, text="Login Password:", font=("Segoe UI", 12, "bold"), text_color=TEXT_SILVER).grid(row=2, column=0, sticky="w", padx=6)
        self.pass_entry = ctk.CTkEntry(grid, placeholder_text="Set Password", fg_color="#071118", border_color=NEON_CYAN, text_color=TEXT_WHITE, height=34)
        self.pass_entry.grid(row=3, column=0, sticky="ew", padx=6, pady=(2, 4))

        ctk.CTkLabel(grid, text="Account Status:", font=("Segoe UI", 12, "bold"), text_color=TEXT_SILVER).grid(row=2, column=1, sticky="w", padx=6)
        self.status_combo = ctk.CTkComboBox(
            grid,
            values=["Active", "Inactive"],
            fg_color="#071118",
            border_color=NEON_CYAN,
            button_color=NEON_CYAN,
            text_color=TEXT_WHITE,
            height=34,
        )
        self.status_combo.set("Active")
        self.status_combo.grid(row=3, column=1, sticky="ew", padx=6, pady=(2, 4))

        btn_box = ctk.CTkFrame(grid, fg_color="transparent")
        btn_box.grid(row=3, column=2, columnspan=2, sticky="ew", padx=6, pady=(2, 4))

        ctk.CTkButton(
            btn_box,
            text="💾 SAVE / UPDATE USER",
            command=self.save_user,
            fg_color="#133829",
            hover_color="#1c543d",
            border_color=NEON_GREEN,
            border_width=2,
            text_color=NEON_GREEN,
            font=("Segoe UI", 12, "bold"),
            height=36,
        ).pack(side="left", fill="x", expand=True, padx=(0, 6))

        ctk.CTkButton(
            btn_box,
            text="🧹 CLEAR",
            command=self.clear_form,
            fg_color="#0e2a38",
            hover_color="#164257",
            border_color=NEON_CYAN,
            border_width=1,
            text_color=NEON_CYAN,
            font=("Segoe UI", 12, "bold"),
            width=95,
            height=36,
        ).pack(side="left", padx=(0, 6))

        ctk.CTkButton(
            btn_box,
            text="🗑 DELETE",
            command=self.delete_user,
            fg_color="#2e1118",
            hover_color="#4a1925",
            border_color=NEON_RED,
            border_width=1,
            text_color=NEON_RED,
            font=("Segoe UI", 12, "bold"),
            width=95,
            height=36,
        ).pack(side="left")

        # Users Table
        table_card = ctk.CTkFrame(
            self,
            fg_color=BG_CARD,
            border_color="#1e3a4c",
            border_width=2,
            corner_radius=14,
        )
        table_card.pack(fill="both", expand=True)

        style = ttk.Style()
        style.theme_use("default")
        style.configure(
            "User.Treeview",
            background="#08121a",
            foreground="#ffffff",
            rowheight=30,
            fieldbackground="#08121a",
            borderwidth=0,
            font=("Segoe UI", 11),
        )
        style.configure(
            "User.Treeview.Heading",
            background="#112636",
            foreground=NEON_GOLD,
            font=("Segoe UI", 11, "bold"),
            borderwidth=1,
        )
        style.map("User.Treeview", background=[("selected", "#0e5a7a")])

        self.tree = ttk.Treeview(table_card, columns=USER_COLUMNS, show="headings", style="User.Treeview")
        widths = {
            "Emp_No": 110,
            "Full_Name": 200,
            "Category": 100,
            "Assigned_Outlet": 240,
            "Password": 120,
            "Status": 90,
            "Created_Date": 110,
        }
        for col in USER_COLUMNS:
            self.tree.heading(col, text=col.replace("_", " "))
            self.tree.column(col, width=widths.get(col, 110), anchor="center" if col not in ("Full_Name", "Assigned_Outlet") else "w")

        self.tree.pack(fill="both", expand=True, padx=14, pady=14)
        self.tree.bind("<<TreeviewSelect>>", self.on_row_select)

    def on_category_change(self, choice):
        if choice == "Finance":
            self.outlet_combo.configure(values=[OUTLET_OPTIONS[0]])
            self.outlet_combo.set(OUTLET_OPTIONS[0])
        else:
            self.outlet_combo.configure(values=OUTLET_OPTIONS[1:])
            self.outlet_combo.set(OUTLET_OPTIONS[1])

    def refresh_table(self):
        for item in self.tree.get_children():
            self.tree.delete(item)
        df = load_users_df()
        for _, row in df.iterrows():
            self.tree.insert("", "end", values=[row[c] for c in USER_COLUMNS])

    def on_row_select(self, event):
        sel = self.tree.selection()
        if not sel:
            return
        vals = self.tree.item(sel[0], "values")
        self.emp_entry.delete(0, "end")
        self.emp_entry.insert(0, vals[0])

        self.name_entry.delete(0, "end")
        self.name_entry.insert(0, vals[1])

        self.cat_combo.set(vals[2])
        self.on_category_change(vals[2])
        self.outlet_combo.set(vals[3])

        self.pass_entry.delete(0, "end")
        self.pass_entry.insert(0, vals[4])

        self.status_combo.set(vals[5])

    def clear_form(self):
        self.emp_entry.delete(0, "end")
        self.name_entry.delete(0, "end")
        self.pass_entry.delete(0, "end")
        self.cat_combo.set("F&B")
        self.on_category_change("F&B")
        self.status_combo.set("Active")

    def save_user(self):
        emp_no = self.emp_entry.get().strip().upper()
        full_name = self.name_entry.get().strip()
        category = self.cat_combo.get().strip()
        outlet = self.outlet_combo.get().strip()
        password = self.pass_entry.get().strip()
        status = self.status_combo.get().strip()

        if not emp_no or not full_name or not password:
            messagebox.showwarning("Missing Fields", "Please enter Employee No, Full Name, and Password.")
            return

        df = load_users_df()
        today_str = datetime.date.today().strftime("%Y-%m-%d")

        if emp_no in df["Emp_No"].str.upper().values:
            idx = df.index[df["Emp_No"].str.upper() == emp_no][0]
            df.loc[idx, "Full_Name"] = full_name
            df.loc[idx, "Category"] = category
            df.loc[idx, "Assigned_Outlet"] = outlet
            df.loc[idx, "Password"] = password
            df.loc[idx, "Status"] = status
        else:
            new_row = pd.DataFrame([{
                "Emp_No": emp_no,
                "Full_Name": full_name,
                "Category": category,
                "Assigned_Outlet": outlet,
                "Password": password,
                "Status": status,
                "Created_Date": today_str,
            }])
            df = pd.concat([df, new_row], ignore_index=True)

        save_users_df(df)
        self.refresh_table()
        self.clear_form()
        messagebox.showinfo("User Saved Permanently", f"User '{full_name}' ({emp_no}) saved to:\n{MASTER_FILE}")

    def delete_user(self):
        emp_no = self.emp_entry.get().strip().upper()
        if not emp_no:
            messagebox.showwarning("Select User", "Select a user from the table or enter Employee No to delete.")
            return
        df = load_users_df()
        if emp_no not in df["Emp_No"].str.upper().values:
            messagebox.showwarning("Not Found", f"Employee No '{emp_no}' not found.")
            return
        if not messagebox.askyesno("Confirm Delete", f"Permanently delete user '{emp_no}'?"):
            return
        df = df[df["Emp_No"].str.upper() != emp_no].reset_index(drop=True)
        save_users_df(df)
        self.refresh_table()
        self.clear_form()
        messagebox.showinfo("Deleted", f"User '{emp_no}' removed.")
        UserProfileManagementView = UserManagementView


UserProfileManagementView = UserManagementView
