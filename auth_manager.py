try:
    import customtkinter as ctk
except ImportError:
    class _DummyCTk:
        CTkFrame = object
        CTk = object
        CTkToplevel = object
    ctk = _DummyCTk()
    from user_manager import load_users_df

# Luxury Neon Dark Palette
BG_DARK = "#060d13"
BG_CARD = "#0c1a24"
NEON_CYAN = "#00f0ff"
NEON_GOLD = "#ffb703"
NEON_RED = "#ef476f"
TEXT_WHITE = "#ffffff"
TEXT_SILVER = "#94a3b8"

# Emergency Master Password for Cost & Risk Controller
CONTROLLER_MASTER_PASSWORD = "Ip@#892334471"


def verify_controller_access(emp_no: str, password: str):
    """
    Allows access to Cost & Risk Controller if:
    1) Master Password is entered (Emp No optional), OR
    2) Active 'Finance' user enters valid Emp_No + Password.
    Returns (True, user_display_name) or (False, error_message).
    """
    if password == CONTROLLER_MASTER_PASSWORD:
        return True, "Prabhath Medagoda (Master Admin)"

    emp_clean = emp_no.strip().upper()
    if not emp_clean or not password:
        return False, "✖ Enter Employee Number & Password (or Master Key)."

    df = load_users_df()
    if df.empty:
        return False, "✖ Invalid Credentials! Access Denied."

    match = df[
        (df["Emp_No"].str.upper() == emp_clean)
        & (df["Password"] == password)
        & (df["Status"] == "Active")
    ]

    if match.empty:
        return False, "✖ Invalid Employee Number or Password!"

    user_row = match.iloc[0]
    if user_row["Category"] != "Finance":
        return False, "⛔ Access Denied! F&B Profiles cannot access Risk Controller."

    return True, f"{user_row['Full_Name']} ({emp_clean})"


def verify_bartender_outlet_access(outlet_name: str, emp_no: str, password: str):
    """
    Validates that the user is an Active 'F&B' user assigned specifically to `outlet_name`.
    Returns (True, user_info_dict) or (False, error_message).
    """
    emp_clean = emp_no.strip().upper()
    if not emp_clean or not password:
        return False, "✖ Please enter both Employee Number and Password."

    df = load_users_df()
    if df.empty:
        return False, "✖ No users configured yet. Contact Cost Controller."

    match = df[
        (df["Emp_No"].str.upper() == emp_clean)
        & (df["Password"] == password)
        & (df["Status"] == "Active")
    ]

    if match.empty:
        return False, "✖ Invalid Employee Number or Password!"

    user_row = match.iloc[0]
    if user_row["Category"] != "F&B":
        return False, "⛔ Finance profiles must use the Cost & Risk Controller portal."

    # Check exact single-outlet assignment (e.g., "01" matches "01. HT BOJUNHALA SERVICE")
    target_outlet_no = outlet_name.split(".")[0].strip()
    assigned_outlet = str(user_row.get("Assigned_Outlet", "")).strip()
    assigned_no = assigned_outlet.split(".")[0].strip()
    if assigned_no != target_outlet_no:
        return False, f"⛔ Access Denied! Your ID is assigned to '{assigned_outlet}'."
    

    

    return True, {
        "emp_no": emp_clean,
        "full_name": user_row["Full_Name"],
        "outlet_name": outlet_name,
    }


class ControllerAuthDialog(ctk.CTkToplevel):
    """Security Modal for Cost & Risk Controller (Master Key OR Finance Emp No + Password)."""

    def __init__(self, parent, on_success_callback):
        super().__init__(parent)
        self.on_success_callback = on_success_callback

        self.title("Security Verification — Cost & Risk Controller")
        self.configure(fg_color=BG_DARK)
        self.resizable(False, False)

        width, height = 470, 380
        parent.update_idletasks()
        px = parent.winfo_x() + (parent.winfo_width() - width) // 2
        py = parent.winfo_y() + (parent.winfo_height() - height) // 2
        self.geometry(f"{width}x{height}+{px}+{py}")

        self.transient(parent)
        self.grab_set()

        card = ctk.CTkFrame(
            self,
            fg_color=BG_CARD,
            border_color=NEON_GOLD,
            border_width=2,
            corner_radius=16,
        )
        card.pack(fill="both", expand=True, padx=16, pady=16)

        ctk.CTkLabel(
            card,
            text="🔐  CONTROLLER ACCESS LOCK",
            font=("Segoe UI", 19, "bold"),
            text_color=NEON_GOLD,
        ).pack(pady=(18, 4))

        ctk.CTkLabel(
            card,
            text="Finance Profile (Emp No + Password) or Master Key",
            font=("Segoe UI", 12),
            text_color=TEXT_SILVER,
        ).pack(pady=(0, 14))

        self.emp_entry = ctk.CTkEntry(
            card,
            placeholder_text="Emp Number (Leave blank if using Master Key)",
            width=350,
            height=40,
            font=("Segoe UI", 13, "bold"),
            fg_color="#071118",
            border_color="#2a485c",
            text_color=TEXT_WHITE,
            corner_radius=10,
        )
        self.emp_entry.pack(pady=(0, 10))

        self.pwd_entry = ctk.CTkEntry(
            card,
            placeholder_text="Password / Master Key...",
            show="•",
            width=350,
            height=40,
            font=("Segoe UI", 14, "bold"),
            fg_color="#071118",
            border_color=NEON_GOLD,
            border_width=1,
            text_color=TEXT_WHITE,
            corner_radius=10,
        )
        self.pwd_entry.pack(pady=(0, 8))
        self.pwd_entry.bind("<Return>", lambda event: self.attempt_login())

        self.show_var = ctk.BooleanVar(value=False)
        ctk.CTkCheckBox(
            card,
            text="Show Password",
            variable=self.show_var,
            command=self.toggle_pwd,
            font=("Segoe UI", 12),
            text_color=TEXT_SILVER,
            fg_color=NEON_GOLD,
            checkmark_color=BG_DARK,
        ).pack(pady=(0, 6))

        self.error_lbl = ctk.CTkLabel(
            card,
            text="",
            font=("Segoe UI", 12, "bold"),
            text_color=NEON_RED,
            wraplength=390,
        )
        self.error_lbl.pack(pady=(0, 8))

        btn_row = ctk.CTkFrame(card, fg_color="transparent")
        btn_row.pack(pady=(2, 12))

        ctk.CTkButton(
            btn_row,
            text="CANCEL",
            command=self.destroy,
            fg_color="#16242f",
            hover_color="#233747",
            text_color=TEXT_SILVER,
            font=("Segoe UI", 13, "bold"),
            width=125,
            height=38,
            corner_radius=10,
        ).pack(side="left", padx=10)

        ctk.CTkButton(
            btn_row,
            text="UNLOCK  →",
            command=self.attempt_login,
            fg_color="#2b210a",
            hover_color="#473610",
            border_color=NEON_GOLD,
            border_width=2,
            text_color=NEON_GOLD,
            font=("Segoe UI", 13, "bold"),
            width=165,
            height=38,
            corner_radius=10,
        ).pack(side="left", padx=10)

        self.after(100, self.pwd_entry.focus_set)

    def toggle_pwd(self):
        self.pwd_entry.configure(show="" if self.show_var.get() else "•")

    def attempt_login(self):
        ok, msg_or_user = verify_controller_access(self.emp_entry.get(), self.pwd_entry.get())
        if ok:
            self.destroy()
            self.on_success_callback()
        else:
            self.error_lbl.configure(text=msg_or_user)
            self.pwd_entry.delete(0, "end")
            self.pwd_entry.focus_set()


class BartenderOutletAuthDialog(ctk.CTkToplevel):
    """Security Modal for Bartender Outlet Access (Emp No + Password locked to 1 Outlet)."""

    def __init__(self, parent, outlet_name: str, on_success_callback):
        super().__init__(parent)
        self.outlet_name = outlet_name
        self.on_success_callback = on_success_callback

        self.title(f"Bartender Login — {outlet_name}")
        self.configure(fg_color=BG_DARK)
        self.resizable(False, False)

        width, height = 470, 385
        parent.update_idletasks()
        px = parent.winfo_x() + (parent.winfo_width() - width) // 2
        py = parent.winfo_y() + (parent.winfo_height() - height) // 2
        self.geometry(f"{width}x{height}+{px}+{py}")

        self.transient(parent)
        self.grab_set()

        card = ctk.CTkFrame(
            self,
            fg_color=BG_CARD,
            border_color=NEON_CYAN,
            border_width=2,
            corner_radius=16,
        )
        card.pack(fill="both", expand=True, padx=16, pady=16)

        ctk.CTkLabel(
            card,
            text="🍸  BARTENDER SHIFT LOGIN",
            font=("Segoe UI", 18, "bold"),
            text_color=NEON_CYAN,
        ).pack(pady=(16, 2))

        ctk.CTkLabel(
            card,
            text=outlet_name,
            font=("Segoe UI", 14, "bold"),
            text_color=TEXT_WHITE,
        ).pack(pady=(0, 14))

        self.emp_entry = ctk.CTkEntry(
            card,
            placeholder_text="Enter Your Employee Number (e.g. SLH1045)",
            width=350,
            height=40,
            font=("Segoe UI", 13, "bold"),
            fg_color="#071118",
            border_color=NEON_CYAN,
            border_width=1,
            text_color=TEXT_WHITE,
            corner_radius=10,
        )
        self.emp_entry.pack(pady=(0, 10))

        self.pwd_entry = ctk.CTkEntry(
            card,
            placeholder_text="Enter Your Password...",
            show="•",
            width=350,
            height=40,
            font=("Segoe UI", 14, "bold"),
            fg_color="#071118",
            border_color="#2a485c",
            text_color=TEXT_WHITE,
            corner_radius=10,
        )
        self.pwd_entry.pack(pady=(0, 8))
        self.pwd_entry.bind("<Return>", lambda event: self.attempt_login())

        self.show_var = ctk.BooleanVar(value=False)
        ctk.CTkCheckBox(
            card,
            text="Show Password",
            variable=self.show_var,
            command=self.toggle_pwd,
            font=("Segoe UI", 12),
            text_color=TEXT_SILVER,
            fg_color=NEON_CYAN,
            checkmark_color=BG_DARK,
        ).pack(pady=(0, 6))

        self.error_lbl = ctk.CTkLabel(
            card,
            text="",
            font=("Segoe UI", 12, "bold"),
            text_color=NEON_RED,
            wraplength=390,
        )
        self.error_lbl.pack(pady=(0, 8))

        btn_row = ctk.CTkFrame(card, fg_color="transparent")
        btn_row.pack(pady=(2, 12))

        ctk.CTkButton(
            btn_row,
            text="CANCEL",
            command=self.destroy,
            fg_color="#16242f",
            hover_color="#233747",
            text_color=TEXT_SILVER,
            font=("Segoe UI", 13, "bold"),
            width=125,
            height=38,
            corner_radius=10,
        ).pack(side="left", padx=10)

        ctk.CTkButton(
            btn_row,
            text="LOGIN TO BAR  →",
            command=self.attempt_login,
            fg_color="#0e2a38",
            hover_color="#164257",
            border_color=NEON_CYAN,
            border_width=2,
            text_color=NEON_CYAN,
            font=("Segoe UI", 13, "bold"),
            width=175,
            height=38,
            corner_radius=10,
        ).pack(side="left", padx=10)

        self.after(100, self.emp_entry.focus_set)

    def toggle_pwd(self):
        self.pwd_entry.configure(show="" if self.show_var.get() else "•")

    def attempt_login(self):
        ok, result = verify_bartender_outlet_access(
            self.outlet_name, self.emp_entry.get(), self.pwd_entry.get()
        )
        if ok:
            self.destroy()
            self.on_success_callback(result)
        else:
            self.error_lbl.configure(text=result)
            self.pwd_entry.delete(0, "end")
            self.pwd_entry.focus_set()


def open_controller_login(parent, on_success_callback):
    ControllerAuthDialog(parent, on_success_callback)


def open_bartender_login(parent, outlet_name: str, on_success_callback):
    BartenderOutletAuthDialog(parent, outlet_name, on_success_callback)
