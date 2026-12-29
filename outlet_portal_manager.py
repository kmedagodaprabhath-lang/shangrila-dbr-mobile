import datetime
import customtkinter as ctk

# Luxury Neon Dark Palette
BG_DARK = "#060d13"
BG_CARD = "#0c1a24"
BG_CARD_HOVER = "#122b3d"
NEON_CYAN = "#00f0ff"
NEON_GOLD = "#ffb703"
NEON_GREEN = "#06d6a0"
TEXT_WHITE = "#ffffff"
TEXT_SILVER = "#94a3b8"


class OutletDashboardView(ctk.CTkFrame):
    """Bartender Outlet Main Hub (3 Action Modules after Outlet Login)."""

    def __init__(self, parent, outlet_name: str, user_info: dict = None, on_open_module=None):
        super().__init__(parent, fg_color=BG_DARK, corner_radius=0)
        self.pack(fill="both", expand=True, padx=40, pady=(8, 24))

        self.outlet_name = outlet_name
        self.user_info = user_info or {}
        self.on_open_module = on_open_module

        self.build_ui()

    def build_ui(self):
        # Outlet Title & Logged-in Bartender Info Banner
        title_box = ctk.CTkFrame(self, fg_color="transparent")
        title_box.pack(pady=(6, 16))

        ctk.CTkLabel(
            title_box,
            text=self.outlet_name,
            font=("Segoe UI", 30, "bold"),
            text_color=NEON_CYAN,
        ).pack()

        emp_no = self.user_info.get("emp_no", "N/A")
        full_name = self.user_info.get("full_name", "Outlet Bartender")
        today_str = datetime.date.today().strftime("%Y-%m-%d (%A)")

        ctk.CTkLabel(
            title_box,
            text=f"👤 On-Duty Bartender: {full_name} ({emp_no})   •   📅 Shift Date: {today_str}",
            font=("Segoe UI", 14, "bold"),
            text_color=TEXT_SILVER,
        ).pack(pady=(6, 0))

        # 3-Column Neon Card Container
        cards_grid = ctk.CTkFrame(
            self,
            fg_color="#08121a",
            border_color="#163245",
            border_width=1,
            corner_radius=18,
        )
        cards_grid.pack(fill="both", expand=True, padx=15, pady=(6, 12))

        for c in range(3):
            cards_grid.grid_columnconfigure(c, weight=1, uniform="outlet_mod")
        cards_grid.grid_rowconfigure(0, weight=1)

        modules = [
            {
                "key": "01",
                "icon": "📊",
                "title": "01. Total Inventory\nMovement Summary",
                "desc": "View Opening Stock, Store Issues, POS Sales & Closing Balance",
                "btn_text": "OPEN SUMMARY  →",
                "accent": NEON_CYAN,
                "btn_bg": "#0e2a38",
                "btn_hover": "#164257",
            },
            {
                "key": "02",
                "icon": "📤",
                "title": "02. Transaction\nUpload Panel",
                "desc": "Enter Daily Store Issues, Transfers, Wastage & Physical Count",
                "btn_text": "OPEN UPLOAD PANEL  →",
                "accent": NEON_GREEN,
                "btn_bg": "#103326",
                "btn_hover": "#184f3b",
            },
            {
                "key": "03",
                "icon": "📒",
                "title": "03. Excise Book\nUpdate",
                "desc": "Update Sri Lanka Excise Liquor Register & Daily Bottle Log",
                "btn_text": "OPEN EXCISE BOOK  →",
                "accent": NEON_GOLD,
                "btn_bg": "#2b210a",
                "btn_hover": "#42320e",
            },
        ]

        for idx, mod in enumerate(modules):
            card = ctk.CTkFrame(
                cards_grid,
                fg_color=BG_CARD,
                border_color=mod["accent"],
                border_width=2,
                corner_radius=16,
            )
            card.grid(row=0, column=idx, sticky="nsew", padx=18, pady=24)

            ctk.CTkLabel(
                card,
                text=mod["icon"],
                font=("Segoe UI", 54),
            ).pack(pady=(36, 12))

            ctk.CTkLabel(
                card,
                text=mod["title"],
                font=("Segoe UI", 21, "bold"),
                text_color=TEXT_WHITE,
                justify="center",
            ).pack(pady=(4, 10))

            ctk.CTkLabel(
                card,
                text=mod["desc"],
                font=("Segoe UI", 13),
                text_color=TEXT_SILVER,
                wraplength=260,
                justify="center",
            ).pack(pady=(0, 26), padx=14)

            ctk.CTkButton(
                card,
                text=mod["btn_text"],
                command=lambda m=mod: self.handle_click(m),
                fg_color=mod["btn_bg"],
                hover_color=mod["btn_hover"],
                border_color=mod["accent"],
                border_width=2,
                text_color=mod["accent"],
                font=("Segoe UI", 14, "bold"),
                height=46,
                width=230,
                corner_radius=12,
            ).pack(side="bottom", pady=(0, 32))

    def handle_click(self, mod_dict):
        if self.on_open_module:
            self.on_open_module(self.outlet_name, self.user_info, mod_dict["key"], mod_dict["title"].replace("\n", " "))