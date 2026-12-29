import datetime
import customtkinter as ctk
from excel_manager import initialize_excel_files, get_outlets
from auth_manager import open_controller_login, open_bartender_login
from user_manager import UserProfileManagementView
from product_manager import ProductCodeCreationView
from master_upload_manager import MasterProductUploadView
from outlet_portal_manager import OutletDashboardView
from inventory_summary_manager import TotalInventoryMovementView
from transaction_upload_manager import TransactionUploadHubView
from transaction_upload_manager import TransactionUploadHubView
from opening_stock_manager import MonthlyOpeningStockView
from financial_period_manager import FinancialPeriodChangeView
from bartender_performance_manager import BartenderPerformanceView
from excise_fl8_manager import ExciseFL8View
from inventory_value_manager import InventoryValueManagerView
from beverage_turnover_manager import BeverageTurnoverManagerView
from slow_moving_manager import SlowMovingManagerView
# Luxury Neon Dark Palette
# Luxury Neon Dark Palette
BG_DARK = "#060d13"
BG_CARD = "#0c1a24"
BG_CARD_HOVER = "#122b3d"
BG_GOLD_CARD = "#17140d"
BG_GOLD_HOVER = "#2b2312"
NEON_CYAN = "#00f0ff"
NEON_GOLD = "#ffb703"
NEON_GREEN = "#06d6a0"
TEXT_WHITE = "#ffffff"
TEXT_SILVER = "#94a3b8"


class ShangriLaBeverageApp(ctk.CTk):
    def __init__(self):
        super().__init__()

        initialize_excel_files()

        ctk.set_appearance_mode("dark")
        self.title("Shangri-La Hambantota — Daily Beverage Control & Outlet Bar Routine")
        self.configure(fg_color=BG_DARK)
        self.center_window(1240, 760)

        # Main root container
        self.root_container = ctk.CTkFrame(self, fg_color=BG_DARK, corner_radius=0)
        self.root_container.pack(fill="both", expand=True)

        self.show_landing_portal()

    def center_window(self, width: int, height: int):
        screen_w = self.winfo_screenwidth()
        screen_h = self.winfo_screenheight()
        x = int((screen_w - width) / 2)
        y = int((screen_h - height) / 2)
        self.geometry(f"{width}x{height}+{x}+{y}")
        self.minsize(1050, 680)

    def clear_screen(self):
        for widget in self.root_container.winfo_children():
            widget.destroy()

    def build_top_header(self, back_text=None, back_command=None, accent_color=NEON_CYAN):
        header = ctk.CTkFrame(
            self.root_container,
            fg_color=BG_CARD,
            border_color="#1e3a4c",
            border_width=1,
            corner_radius=12,
            height=68,
        )
        header.pack(fill="x", padx=28, pady=(20, 10))
        header.pack_propagate(False)

        # Left side: Back button or Resort tag
        if back_text and back_command:
            back_btn = ctk.CTkButton(
                header,
                text=back_text,
                command=back_command,
                fg_color="#0f2533",
                hover_color="#183b52",
                border_color=accent_color,
                border_width=1,
                text_color=accent_color,
                font=("Segoe UI", 13, "bold"),
                height=38,
                width=210,
                corner_radius=8,
            )
            back_btn.pack(side="left", padx=18)
        else:
            brand_lbl = ctk.CTkLabel(
                header,
                text="✦  SHANGRI-LA HAMBANTOTA",
                font=("Segoe UI", 15, "bold"),
                text_color=TEXT_WHITE,
            )
            brand_lbl.pack(side="left", padx=22)

        # Right side: User Profile Badge
        profile_box = ctk.CTkFrame(
            header,
            fg_color="#09151e",
            border_color=accent_color,
            border_width=1,
            corner_radius=20,
        )
        profile_box.pack(side="right", padx=18, pady=10)

        user_info = ctk.CTkFrame(profile_box, fg_color="transparent")
        user_info.pack(padx=16, pady=4)

        ctk.CTkLabel(
            user_info,
            text="Prabhath Medagoda",
            font=("Segoe UI", 13, "bold"),
            text_color=TEXT_WHITE,
        ).pack(anchor="e")

        ctk.CTkLabel(
            user_info,
            text="F&B Cost Controller",
            font=("Segoe UI", 11, "bold"),
            text_color=accent_color,
        ).pack(anchor="e")

    # =========================================================================
    # STEP 1: LANDING & ROLE PORTAL
    # =========================================================================
    def show_landing_portal(self):
        self.clear_screen()
        self.build_top_header(accent_color=NEON_CYAN)

        # Hero Title Section
        hero_frame = ctk.CTkFrame(self.root_container, fg_color="transparent")
        hero_frame.pack(pady=(28, 20))

        ctk.CTkLabel(
            hero_frame,
            text="SHANGRI-LA HAMBANTOTA",
            font=("Segoe UI", 38, "bold"),
            text_color=TEXT_WHITE,
        ).pack()

        ctk.CTkLabel(
            hero_frame,
            text="DAILY BEVERAGE CONTROL & OUTLET BAR ROUTINE",
            font=("Segoe UI", 16, "bold"),
            text_color=NEON_CYAN,
        ).pack(pady=(6, 0))

        # Two Large Neon Role Cards
        cards_frame = ctk.CTkFrame(self.root_container, fg_color="transparent")
        cards_frame.pack(fill="both", expand=True, padx=70, pady=15)
        cards_frame.grid_columnconfigure(0, weight=1, uniform="role")
        cards_frame.grid_columnconfigure(1, weight=1, uniform="role")
        cards_frame.grid_rowconfigure(0, weight=1)

        # Card 1: Bartender Portal
        card1 = ctk.CTkFrame(
            cards_frame,
            fg_color=BG_CARD,
            border_color=NEON_CYAN,
            border_width=2,
            corner_radius=18,
        )
        card1.grid(row=0, column=0, sticky="nsew", padx=20, pady=10)

        ctk.CTkLabel(card1, text="🍸", font=("Segoe UI", 52)).pack(pady=(35, 10))
        ctk.CTkLabel(
            card1,
            text="BARTENDER PORTAL",
            font=("Segoe UI", 24, "bold"),
            text_color=TEXT_WHITE,
        ).pack()
        ctk.CTkLabel(
            card1,
            text="Daily Routine, Physical Count & Store Issues",
            font=("Segoe UI", 14),
            text_color=TEXT_SILVER,
        ).pack(pady=(8, 28))

        ctk.CTkButton(
            card1,
            text="ENTER SHIFT ROUTINE  →",
            command=self.show_outlet_selection,
            fg_color="#0e2a38",
            hover_color="#164257",
            border_color=NEON_CYAN,
            border_width=2,
            text_color=NEON_CYAN,
            font=("Segoe UI", 15, "bold"),
            height=48,
            width=260,
            corner_radius=12,
        ).pack(pady=(0, 30))

        # Card 2: Cost & Risk Controller (Protected by auth_manager.py)
        card2 = ctk.CTkFrame(
            cards_frame,
            fg_color=BG_CARD,
            border_color=NEON_GOLD,
            border_width=2,
            corner_radius=18,
        )
        card2.grid(row=0, column=1, sticky="nsew", padx=20, pady=10)

        ctk.CTkLabel(card2, text="🛡️", font=("Segoe UI", 52)).pack(pady=(35, 10))
        ctk.CTkLabel(
            card2,
            text="COST & RISK CONTROLLER",
            font=("Segoe UI", 24, "bold"),
            text_color=TEXT_WHITE,
        ).pack()
        ctk.CTkLabel(
            card2,
            text="Variance Analysis, POS Reconcile & Audit Control",
            font=("Segoe UI", 14),
            text_color=TEXT_SILVER,
        ).pack(pady=(8, 28))

        ctk.CTkButton(
            card2,
            text="ENTER CONTROLLER DASHBOARD  →",
            command=lambda: open_controller_login(self, self.show_controller_dashboard),
            fg_color="#2b210a",
            hover_color="#42320e",
            border_color=NEON_GOLD,
            border_width=2,
            text_color=NEON_GOLD,
            font=("Segoe UI", 15, "bold"),
            height=48,
            width=290,
            corner_radius=12,
        ).pack(pady=(0, 30))

        # Bottom Status Bar
        status_bar = ctk.CTkFrame(
            self.root_container,
            fg_color=BG_CARD,
            border_color="#1e3a4c",
            border_width=1,
            corner_radius=10,
            height=44,
        )
        status_bar.pack(fill="x", padx=28, pady=(10, 8))
        status_bar.pack_propagate(False)

        ctk.CTkLabel(
            status_bar,
            text="●  Active Outlets: 8   |   Master_Data.xlsx: Connected   |   Transaction_Data.xlsx: Connected   |   Auth Module: Active",
            font=("Segoe UI", 12, "bold"),
            text_color=NEON_GREEN,
        ).pack(expand=True)

        ctk.CTkLabel(
            self.root_container,
            text="System Admin: Prabhath Medagoda  •  Version 2.1  •  Shangri-La Hambantota Resort & Spa",
            font=("Segoe UI", 11),
            text_color=TEXT_SILVER,
        ).pack(pady=(0, 12))

    # =========================================================================
    # STEP 2: BARTENDER PORTAL — 8 OUTLET SELECTION (2 COLUMNS x 4 ROWS)
    # =========================================================================
    def show_outlet_selection(self):
        self.clear_screen()
        self.build_top_header(
            back_text="←  BACK TO PORTAL",
            back_command=self.show_landing_portal,
            accent_color=NEON_CYAN,
        )

        # Page Title
        title_box = ctk.CTkFrame(self.root_container, fg_color="transparent")
        title_box.pack(pady=(10, 10))

        ctk.CTkLabel(
            title_box,
            text="BARTENDER PORTAL — SELECT OUTLET",
            font=("Segoe UI", 28, "bold"),
            text_color=TEXT_WHITE,
        ).pack()

        today_str = datetime.date.today().strftime("%Y-%m-%d (%A)")
        ctk.CTkLabel(
            title_box,
            text=f"Choose an outlet below to open Daily Bar Routine  •  Shift Date: {today_str}",
            font=("Segoe UI", 14, "bold"),
            text_color=NEON_CYAN,
        ).pack(pady=(4, 0))

        # 2-Column x 4-Row Button Grid fitted cleanly to the window
        grid_container = ctk.CTkFrame(
            self.root_container,
            fg_color="#08121a",
            border_color="#163245",
            border_width=1,
            corner_radius=16,
        )
        grid_container.pack(fill="both", expand=True, padx=55, pady=(10, 26))

        grid_container.grid_columnconfigure(0, weight=1, uniform="outlet_col")
        grid_container.grid_columnconfigure(1, weight=1, uniform="outlet_col")
        for r in range(4):
            grid_container.grid_rowconfigure(r, weight=1, uniform="outlet_row")

        outlets = get_outlets()

        # Left column: index 0..3 (01 to 04), Right column: index 4..7 (05 to 08)
        for idx, outlet_name in enumerate(outlets):
            col = 0 if idx < 4 else 1
            row = idx if idx < 4 else idx - 4

            btn = ctk.CTkButton(
                grid_container,
                text=f"   {outlet_name}      ➔",
                command=lambda name=outlet_name: open_bartender_login(
                    self, name, lambda user_info: self.open_outlet_routine(name, user_info)
                ),
                fg_color=BG_CARD,
                hover_color=BG_CARD_HOVER,
                border_color=NEON_CYAN,
                border_width=2,
                text_color=TEXT_WHITE,
                font=("Segoe UI", 19, "bold"),
                corner_radius=14,
                anchor="w",
            )
            btn.grid(row=row, column=col, sticky="nsew", padx=22, pady=14)

    # =========================================================================
    # STEP 3 TARGET: SELECTED OUTLET ROUTINE VIEW
    # =========================================================================
    def open_outlet_routine(self, outlet_name: str, user_info=None):
        self.clear_screen()
        self.build_top_header(
            back_text="←  CHANGE OUTLET",
            back_command=self.show_outlet_selection,
            accent_color=NEON_CYAN,
        )
        OutletDashboardView(
            self.root_container,
            outlet_name=outlet_name,
            user_info=user_info,
            on_open_module=self.open_outlet_sub_module,
        )

    def open_outlet_sub_module(self, outlet_name: str, user_info: dict, mod_key: str, mod_title: str):
        self.clear_screen()
        self.build_top_header(
            back_text="←  OUTLET MENU",
            back_command=lambda: self.open_outlet_routine(outlet_name, user_info),
            accent_color=NEON_CYAN,
        )
        if mod_key == "01":
            TotalInventoryMovementView(self.root_container, outlet_name=outlet_name, user_info=user_info)
            return
        if mod_key == "02":
            TransactionUploadHubView(self.root_container, outlet_name=outlet_name, user_info=user_info)
            return
        if "excise" in mod_title.lower() or "fl-8" in mod_title.lower():
          ExciseFL8View(self.root_container, outlet_name=outlet_name, user_info=user_info)
          return
        

        card = ctk.CTkFrame(
            self.root_container,
            fg_color=BG_CARD,
            border_color=NEON_CYAN,
            border_width=2,
            corner_radius=16,
        )
        card.pack(fill="both", expand=True, padx=55, pady=25)

        ctk.CTkLabel(
            card,
            text=f"{outlet_name}  •  {mod_title}",
            font=("Segoe UI", 26, "bold"),
            text_color=NEON_CYAN,
        ).pack(pady=(55, 10))

        ctk.CTkLabel(
            card,
            text=f"✓ '{mod_title}' Screen Ready!\nTell me what fields/tables we should build inside this button first.",
            font=("Segoe UI", 16, "bold"),
            text_color=NEON_GREEN,
            justify="center",
        ).pack(pady=20)
        self.clear_screen()
        self.build_top_header(
            back_text="←  CHANGE OUTLET",
            back_command=self.show_outlet_selection,
            accent_color=NEON_CYAN,
        )

        card = ctk.CTkFrame(
            self.root_container,
            fg_color=BG_CARD,
            border_color=NEON_CYAN,
            border_width=2,
            corner_radius=16,
        )
        card.pack(fill="both", expand=True, padx=55, pady=25)

        ctk.CTkLabel(
            card,
            text=outlet_name,
            font=("Segoe UI", 30, "bold"),
            text_color=NEON_CYAN,
        ).pack(pady=(50, 10))

        today_str = datetime.date.today().strftime("%Y-%m-%d")
        ctk.CTkLabel(
            card,
            text=f"Daily Bar Routine & Physical Stock Sheet  •  Date: {today_str}",
            font=("Segoe UI", 15),
            text_color=TEXT_SILVER,
        ).pack(pady=(0, 30))

        ctk.CTkLabel(
            card,
            text="✓ Outlet Connected Successfully!\nReady to build the Daily Bar Routine Table (Opening, Store Issues, POS Sales & Closing Count) here.",
            font=("Segoe UI", 16, "bold"),
            text_color=NEON_GREEN,
            justify="center",
        ).pack(pady=20)

    # =========================================================================
    # COST & RISK CONTROLLER DASHBOARD — 10 MODULE BUTTONS (2 COLUMNS x 5 ROWS)
    # =========================================================================
    def show_controller_dashboard(self):
        self.clear_screen()
        self.build_top_header(
            back_text="←  BACK TO PORTAL",
            back_command=self.show_landing_portal,
            accent_color=NEON_GOLD,
        )

        # Page Title
        title_box = ctk.CTkFrame(self.root_container, fg_color="transparent")
        title_box.pack(pady=(8, 8))

        ctk.CTkLabel(
            title_box,
            text="COST & RISK CONTROLLER — CONTROL PANEL",
            font=("Segoe UI", 28, "bold"),
            text_color=TEXT_WHITE,
        ).pack()

        today_str = datetime.date.today().strftime("%Y-%m-%d (%A)")
        ctk.CTkLabel(
            title_box,
            text=f"Master Setup, Stock Control & Audit Modules  •  Active Date: {today_str}",
            font=("Segoe UI", 14, "bold"),
            text_color=NEON_GOLD,
        ).pack(pady=(4, 0))

        # 2-Column x 5-Row Button Grid fitted cleanly to the window
        grid_container = ctk.CTkFrame(
            self.root_container,
            fg_color="#0d1117",
            border_color="#3b2e13",
            border_width=1,
            corner_radius=16,
        )
        grid_container.pack(fill="both", expand=True, padx=55, pady=(8, 22))

        grid_container.grid_columnconfigure(0, weight=1, uniform="ctrl_col")
        grid_container.grid_columnconfigure(1, weight=1, uniform="ctrl_col")
        for r in range(5):
            grid_container.grid_rowconfigure(r, weight=1, uniform="ctrl_row")

        controller_modules = [
            "01. User Profile Management",
            "02. Product Code Creation",
            "03. Master Product File Upload",
            "04. Monthly Open Stock Update",
            "05. Financial Period Change",
            "06. Bartender Performance Management",
            "07. Inventory Value & Trend Report",
            "08. Beverage Turnover & Residence Report",
            "09. Slow & Non-Moving Stock Report",
            "10. Controller Module 10",
        ]

        # Left column: index 0..4 (01 to 05), Right column: index 5..9 (06 to 10)
        for idx, module_name in enumerate(controller_modules):
            col = 0 if idx < 5 else 1
            row = idx if idx < 5 else idx - 5

            btn = ctk.CTkButton(
                grid_container,
                text=f"   {module_name}      ➔",
                command=lambda name=module_name: self.open_controller_module(name),
                fg_color=BG_CARD,
                hover_color=BG_GOLD_HOVER,
                border_color=NEON_GOLD,
                border_width=2,
                text_color=TEXT_WHITE,
                font=("Segoe UI", 18, "bold"),
                corner_radius=13,
                anchor="w",
            )
            btn.grid(row=row, column=col, sticky="nsew", padx=22, pady=10)

    def open_controller_module(self, module_name: str):
        self.clear_screen()
        self.build_top_header(
            back_text="←  CONTROLLER PANEL",
            back_command=self.show_controller_dashboard,
            accent_color=NEON_GOLD,
        )
        if module_name.startswith("01."):
            UserProfileManagementView(self.root_container)
            return
        if module_name.startswith("02."):
            ProductCodeCreationView(self.root_container)
            return
        if module_name.startswith("03."):
            MasterProductUploadView(self.root_container)
            return
        if module_name.startswith("04."):
            MonthlyOpeningStockView(self.root_container, user_info=getattr(self, "user_info", None))
            return
        if module_name.startswith("05."):
            FinancialPeriodChangeView(self.root_container, user_info=getattr(self, "user_info", None))
            return
        if module_name.startswith("06."):
            BartenderPerformanceView(self.root_container)
            return
        if module_name.startswith("07."):
           InventoryValueManagerView(self.root_container)
           return
        if module_name.startswith("08."):
          BeverageTurnoverManagerView(self.root_container)
          return
        if module_name.startswith("09."):
            SlowMovingManagerView(self.root_container)
            return

        card = ctk.CTkFrame(
            self.root_container,
            fg_color=BG_CARD,
            border_color=NEON_GOLD,
            border_width=2,
            corner_radius=16,
        )
        card.pack(fill="both", expand=True, padx=55, pady=25)

        ctk.CTkLabel(
            card,
            text=module_name,
            font=("Segoe UI", 30, "bold"),
            text_color=NEON_GOLD,
        ).pack(pady=(55, 10))

        ctk.CTkLabel(
            card,
            text="Shangri-La Hambantota • Cost & Risk Controller Workspace",
            font=("Segoe UI", 15),
            text_color=TEXT_SILVER,
        ).pack(pady=(0, 30))

        ctk.CTkLabel(
            card,
            text=f"✓ '{module_name}' Module Ready!\nTell me what fields/actions you want inside this button next.",
            font=("Segoe UI", 16, "bold"),
            text_color=NEON_GREEN,
            justify="center",
        ).pack(pady=20)


if __name__ == "__main__":
    app = ShangriLaBeverageApp()
    app.mainloop()