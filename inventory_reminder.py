import os
import datetime
import customtkinter as ctk
from PIL import Image

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
REMINDER_IMAGE_PATH = os.path.join(BASE_DIR, "Monthly Beverage Inventory Reminder.png")

# Luxury Neon Dark Palette
BG_DARK = "#060d13"
BG_CARD = "#0c1a24"
NEON_CYAN = "#00f0ff"
NEON_GOLD = "#ffb703"
NEON_RED = "#ef476f"
NEON_GREEN = "#06d6a0"
TEXT_WHITE = "#ffffff"
TEXT_SILVER = "#cbd5e1"


def should_show_inventory_reminder() -> bool:
    """Returns True only between the 19th and 22nd of each month."""
    today = datetime.date.today()
    return 19 <= today.day <= 22


def show_inventory_reminder_popup(parent, outlet_name: str, user_info: dict = None, force_preview: bool = False):
    """
    Displays the Monthly Beverage Inventory Reminder image popup
    if today is between the 19th and 22nd of each month.
    Set force_preview=True only when testing on other dates.
    """
    if not force_preview and not should_show_inventory_reminder():
        return

    today = datetime.date.today()
    days_left = max(0, 22 - today.day)
    urgency_text = (
        "⏰ FINAL DAY TODAY (22nd)!"
        if today.day == 22
        else f"⏳ {days_left} Day(s) Remaining (Deadline: 22nd)"
    )

    popup_w, popup_h = 840, 620

    popup = ctk.CTkToplevel(parent)
    popup.title("Monthly Physical Inventory Reminder")
    popup.geometry(f"{popup_w}x{popup_h}")
    popup.configure(fg_color=BG_DARK)
    popup.resizable(False, False)
    popup.attributes("-topmost", True)
    popup.grab_set()

    # Center popup on screen
    popup.update_idletasks()
    x = (popup.winfo_screenwidth() // 2) - (popup_w // 2)
    y = (popup.winfo_screenheight() // 2) - (popup_h // 2)
    popup.geometry(f"{popup_w}x{popup_h}+{x}+{y}")

    # Outer Neon Card
    card = ctk.CTkFrame(
        popup,
        fg_color=BG_CARD,
        border_color=NEON_GOLD,
        border_width=2,
        corner_radius=16,
    )
    card.pack(fill="both", expand=True, padx=14, pady=14)

    # Dynamic Top Info Strip (Shows actual logged-in Outlet & Date)
    info_bar = ctk.CTkFrame(card, fg_color="#071118", border_color=NEON_CYAN, border_width=1, corner_radius=8)
    info_bar.pack(fill="x", padx=16, pady=(14, 10))

    ctk.CTkLabel(
        info_bar,
        text=f"Outlet:  {outlet_name}    |    Date:  {today.strftime('%Y-%m-%d')}    |    {urgency_text}",
        font=("Segoe UI", 13, "bold"),
        text_color=NEON_RED if today.day == 22 else NEON_CYAN,
    ).pack(pady=7)

    # Display Reminder Image
    if os.path.exists(REMINDER_IMAGE_PATH):
        pil_img = Image.open(REMINDER_IMAGE_PATH)
        orig_w, orig_h = pil_img.size
        max_w, max_h = 780, 465
        ratio = min(max_w / orig_w, max_h / orig_h)
        disp_w, disp_h = int(orig_w * ratio), int(orig_h * ratio)

        ctk_img = ctk.CTkImage(light_image=pil_img, dark_image=pil_img, size=(disp_w, disp_h))
        img_label = ctk.CTkLabel(card, image=ctk_img, text="")
        img_label.image = ctk_img  # Keep reference so image does not disappear
        img_label.pack(padx=16, pady=(2, 12), expand=True)
    else:
        # Fallback message if image file is missing from DBR folder
        fallback = ctk.CTkFrame(card, fg_color="#071118", border_color=NEON_RED, border_width=1, corner_radius=10)
        fallback.pack(fill="both", expand=True, padx=22, pady=(4, 14))
        ctk.CTkLabel(
            fallback,
            text=(
                f"Dear {outlet_name} Team,\n\n"
                "Please conduct your Monthly Physical Beverage Inventory Count\n"
                "and review all stock variances before the 22nd.\n\n"
                "✔ Count all sealed & open bottles accurately\n"
                "✔ Compare Physical vs. System Closing Stock\n"
                "✔ Verify pending Store Issues, Transfers & Write-Offs\n\n"
                f"(Note: Place 'Monthly Beverage Inventory Reminder.png' inside:\n{BASE_DIR})"
            ),
            font=("Segoe UI", 13),
            text_color=TEXT_SILVER,
            justify="center",
        ).pack(expand=True, padx=16, pady=16)

    # Acknowledge Button
    ctk.CTkButton(
        card,
        text="✅  UNDERSTOOD — I WILL CHECK & BALANCE",
        command=popup.destroy,
        fg_color="#133829",
        hover_color="#1e5941",
        border_color=NEON_GREEN,
        border_width=2,
        text_color=NEON_GREEN,
        font=("Segoe UI", 14, "bold"),
        height=44,
        width=380,
        corner_radius=10,
    ).pack(pady=(0, 14))