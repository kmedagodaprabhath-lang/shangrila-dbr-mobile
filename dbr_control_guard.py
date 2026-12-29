import pandas as pd
from tkinter import messagebox


def filter_soh_positive_items(df: pd.DataFrame, soh_col: str = "SOH") -> pd.DataFrame:
    """
    Control Point 05:
    Returns ONLY items where SOH (Stock On Hand) > 0 for Bartender display lists.
    """
    if df is None or df.empty:
        return df
    if soh_col not in df.columns:
        return df
    work = df.copy()
    work[soh_col] = pd.to_numeric(work[soh_col], errors="coerce").fillna(0.0)
    return work[work[soh_col] > 0].reset_index(drop=True)


def validate_negative_transaction(item_name: str, current_soh: float, out_qty: float, tx_type: str = "SALE") -> bool:
    """
    Control Point 06:
    Blocks/Voids any outbound transaction (Sale, Transfer Out, Write-Off) when
    current SOH <= 0 OR when out_qty exceeds available SOH.
    Returns True if VALID (allow save), False if BLOCKED (void transaction).
    """
    try:
        soh = float(current_soh)
        qty = float(out_qty)
    except (ValueError, TypeError):
        messagebox.showerror("Invalid Quantity", f"Please enter a valid number for {item_name}.")
        return False

    if qty <= 0:
        return True  # No outbound movement to block

    if soh <= 0:
        messagebox.showerror(
            "⛔ TRANSACTION VOIDED — ZERO STOCK",
            f"Cannot record {tx_type} for:\n{item_name}\n\n"
            f"Current SOH: {soh:.2f}\n"
            f"Requested Qty: {qty:.2f}\n\n"
            "Stock is 0! Please check Store Issues or Physical Count first."
        )
        return False

    if qty > soh:
        messagebox.showerror(
            "⛔ TRANSACTION VOIDED — NEGATIVE STOCK",
            f"Insufficient stock to record {tx_type} for:\n{item_name}\n\n"
            f"Available SOH: {soh:.2f}\n"
            f"Requested Qty: {qty:.2f}\n"
            f"Shortage: {qty - soh:.2f}\n\n"
            "Negative transactions are strictly blocked!"
        )
        return False

    return True


def validate_outlier_alert(item_name: str, qty: float, current_soh: float = 0.0,
                           tx_type: str = "ENTRY", max_normal_qty: float = 10.0) -> bool:
    """
    Control Point 02:
    Smart Validation & Outlier Alert.
    Warns bartender if entered quantity looks abnormally high (typo check: e.g. 10 instead of 1).
    Returns True if user confirms (or normal), False if user wants to fix it.
    """
    try:
        q = float(qty)
        soh = float(current_soh)
    except (ValueError, TypeError):
        messagebox.showerror("Invalid Number", f"Invalid quantity entered for {item_name}.")
        return False

    if q < 0:
        messagebox.showerror("Negative Value Blocked", f"Negative quantity ({q}) is not allowed for {item_name}.")
        return False

    is_outlier = False
    reason = ""

    if q >= max_normal_qty:
        is_outlier = True
        reason = f"Quantity ({q:.2f}) is unusually high (>= {max_normal_qty:.0f})."
    elif soh > 0 and q > (soh * 2.0) and q >= 5:
        is_outlier = True
        reason = f"Quantity ({q:.2f}) is more than 2× current SOH ({soh:.2f})."

    if is_outlier:
        return messagebox.askyesno(
            "⚠ ABNORMAL QUANTITY ALERT (TYPO CHECK)",
            f"Item: {item_name}\n"
            f"Type: {tx_type}\n"
            f"Entered Qty: {q:.2f}\n\n"
            f"Reason: {reason}\n\n"
            "Are you 100% sure this quantity is correct?\n"
            "• Click YES to save\n"
            "• Click NO to re-check and fix"
        )
    return True


def validate_mandatory_closing(item_name: str, raw_value: str, expected_positive: bool = True) -> tuple:
    """
    Control Point 03:
    Mandatory Physical Closing validation.
    Prevents leaving Physical_Closing blank or skipping with 0 without explicit confirmation.
    Returns (is_valid: bool, cleaned_value: float).
    """
    val_str = str(raw_value).strip()
    if val_str == "":
        messagebox.showwarning(
            "⛔ MANDATORY FIELD",
            f"Physical Closing cannot be left BLANK for:\n{item_name}\n\n"
            "Please count and enter the actual bottle/shot closing quantity."
        )
        return False, 0.0

    try:
        num = float(val_str)
    except ValueError:
        messagebox.showerror("Invalid Input", f"Enter a valid number for Physical Closing ({item_name}).")
        return False, 0.0

    if num < 0:
        messagebox.showerror("Negative Closing Blocked", f"Physical Closing cannot be negative for {item_name}.")
        return False, 0.0

    if num == 0 and expected_positive:
        confirm_zero = messagebox.askyesno(
            "⚠ CONFIRM ZERO PHYSICAL CLOSING",
            f"Item: {item_name}\n"
            f"Physical Closing entered: 0.00\n\n"
            "Did this item completely run out (empty)?\n"
            "• Click YES only if actual physical count is ZERO.\n"
            "• Click NO to enter the real closing count."
        )
        if not confirm_zero:
            return False, 0.0

    return True, num