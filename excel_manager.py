import os
import pandas as pd

# Lock all Excel databases to the exact script folder (j:\DBR\)
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
MASTER_FILE = os.path.join(BASE_DIR, "Master_Data.xlsx")
TRANSACTION_FILE = os.path.join(BASE_DIR, "Transaction_Data.xlsx")

OUTLETS_LIST = [
    {"Outlet_ID": "01", "Outlet_Name": "01. HT BOJUNHALA SERVICE", "Status": "Active"},
    {"Outlet_ID": "02", "Outlet_Name": "02. HT GOLF PUB SERVICE", "Status": "Active"},
    {"Outlet_ID": "03", "Outlet_Name": "03. HT POOL BAR SERVICE", "Status": "Active"},
    {"Outlet_ID": "04", "Outlet_Name": "04. HT SERA SERVICE", "Status": "Active"},
    {"Outlet_ID": "05", "Outlet_Name": "05. HT GIMANHALA SERVICE", "Status": "Active"},
    {"Outlet_ID": "06", "Outlet_Name": "06. HT BANQUET SERVICE", "Status": "Active"},
    {"Outlet_ID": "07", "Outlet_Name": "07. HT IN ROOM DINING SERVICE", "Status": "Active"},
    {"Outlet_ID": "08", "Outlet_Name": "08. HT MINI BAR SERVICE", "Status": "Active"},
]

SAMPLE_BEVERAGES = [
    {"Item_Code": "BEV001", "Item_Name": "Johnnie Walker Black Label 750ml", "Category": "Whisky", "Unit_Cost_LKR": 18500.00},
    {"Item_Code": "BEV002", "Item_Name": "Absolut Vodka 750ml", "Category": "Vodka", "Unit_Cost_LKR": 11200.00},
    {"Item_Code": "BEV003", "Item_Name": "Tanqueray London Dry Gin 750ml", "Category": "Gin", "Unit_Cost_LKR": 13400.00},
    {"Item_Code": "BEV004", "Item_Name": "Bacardi Carta Blanca 750ml", "Category": "Rum", "Unit_Cost_LKR": 10800.00},
    {"Item_Code": "BEV005", "Item_Name": "Lion Lager Beer Can 330ml", "Category": "Beer", "Unit_Cost_LKR": 420.00},
    {"Item_Code": "BEV006", "Item_Name": "Arrack Old Reserve 750ml", "Category": "Local Spirits", "Unit_Cost_LKR": 4600.00},
    {"Item_Code": "BEV007", "Item_Name": "Hennessy VS Cognac 700ml", "Category": "Cognac", "Unit_Cost_LKR": 24500.00},
    {"Item_Code": "BEV008", "Item_Name": "Red Bull Energy Drink 250ml", "Category": "Mixers", "Unit_Cost_LKR": 650.00},
]

USER_COLUMNS = [
    "Emp_No",
    "Full_Name",
    "Category",
    "Assigned_Outlet",
    "Password",
    "Status",
    "Created_Date",
]


def initialize_excel_files():
    """Creates or safely updates Master_Data.xlsx and Transaction_Data.xlsx WITHOUT erasing existing sheets."""
    df_outlets = pd.DataFrame(OUTLETS_LIST)
    preserved_sheets = {}

    if os.path.exists(MASTER_FILE):
        try:
            xl = pd.ExcelFile(MASTER_FILE)
            for sheet in xl.sheet_names:
                if sheet != "Outlets":
                    preserved_sheets[sheet] = pd.read_excel(MASTER_FILE, sheet_name=sheet, dtype=str)
        except Exception:
            pass

    if "Beverage_Master" not in preserved_sheets or preserved_sheets["Beverage_Master"].empty:
        preserved_sheets["Beverage_Master"] = pd.DataFrame(SAMPLE_BEVERAGES)

    if "User_Profiles" not in preserved_sheets:
        preserved_sheets["User_Profiles"] = pd.DataFrame(columns=USER_COLUMNS)

    with pd.ExcelWriter(MASTER_FILE, engine="openpyxl") as writer:
        df_outlets.to_excel(writer, sheet_name="Outlets", index=False)
        for sheet_name, sheet_df in preserved_sheets.items():
            sheet_df.to_excel(writer, sheet_name=sheet_name, index=False)

    if not os.path.exists(TRANSACTION_FILE):
        df_routine = pd.DataFrame(columns=[
            "Date", "Outlet_Name", "Item_Code", "Item_Name",
            "Opening_Stock", "Store_Issue", "Transfer_In", "Transfer_Out",
            "POS_Sales", "Closing_Physical", "Variance_Qty", "Variance_Value_LKR", "Entered_By"
        ])
        df_audit = pd.DataFrame(columns=[
            "Timestamp", "User", "Role", "Action", "Details"
        ])
        with pd.ExcelWriter(TRANSACTION_FILE, engine="openpyxl") as writer:
            df_routine.to_excel(writer, sheet_name="Daily_Bar_Routine", index=False)
            df_audit.to_excel(writer, sheet_name="Audit_Logs", index=False)


def get_outlets():
    """Returns the exact list of 8 Shangri-La Hambantota outlets."""
    if not os.path.exists(MASTER_FILE):
        initialize_excel_files()
    try:
        df = pd.read_excel(MASTER_FILE, sheet_name="Outlets")
        return df["Outlet_Name"].tolist()
    except Exception:
        return [o["Outlet_Name"] for o in OUTLETS_LIST]


if __name__ == "__main__":
    initialize_excel_files()
    print("Excel files initialized successfully at:", MASTER_FILE)