import pandas as pd
import re
from openpyxl import load_workbook
from openpyxl.styles import PatternFill

#File path
chase_activity_path = r"C:\Users\ezkop\Desktop\chase_categories\Chase.csv"
output_path = r"C:\Users\ezkop\Desktop\chase_categories\Chase_Categorized.xlsx"

#Load file
chase_activity = pd.read_csv(chase_activity_path, encoding="utf-8-sig")

#Use the actual description and amount columns
desc_col = "Posting Date"
amount_col = "Description"

#Clean Amount column
chase_activity[amount_col] = (chase_activity[amount_col].astype(str).str.replace(r"[\$,]", "", regex=True).str.strip())
chase_activity[amount_col] = pd.to_numeric(chase_activity[amount_col], errors="coerce")

#Uppercase description text
chase_activity[desc_col] = chase_activity[desc_col].astype(str).str.upper()

#Create Deposit/Withdrawals column
chase_activity["Deposit/Withdrawals"] = chase_activity[amount_col].apply(
    lambda x: "deposit" if x > 0 else ("withdrawals" if x < 0 else None)
)

#Categories' keywords
deposit_keywords = {
    "XXX FUNDING": ['XXX', 'XXX'],
    "XXX FUNDING": ['XXX'],
    "XXX Deposit": ['ZELLE PAYMENT FROM', 'ATM CASH DEPOSIT', 'ATM CHECK DEPOSIT'],
    "XXX": ['XXX'],
    "XXX": ['XXX'],
    "Wire Deposit": ['REMOTE ONLINE DEPOSIT', 'ORIG CO NAME', 'BOOK TRANSFER CREDIT']
}

withdrawal_keywords = {
    "XXX": ['XXX ', 'ZELLE PAYMENT TO XXX'],
    "Flooring": ['XXX FLOORIN', 'ORIG CO NAME:XXX', 'XXX LOAN', 'XXX', 'XXX FUNDING XXX', 'XXX'],
    "XXX": ['ORIG CO NAME:XXX', 'ORIG CO NAME:XXX',
                'ORIG CO NAME:XXX', 'ORIG CO NAME:XXX'],
    "Office Expenses": ['ZELLE PAYMENT TO XXX', 'XXX', 'XXX', 'XXX', 'XXX',
                        'XXX', 'ORIG CO NAME:XXX', 'ORIG CO NAME:XXX',
                        'XXX', 'ORIG CO NAME:XXX', 'XXX', 'XXX', 'XXX'],
    "XXX": ['XXX', 'XXX', 'XXX', 'XXX',
                      'XXX', 'XXX'],
    "XXX": ['ZELLE PAYMENT TO XXX', 'XXX',
               'XXX', 'ZELLE PAYMENT TO XXX', 'ZELLE PAYMENT TO XXX'],
    "Credit Card": ['ORIG CO NAME:CHASE CREDIT CRD', 'PAYMENT TO CHASE CARD ENDING IN'],
    "XXX": ['ZELLE PAYMENT TO XXX', 'XXX', 'XXX'],
    "XXX": ['XXX', 'XXX', 'XXX', 'XXX',
                  'XXX', 'ZELLE PAYMENT TO XXX'],
    "XXX": ['XXX', 'ZELLE PAYMENT TO XXX']
}

#Matching
def normalize_text(text):
    return re.sub(r"[^\w\s]", "", text).strip()

def assign_category(description, keyword_dict):
    clean_desc = normalize_text(description)
    for category, keywords in keyword_dict.items():
        for keyword in keywords:
            if normalize_text(keyword) in clean_desc:
                return category
    return None

chase_activity["Category"] = None
chase_activity.loc[chase_activity["Deposit/Withdrawals"] == "deposit", "Category"] = \
    chase_activity.loc[chase_activity["Deposit/Withdrawals"] == "deposit", desc_col].apply(lambda x: assign_category(x, deposit_keywords))

chase_activity.loc[chase_activity["Deposit/Withdrawals"] == "withdrawals", "Category"] = \
    chase_activity.loc[chase_activity["Deposit/Withdrawals"] == "withdrawals", desc_col].apply(lambda x: assign_category(x, withdrawal_keywords))

#Fill unmatched with "NA"
chase_activity["Category"] = chase_activity["Category"].fillna("NA")

#Save
chase_activity.to_excel(output_path, index=False)

#Openpyxl & color NA
wb = load_workbook(output_path)
ws = wb.active
red_fill = PatternFill(start_color="FF0000", end_color="FF0000", fill_type="solid")

#Openpyxl 1-based indexing & color start from row 2
cat_col_idx = chase_activity.columns.get_loc("Category") + 1

for row in range(2, ws.max_row + 1):
    if ws.cell(row=row, column=cat_col_idx).value == "NA":
        ws.cell(row=row, column=cat_col_idx).fill = red_fill

wb.save(output_path)
print(f"Saved to {output_path}")
