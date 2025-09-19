# Chase Transactions Categorizer

Automate **bank transaction categorization** from Chase CSV exports.  
The script cleans, classifies, and exports transactions into a styled Excel file for easy review.

---

##  Features
-  **Deposit vs Withdrawal detection**  
-  **Custom keyword-based categorization** (flexible dictionaries)  
-  **Uppercased descriptions** for consistent text matching  
-  **Highlights unmatched rows in red** for manual review  
-  **Exports clean Excel file** ready for accounting/finance workflows  

---

##  Project Structure
```
├── chase_categories_g.py       # Main script
├── README.md                   # Project documentation
├── requirements.txt            # Dependencies
├── sample_data/
│   └── Chase.csv               # Example input (Chase export)
└── outputs/
    └── Chase_Categorized.xlsx  # Generated output
```

---

## ️ Requirements

Install dependencies:

```bash
pip install -r requirements.txt
```

Contents of `requirements.txt`:
```
pandas
openpyxl
```

---

##  Usage

1. Place your **Chase CSV export** in the project folder (or update `chase_activity_path` in the script).  

2. Update your **keywords** inside `chase_categories_g.py`:
   ```python
   deposit_keywords = {
       "Cash Deposit": ["ATM CASH DEPOSIT", "ATM CHECK DEPOSIT", "ZELLE PAYMENT FROM"],
       "Wire Deposit": ["REMOTE ONLINE DEPOSIT", "BOOK TRANSFER CREDIT"]
   }

   withdrawal_keywords = {
       "XXX": ["ZELLE PAYMENT TO XXX", "XXX"],
       "Credit Card": ["CHASE CREDIT CRD", "PAYMENT TO CHASE CARD ENDING IN"]
   }
   ```

3. Run the script:
   ```bash
   python chase_categories_g.py
   ```

4. Find the output in:
   ```
   outputs/Chase_Categorized.xlsx
   ```

---

##  Excel Styling
- **Category = NA** → cell highlighted **red**  
- Other entries → remain unstyled  

This makes it easy to **spot transactions requiring manual classification**.

---

##  Example Output

| Posting Date | Description           | Amount   | Deposit/Withdrawals | Category          |
|--------------|-----------------------|----------|----------------------|-------------------|
| 08/15/2025   | ZELLE PAYMENT TO XXX | -500.00  | withdrawals          | XXX       |
| 08/16/2025   | ATM CASH DEPOSIT      | 2000.00  | deposit              | Cash Deposit      |
| 08/18/2025   | UNKNOWN VENDOR        | -150.00  | withdrawals          | NA 🔴             |

---

##  Customization
- Change **file paths** in `chase_categories_g.py`:
  ```python
  chase_activity_path = r"C:\path\to\Chase.csv"
  output_path = r"C:\path\to\Chase_Categorized.xlsx"
  ```
- Expand **categories & keywords** as your business rules grow  
- Extend functionality: add **monthly summaries, pivot tables, or charts**  

---

##  Motivation
This project was built to streamline **bookkeeping for small businesses**, ensuring Chase transactions are quickly categorized and reviewed before import into accounting tools.  

It reduces manual Excel work and flags ambiguous entries for quick correction.



