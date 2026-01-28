import os
import pandas as pd
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP

# File path
file_path = r"C:\Users\Admin\Documents\TakeonFile\AFC_CR_USD.csv"  # Change to .xlsx if needed

# Constants
SOT_COD = "CABSZWHA"
print('Enter the recon Date:')
ReconDate = input()
print('Enter the currency ID:')
CUR_ID =  input()
print('Enter the Sort code:')
SOT_COD2 = input()
SOT_COD2 = SOT_COD2.ljust(50)


# ---------- Helpers ----------
def to_decimal(value):
    """
    Safely convert raw Excel/CSV cell values to Decimal:
    - Treat None, NaN, empty, whitespace as 0
    - Remove commas
    - Fallback to 0 on invalid numeric strings
    """
    if value is None:
        return Decimal("0")
    s = str(value).strip()
    if s == "" or s.lower() == "nan":
        return Decimal("0")
    s = s.replace(",", "")
    try:
        return Decimal(s)
    except InvalidOperation:
        return Decimal("0")

def scale_and_pad_18(amount_dec):
    """
    Multiply by 10,000, round to integer, then return zero-padded 18-char string.
    (Change .zfill(18) to .zfill(17) if you need 17 chars exactly.)
    """
    scaled = (amount_dec * Decimal("10000")).quantize(Decimal("1"), rounding=ROUND_HALF_UP)
    return f"{scaled:.0f}".zfill(18)

# ---------- Read the file ----------
if file_path.lower().endswith(".csv"):
    df = pd.read_csv(file_path, dtype=str)
elif file_path.lower().endswith(".xlsx"):
    df = pd.read_excel(file_path, dtype=str)
else:
    raise ValueError("Unsupported file format. Use CSV or XLSX.")

# Normalize column names
df.columns = [col.strip().upper() for col in df.columns]

# Check required columns
required_cols = [
    "POSTING DATE", "TERMINAL", "RRN", "STAN", "NARRATION",
    "CARD NUMBER", "VALUE DATE", "DEBIT AMOUNT", "CREDIT AMOUNT"
]
missing = [col for col in required_cols if col not in df.columns]
if missing:
    raise ValueError(f"Missing columns: {missing}")

# ---------- Output file and preface lines ----------
output_file = r"C:\Users\Admin\Documents\TakeonFile\takeon_output.txt"

preface_line_1 = (

                  "COAO                                                                           00000000000000000000000CORONA    CS        0700 "
                  f"{ReconDate}"
                 )
                  
preface_line_2 = ( 
                   "COBOCABSZWHA   "
                   f"{SOT_COD}   "
                   f"{SOT_COD2}"
                   f"{CUR_ID}"
                   f"{ReconDate}"
                   "000010000000001"
                   f"{ReconDate}"
                   "000000000000000000D"
                  )   
                   

with open(output_file, "w", encoding="utf-8") as f:
    # Write the two lines first
    f.write(preface_line_1 + "\n")
    f.write(preface_line_2 + "\n")

    # Then process the rest of the data rows
    for _, row in df.iterrows():
        posting_date = str(row.get("POSTING DATE", "") or "").strip()
        rrn = str(row.get("RRN", "") or "").strip()
        stan = str(row.get("STAN", "") or "").strip()
        card = str(row.get("CARD NUMBER", "") or "").strip()
        value_date = str(row.get("VALUE DATE", "") or "").strip()

        # Convert credit/debit to decimals robustly
        credit_amount_dec = to_decimal(row.get("CREDIT AMOUNT", ""))
        debit_amount_dec  = to_decimal(row.get("DEBIT AMOUNT", ""))

        # Determine TOT.AMOUNT and C.SIGN (prefer non-zero credit, else debit)
        if credit_amount_dec != Decimal("0"):
            chosen_amount = credit_amount_dec
            c_sign = "C "
        elif debit_amount_dec != Decimal("0"):
            chosen_amount = debit_amount_dec
            c_sign = "D "
        else:
            chosen_amount = Decimal("0")
            c_sign = "D "  # Default if both empty/zero

        # Scale by 10000 and pad to 18 chars
        total_amount = scale_and_pad_18(chosen_amount)

        # Field formatting (left-pads/ljust as in your original code)
        rrn_fmt = rrn.ljust(32)
        stan_fmt = stan.ljust(35)
        card_fmt = card.ljust(20).removeprefix("'")  # keep your original behavior
  
        if posting_date == "nan":
            posting_date = ReconDate
             
   
        # Build the line (kept close to your original layout)
        line = (
            "COCOCABSZWHA   "
            f"{SOT_COD}   "
            f"{SOT_COD2}"
            f"{CUR_ID}"
            f"{posting_date}000010000000005"
            f"{total_amount}"
            f"{c_sign}"
            f"{posting_date*2}                "
            f"{rrn_fmt}"
            f"{stan_fmt}"
            f"{card_fmt}"
        )


        if posting_date == "Totals" :
            ClosingLine = ( 
                            "CODOCABSZWHA   "
                            f"{SOT_COD}   "
                            f"{SOT_COD2}"
                            f"{CUR_ID}"
                            f"{ReconDate}"
                            "000010000000003"
                            f"{ReconDate}"
                            f"{total_amount}"
                            f"{c_sign}"
                           ) 
            f.write(ClosingLine + "\n")               
        else :
            f.write(line + "\n")
             
        # Write each line directly (no need to store them first)
        #f.write(line + "\n")

print(f"✅ Lines generated and saved to {output_file}")
