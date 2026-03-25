"""
=============================================================
  Mobile Money Transaction Anonymizer  (v2 — MTN + Orange)
  CSC 3221 – Introduction to Data Science | ICT University
  Collector: Fanyi Charlson | ID: ICTU20233841
=============================================================

HOW TO USE:
-----------
1. Install Python 3:  https://www.python.org/downloads/
   Recommended IDE  : VS Code  https://code.visualstudio.com/

2. Open a terminal (in VS Code: View → Terminal) and run ONCE:
      pip install pandas openpyxl

3. Put THIS script in the same folder as your transaction files.

4. Run:
      python anonymize_momo.py

5. Answer the two questions:
      - Path to file  →  drag & drop the file into the terminal
      - USER_ID       →  e.g.  USER_001

6. Clean file saved automatically as  user001.csv
   Repeat for each of the 10 participants.

WORKS WITH:
-----------
  Orange Money  →  .csv   (French columns: Date, Heure, Contenu …)
  MTN MoMo      →  .xlsx  (English columns: Date, Time, Content …)
=============================================================
"""

import pandas as pd
import re
import os
import sys
from io import StringIO


# ── Phone / name patterns ─────────────────────────────────────────────────────

# Orange Money: 9-digit local number   e.g. 686582327
PHONE_LOCAL   = re.compile(r'\b6\d{8}\b')

# MTN MoMo: 12-digit with country code  e.g. 237678062963
PHONE_INTL    = re.compile(r'\b237\d{9}\b')

# Name BEFORE phone (MTN style):  "NANGA EYEBE PAUL (237678062963)"
#   → captures everything in Title/UPPER case before the opening parenthesis
NAME_BEFORE   = re.compile(
    r'([A-Z][A-Za-z\s\.\-\']{2,60}?)\s*\(237\d{9}\)'
)

# Name AFTER phone (Orange Money style): "686582327 TABOUGUIA NGNOWA vers"
NAME_AFTER    = re.compile(
    r'\b(6\d{8})\s+([A-Z][A-Z\s]{2,50}?)(?=\s+(?:vers|reussi|to|par|de\b|\.|,))'
)


# ── Anonymize one message string ──────────────────────────────────────────────

def clean(text, uid):
    if not isinstance(text, str):
        return text

    # 1. MTN style — name before international number  e.g. "PAUL NANGA (237678062963)"
    text = NAME_BEFORE.sub(f'{uid} ([PHONE_REDACTED])', text)

    # 2. Orange Money style — number then name  e.g. "686582327 TABOUGUIA NGNOWA vers"
    text = NAME_AFTER.sub(f'[PHONE_REDACTED] {uid}', text)

    # 3. Any remaining international numbers
    text = PHONE_INTL.sub('[PHONE_REDACTED]', text)

    # 4. Any remaining local numbers
    text = PHONE_LOCAL.sub('[PHONE_REDACTED]', text)

    return text


# ── Detect remaining phones for verification ──────────────────────────────────

def count_remaining_phones(series):
    joined = series.dropna().str.cat(sep=' ')
    return (len(re.findall(r'\b6\d{8}\b', joined)) +
            len(re.findall(r'\b237\d{9}\b', joined)))


# ── Output filename from USER_ID ──────────────────────────────────────────────

def output_name(uid):
    # USER_001 → user001,  USER001 → user001
    clean_id = uid.lower().replace('_', '').replace(' ', '')
    return f"{clean_id}.csv"


# ── Orange Money CSV handler ──────────────────────────────────────────────────

def process_orange(path, uid):
    print("  Detected format: Orange Money CSV (French)")
    with open(path, 'r', encoding='utf-8-sig') as f:
        raw = f.readlines()

    # Find the real header row
    header_idx = next((i for i, l in enumerate(raw) if l.strip().startswith('Date,')), None)
    if header_idx is None:
        raise ValueError("Cannot find 'Date,' header row in this file.")

    df = pd.read_csv(StringIO(''.join(raw[header_idx:])))
    print(f"  Transactions found : {len(df)}")

    # Anonymize message body
    content_col = next((c for c in df.columns if 'contenu' in c.lower()), None)
    if content_col:
        df[content_col] = df[content_col].apply(lambda x: clean(x, uid))

    # Drop columns not needed for analysis
    drop = [c for c in df.columns if c.lower() in ('contact', 'téléphone', 'telephone', 'type')]
    df = df.drop(columns=drop, errors='ignore')

    df.insert(0, 'user_id', uid)
    return df


# ── MTN MoMo Excel handler ────────────────────────────────────────────────────

def process_mtn(path, uid):
    print("  Detected format: MTN MoMo Excel (.xlsx)")
    wb_raw = pd.ExcelFile(path)
    sheet  = wb_raw.sheet_names[0]

    # Read full sheet; find the real header row (contains 'Date')
    raw_df = pd.read_excel(path, sheet_name=sheet, header=None)
    header_row = None
    for i, row in raw_df.iterrows():
        if any(str(v).strip().lower() == 'date' for v in row if pd.notna(v)):
            header_row = i
            break

    if header_row is None:
        raise ValueError("Cannot find 'Date' header row in this Excel file.")

    df = pd.read_excel(path, sheet_name=sheet, header=header_row)
    # Drop completely empty rows
    df = df.dropna(how='all').reset_index(drop=True)
    print(f"  Transactions found : {len(df)}")

    # Anonymize message body
    content_col = next((c for c in df.columns if 'content' in str(c).lower()), None)
    if content_col:
        df[content_col] = df[content_col].apply(lambda x: clean(x, uid))

    # Drop columns not needed
    drop = [c for c in df.columns if str(c).lower() in ('contact', 'phone', 'type')]
    df = df.drop(columns=drop, errors='ignore')

    df.insert(0, 'user_id', uid)
    return df


# ── Main runner ───────────────────────────────────────────────────────────────

def anonymize(path, uid):
    ext = os.path.splitext(path)[1].lower()
    if ext == '.csv':
        df = process_orange(path, uid)
        content_col = next((c for c in df.columns if 'contenu' in c.lower()), None)
    elif ext in ('.xlsx', '.xls'):
        df = process_mtn(path, uid)
        content_col = next((c for c in df.columns if 'content' in str(c).lower()), None)
    else:
        raise ValueError(f"Unsupported file type: {ext}  (use .csv or .xlsx)")

    # Verify
    if content_col and content_col in df.columns:
        remaining = count_remaining_phones(df[content_col])
    else:
        remaining = 0

    if remaining:
        print(f"  WARNING: {remaining} phone number(s) may still remain — check manually!")
    else:
        print(f"  Verification : CLEAN — no phone numbers detected in output")

    # Save
    out_file = os.path.join(os.path.dirname(path), output_name(uid))
    df.to_csv(out_file, index=False, encoding='utf-8-sig')
    print(f"  Saved as     : {os.path.basename(out_file)}")
    return out_file


def main():
    print("=" * 60)
    print("  MoMo Transaction Anonymizer  (MTN + Orange Money)")
    print("  CSC 3221 | ICT University | Fanyi Charlson")
    print("=" * 60)

    print("\nDrag & drop your transaction file here (or type the path):")
    path = input("  File: ").strip().strip('"').strip("'")

    if not os.path.exists(path):
        print(f"\n  ERROR: File not found → {path}")
        sys.exit(1)

    print("\nEnter the USER_ID for this participant (e.g. USER_001):")
    uid = input("  USER_ID: ").strip()
    if not uid:
        print("  ERROR: USER_ID cannot be empty.")
        sys.exit(1)

    print()
    out = anonymize(path, uid)
    print(f"\n  DONE! Verify by opening: {os.path.basename(out)}")
    print("  Run again for the next participant.\n")


if __name__ == "__main__":
    main()