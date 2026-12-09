# Bank Transaction Normalization & Categorization Workflow

**Date:** December 4, 2026  
**Topic:** Cleaning, normalizing, and categorizing bank transaction descriptions using Excel formulas, AI prompts, and Python scripts.

---

## Turn 1
**User:**
> Given the following spreadsheet, create a new column from the column labeled "Transaction Description" which has the following text removed from each occurance found: "Digital Card Purchse", "Debit Card Purchase", "Withdrawal from ", "Deposit from "

**Assistant:**
It looks like you didn't attach or paste the spreadsheet data yet. However, if you are working in **Excel** or **Google Sheets**, you can create this column yourself right away using a nested `SUBSTITUTE` formula.

Assuming your **Transaction Description** column starts in cell `B2`, paste this formula into the first cell of your new column and drag it down:

```excel
=TRIM(SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(B2, "Digital Card Purchse", ""), "Debit Card Purchase", ""), "Withdrawal from ", ""), "Deposit from ", ""))
```

### How it works:
* **`SUBSTITUTE(...)`**: Checks the cell for each of your four exact text strings and replaces them with nothing (`""`). *(Note: "Digital Card Purchse" matches the exact spelling in your prompt—if your sheet spells it "Purchase", adjust that word in the formula).*
* **`TRIM(...)`**: Cleans up any leftover leading or trailing spaces after the text is removed.

---

## Turn 2
**User:**
> *(Uploaded `2026-12-02_360Check...9248_RtQW6n.xlsx`)*  
> Given the following spreadsheet, create a new column from the column labeled "Transaction Description" which has all superfluous text removed

---

## Turn 3
**User:**
> *(Uploaded `2026-12-02_360Check...9248_kyFwHU.xlsx`)*  
> Given the following spreadsheet, create a new column from the column labeled "Transaction Description" which has new transaction entries made which are common to similar entries for both the Debits and the Credits

---

## Turn 4
**User:**
> what prompt should i use to identify common

**Assistant:**
To get the cleanest, most consistent grouping across both your debits and credits, use a **two-step prompt**: first have the AI analyze your unique descriptions to propose a clean mapping list, and then apply that mapping to your file.

Here is the exact prompt you can copy, paste, and attach your spreadsheet to:

> **Prompt:**
> "Analyze the 'Transaction Description' column in the attached spreadsheet across both Debits and Credits.
> 
> 1. **Strip out noise:** Ignore transaction type prefixes (e.g., 'Debit Card Purchase', 'Digital Card Purchase', 'Withdrawal from', 'Deposit from'), dates, store numbers, city/state locations, and reference codes.
> 2. **Normalize names:** Group similar variations under a single, clean merchant or payee name (for example, 'AMZN Mktp US*123' and 'Amazon.com' should both become 'Amazon').
> 3. **Create a new column:** Add a column titled **'Normalized Merchant'** with these standardized names.
> 4. **Provide a summary:** Before generating the final file, list the unique standardized names you created alongside the original descriptions you grouped under them so I can verify the matches."

### Why this prompt works well:
* **Explicit noise removal:** Bank feeds attach store IDs, timestamps, and payment methods that prevent exact matching; telling the AI what to ignore prevents duplicate categories.
* **Cross-type matching:** Explicitly mentioning *both Debits and Credits* ensures a purchase at a merchant and a refund from that same merchant get the exact same label.
* **Verification step:** Asking for a mapping list first prevents silent misclassifications on ambiguous bank codes.

---

## Turn 5
**User:**
> *(Uploaded `Book1_WMGza4.xlsx`)*  
> "Analyze the 'Transaction Description' column in the attached spreadsheet across both Debits and Credits.
> 1. Strip out noise: Ignore transaction type prefixes (e.g., 'Debit Card Purchase', 'Digital Card Purchase', 'Withdrawal from', 'Deposit from'), dates, store numbers, city/state locations, and reference codes.
> 2. Normalize names: Group similar variations under a single, clean merchant or payee name (for example, 'AMZN Mktp US*123' and 'Amazon.com' should both become 'Amazon').
> 3. Create a new column: Add a column titled 'Normalized Merchant' with these standardized names.
> 4. Provide a summary: Before generating the final file, list the unique standardized names you created alongside the original descriptions you grouped under them so I can verify the matches."

**Assistant:**
I have analyzed the 49 transactions in your spreadsheet across both **Debits** and **Credits**, stripped out the payment prefixes, phone numbers, store IDs, and locations, and grouped the variations under standardized names.

### 1. Standardized Merchant Mapping Summary

| Normalized Merchant | Original Transaction Description(s) |
| :--- | :--- |
| **Amazon** | • `Digital Card Purchase - AMAZON MKTPL ME7357NL3 AMZN COM BIL WA`<br>• `Digital Card Purchase - AMAZON MKTPL RD55R63C3 AMZN COM BIL WA`<br>• `Digital Card Purchase - AMAZON MKTPL L81GG58O3 AMZN COM BIL WA` |
| **Auntie Anne's** | • `Debit Card Purchase - AUNTIE ANNES 000112 LANCASTER PA` |
| **BJ's Restaurant & Brewhouse** | • `Debit Card Purchase - BJ S RESTAURANTS 582 LANCASTER PA` |
| **BJ's Wholesale Club** | • `Debit Card Purchase - BJS COM 5490 MARLBOROUGH MA` *(Kept separate from BJ's Restaurant)* |
| **Capital One** | • `Withdrawal from CAPITAL ONE MOBILE PMT` |
| **CVS Pharmacy** | • `Digital Card Purchase - CVS PHARMACY 01662 LANCASTER PA` |
| **DeltaCare** | • `Withdrawal from DeltaCare PREMIUM` |
| **Eden Om** | • `Debit Card Purchase - SP EDEN OM 8333450770 TX` |
| **Etsy** | • `Digital Card Purchase - ETSY INC ETSY COM JO BROOKLYN NY` |
| **ExpertPay** | • `Withdrawal from EXPERTPAY EXPERTPAY` |
| **Fine Wine & Good Spirits** | • `Digital Card Purchase - WINE AND SPIRITS 3615 LANCASTER PA` |
| **GEICO** | • `Withdrawal from GEICO PREM COLL` |
| **Geisinger Health Plan** | • `Debit Card Purchase - MED*GEISINGER HEALTH P DANVILLE, PA US` |
| **Google / YouTube** | • `Debit Card Purchase - GOOGLE YOUTUBE G CO HELPPAY CA` |
| **HappenBank** | • `Withdrawal from HappenBank 8885963157` |
| **McDonald's** | • `Debit Card Purchase - MCDONALDS 23704 LANCASTER PA`<br>• `Digital Card Purchase - MCDONALDS 23704 LANCASTER PA` |
| **Monthly Interest Paid** | • `Monthly Interest Paid` |
| **Mutual of Omaha** | • `Withdrawal from MUTUAL OF OMAHA MUTOFOMAHA` |
| **No. 1 Chinese Restaurant** | • `Debit Card Purchase - BM NO 1 CHINESE REST 6307763590 GA` |
| **Overture 3D** | • `Debit Card Purchase - SP OVERTURE 3D 7744149616 SC` |
| **PayPal (Jaclyn Barlow)** | • `Withdrawal from PAYPAL to JACLYN BARLOW PURCHASE` |
| **PPL Electric Utilities** | • `Withdrawal from PPL EU ELEC SVC` |
| **Red Robin** | • `Debit Card Purchase - RED ROBIN MILL CREEK LANCASTER PA` |
| **Santa's Money** | • `Deposit from Santas Money XXXXXXX1709` |
| **Sbarro** | • `Debit Card Purchase - SBARRO 5290 LANCASTER PA` |
| **Sheetz** | • `Debit Card Purchase - SHEETZ 2668 LANCASTER PA` |
| **Shopgapogoods** | • `Debit Card Purchase - SP SHOPGAPOGOODS 6125780641 MN` |
| **Sonic Drive-In** | • `Digital Card Purchase - SONIC DRIVE IN 6883 717 869 5963 PA` |
| **Stauffers of Kissel Hill** | • `Digital Card Purchase - STAUFFERS OF KISSELSSS LANCASTER PA` |
| **Stickii** | • `Debit Card Purchase - SP STICKII 6263992995 CA` |
| **Stir Fry 88** | • `Debit Card Purchase - STIR FRY 88 LANCASTER PA` |
| **Synergetic Communications** | • `Debit Card Purchase - SYNERGETIC COMMUNICATIO 629 2132024 TX` |
| **That Fish Place** | • `Digital Card Purchase - SQ THAT FISH PLACE LANCASTER PA` |
| **Walmart** | • `Debit Card Purchase - WALMART200015836473214 800 925 6278 AR` |
| **Wawa** | • `Digital Card Purchase - WAWA 8410 EAST HANOVER NJ` |
| **Weis Markets** | • `Digital Card Purchase - WEIS MARKETS 055 LANCASTER PA` |

### 2. Updated Spreadsheet Data (CSV Format)

```csv
Transaction Description,Transaction Type,Normalized Merchant
Withdrawal from PPL EU ELEC SVC,Debit,PPL Electric Utilities
Digital Card Purchase - SQ THAT FISH PLACE LANCASTER PA,Debit,That Fish Place
Debit Card Purchase - SP OVERTURE 3D 7744149616 SC,Debit,Overture 3D
Digital Card Purchase - WEIS MARKETS 055 LANCASTER PA,Debit,Weis Markets
Debit Card Purchase - BJ S RESTAURANTS 582 LANCASTER PA,Debit,BJ's Restaurant & Brewhouse
Deposit from Santas Money XXXXXXX1709,Credit,Santa's Money
"Debit Card Purchase - MED*GEISINGER HEALTH P DANVILLE, PA US",Debit,Geisinger Health Plan
Withdrawal from HappenBank 8885963157,Debit,HappenBank
Monthly Interest Paid,Credit,Monthly Interest Paid
Debit Card Purchase - SYNERGETIC COMMUNICATIO 629 2132024 TX,Debit,Synergetic Communications
Deposit from Santas Money XXXXXXX1709,Credit,Santa's Money
Withdrawal from MUTUAL OF OMAHA MUTOFOMAHA,Debit,Mutual of Omaha
Withdrawal from PAYPAL to JACLYN BARLOW PURCHASE,Debit,PayPal (Jaclyn Barlow)
Debit Card Purchase - RED ROBIN MILL CREEK LANCASTER PA,Debit,Red Robin
Debit Card Purchase - GOOGLE YOUTUBE G CO HELPPAY CA,Debit,Google / YouTube
Debit Card Purchase - SP STICKII 6263992995 CA,Debit,Stickii
Digital Card Purchase - CVS PHARMACY 01662 LANCASTER PA,Debit,CVS Pharmacy
Digital Card Purchase - CVS PHARMACY 01662 LANCASTER PA,Debit,CVS Pharmacy
Deposit from Santas Money XXXXXXX1709,Credit,Santa's Money
Debit Card Purchase - SP EDEN OM 8333450770 TX,Debit,Eden Om
Digital Card Purchase - AMAZON MKTPL ME7357NL3 AMZN COM BIL WA,Debit,Amazon
Digital Card Purchase - WEIS MARKETS 055 LANCASTER PA,Debit,Weis Markets
Digital Card Purchase - WEIS MARKETS 055 LANCASTER PA,Debit,Weis Markets
Debit Card Purchase - MCDONALDS 23704 LANCASTER PA,Debit,McDonald's
Withdrawal from GEICO PREM COLL,Debit,GEICO
Withdrawal from DeltaCare PREMIUM,Debit,DeltaCare
Digital Card Purchase - WINE AND SPIRITS 3615 LANCASTER PA,Debit,Fine Wine & Good Spirits
Debit Card Purchase - BM NO 1 CHINESE REST 6307763590 GA,Debit,No. 1 Chinese Restaurant
Debit Card Purchase - SHEETZ 2668 LANCASTER PA,Debit,Sheetz
Debit Card Purchase - BJS COM 5490 MARLBOROUGH MA,Debit,BJ's Wholesale Club
Digital Card Purchase - AMAZON MKTPL RD55R63C3 AMZN COM BIL WA,Debit,Amazon
Digital Card Purchase - SONIC DRIVE IN 6883 717 869 5963 PA,Debit,Sonic Drive-In
Digital Card Purchase - STAUFFERS OF KISSELSSS LANCASTER PA,Debit,Stauffers of Kissel Hill
Digital Card Purchase - STAUFFERS OF KISSELSSS LANCASTER PA,Debit,Stauffers of Kissel Hill
Debit Card Purchase - AUNTIE ANNES 000112 LANCASTER PA,Debit,Auntie Anne's
Debit Card Purchase - STIR FRY 88 LANCASTER PA,Debit,Stir Fry 88
Debit Card Purchase - MCDONALDS 23704 LANCASTER PA,Debit,McDonald's
Withdrawal from EXPERTPAY EXPERTPAY,Debit,ExpertPay
Debit Card Purchase - SBARRO 5290 LANCASTER PA,Debit,Sbarro
Digital Card Purchase - AMAZON MKTPL L81GG58O3 AMZN COM BIL WA,Debit,Amazon
Debit Card Purchase - SP SHOPGAPOGOODS 6125780641 MN,Debit,Shopgapogoods
Digital Card Purchase - MCDONALDS 23704 LANCASTER PA,Debit,McDonald's
Deposit from Santas Money XXXXXXX1709,Credit,Santa's Money
Digital Card Purchase - WAWA 8410 EAST HANOVER NJ,Debit,Wawa
Debit Card Purchase - WALMART200015836473214 800 925 6278 AR,Debit,Walmart
Withdrawal from CAPITAL ONE MOBILE PMT,Debit,Capital One
Withdrawal from PAYPAL to JACLYN BARLOW PURCHASE,Debit,PayPal (Jaclyn Barlow)
Digital Card Purchase - ETSY INC ETSY COM JO BROOKLYN NY,Debit,Etsy
Digital Card Purchase - ETSY INC ETSY COM JO BROOKLYN NY,Debit,Etsy
```

---

## Turn 6–12: Building `merchants_normalizer.py` & `merchants.json`
**User Requests:**
* Create a Python script to normalize transaction names under a clean merchant or payee name.
* Read and write directly to `.xlsx` or `.csv` files using `pandas` or `openpyxl`.
* Load `KNOWN_MERCHANTS` from an external JSON or CSV file (`merchants.json`).
* Log unmatched/fuzzy-matched merchants into a separate review file (`unmatched_review.csv`).
* Add a `Category` field to `merchants.json` and append a `Category` column to the normalized spreadsheet.
* Provide the complete `merchants_normalizer.py` script and a standalone starter `merchants.json`.

### Final Complete `merchants_normalizer.py`

```python
import argparse
from difflib import get_close_matches
import json
from pathlib import Path
import re
import pandas as pd

# Default starter rules with both "name" and "category"
DEFAULT_MERCHANTS = {
    "amazon": {"name": "Amazon", "category": "Shopping"},
    "amzn": {"name": "Amazon", "category": "Shopping"},
    "auntie anne": {"name": "Auntie Anne's", "category": "Dining"},
    "bj s restaurant": {
        "name": "BJ's Restaurant & Brewhouse",
        "category": "Dining",
    },
    "bjs com": {"name": "BJ's Wholesale Club", "category": "Groceries"},
    "capital one": {"name": "Capital One", "category": "Credit Card Payment"},
    "cvs": {"name": "CVS Pharmacy", "category": "Pharmacy & Health"},
    "deltacare": {"name": "DeltaCare", "category": "Insurance"},
    "eden om": {"name": "Eden Om", "category": "Shopping"},
    "etsy": {"name": "Etsy", "category": "Shopping"},
    "expertpay": {"name": "ExpertPay", "category": "Support & Transfers"},
    "wine and spirits": {
        "name": "Fine Wine & Good Spirits",
        "category": "Dining & Beverages",
    },
    "geico": {"name": "GEICO", "category": "Insurance"},
    "geisinger": {
        "name": "Geisinger Health Plan",
        "category": "Pharmacy & Health",
    },
    "youtube": {"name": "Google / YouTube", "category": "Subscriptions"},
    "happenbank": {"name": "HappenBank", "category": "Banking & Transfers"},
    "mcdonald": {"name": "McDonald's", "category": "Dining"},
    "mutual of omaha": {"name": "Mutual of Omaha", "category": "Insurance"},
    "no 1 chinese": {
        "name": "No. 1 Chinese Restaurant",
        "category": "Dining",
    },
    "overture 3d": {"name": "Overture 3D", "category": "Shopping"},
    "paypal": {"name": "PayPal", "category": "Transfers & Payments"},
    "ppl eu": {"name": "PPL Electric Utilities", "category": "Utilities"},
    "red robin": {"name": "Red Robin", "category": "Dining"},
    "santas money": {"name": "Santa's Money", "category": "Income / Deposits"},
    "sbarro": {"name": "Sbarro", "category": "Dining"},
    "sheetz": {"name": "Sheetz", "category": "Gas & Convenience"},
    "shopgapogoods": {"name": "Shopgapogoods", "category": "Shopping"},
    "sonic drive": {"name": "Sonic Drive-In", "category": "Dining"},
    "stauffers": {
        "name": "Stauffers of Kissel Hill",
        "category": "Groceries",
    },
    "stickii": {"name": "Stickii", "category": "Subscriptions"},
    "stir fry 88": {"name": "Stir Fry 88", "category": "Dining"},
    "synergetic": {
        "name": "Synergetic Communications",
        "category": "Bills & Services",
    },
    "that fish place": {"name": "That Fish Place", "category": "Pets"},
    "walmart": {"name": "Walmart", "category": "Groceries & Shopping"},
    "wawa": {"name": "Wawa", "category": "Gas & Convenience"},
    "weis markets": {"name": "Weis Markets", "category": "Groceries"},
}


def load_known_merchants(
    rules_path: str = "merchants.json",
) -> dict[str, dict[str, str]]:
  """Loads merchant names and categories from a .json or .csv file."""
  file_path = Path(rules_path)
  ext = file_path.suffix.lower()

  if not file_path.exists():
    print(f"Rules file '{file_path}' not found. Creating a starter file...")
    save_known_merchants(DEFAULT_MERCHANTS, rules_path)
    return DEFAULT_MERCHANTS.copy()

  if ext == ".json":
    with open(file_path, "r", encoding="utf-8") as f:
      raw_rules = json.load(f)

    parsed_rules = {}
    for k, v in raw_rules.items():
      key = str(k).strip().lower()
      if isinstance(v, dict):
        parsed_rules[key] = {
            "name": str(v.get("name", "")).strip(),
            "category": str(v.get("category", "Uncategorized")).strip(),
        }
      else:
        parsed_rules[key] = {
            "name": str(v).strip(),
            "category": "Uncategorized",
        }
    return parsed_rules

  elif ext == ".csv":
    rules_df = pd.read_csv(file_path).dropna(subset=["Keyword", "Clean Name"])
    if "Category" not in rules_df.columns:
      rules_df["Category"] = "Uncategorized"
    rules_df["Category"] = rules_df["Category"].fillna("Uncategorized")

    return {
        str(row["Keyword"]).strip().lower(): {
            "name": str(row["Clean Name"]).strip(),
            "category": str(row["Category"]).strip(),
        }
        for _, row in rules_df.iterrows()
    }

  else:
    raise ValueError(
        f"Unsupported rules format: {ext}. Please use .json or .csv."
    )


def save_known_merchants(
    rules: dict[str, dict[str, str]], rules_path: str = "merchants.json"
):
  """Saves the merchant dictionary back to .json or .csv."""
  file_path = Path(rules_path)
  ext = file_path.suffix.lower()
  sorted_rules = dict(sorted(rules.items()))

  if ext == ".json":
    with open(file_path, "w", encoding="utf-8") as f:
      json.dump(sorted_rules, f, indent=2)
  elif ext == ".csv":
    rows = [
        {
            "Keyword": k,
            "Clean Name": v["name"],
            "Category": v["category"],
        }
        for k, v in sorted_rules.items()
    ]
    pd.DataFrame(rows).to_csv(file_path, index=False)
  else:
    raise ValueError("Rules file must end with .json or .csv")


def sync_review_to_rules(
    review_path: str = "unmatched_review.csv",
    rules_path: str = "merchants.json",
):
  """Merges edited rows from unmatched_review.csv into merchants.json/csv."""
  review_file = Path(review_path)
  if not review_file.exists():
    raise FileNotFoundError(f"Review file not found: {review_file}")

  rules = load_known_merchants(rules_path)
  review_df = pd.read_csv(review_file).dropna(
      subset=["Suggested Keyword", "Assigned Clean Name"]
  )

  added_count = 0
  for _, row in review_df.iterrows():
    keyword = str(row["Suggested Keyword"]).strip().lower()
    clean_name = str(row["Assigned Clean Name"]).strip()
    category = str(row.get("Assigned Category", "Uncategorized")).strip()
    if not category or category.lower() == "nan":
      category = "Uncategorized"

    if keyword and clean_name:
      rules[keyword] = {"name": clean_name, "category": category}
      added_count += 1

  save_known_merchants(rules, rules_path)
  print(f"Synced {added_count} rules from '{review_file}' into '{rules_path}'.")


def strip_noise(text: str) -> str:
  """Removes bank prefixes, reference numbers, phone numbers, and state codes."""
  if not isinstance(text, str):
    return ""

  cleaned = text.lower()

  prefixes = [
      r"^digital card purch(?:ase|se)\s*-\s*",
      r"^debit card purchase\s*-\s*",
      r"^withdrawal from\s+",
      r"^deposit from\s+",
      r"\b(?:sq|sp|med\*|bm)\b",
  ]
  for pattern in prefixes:
    cleaned = re.sub(pattern, " ", cleaned)

  cleaned = re.sub(r"x+\d+", " ", cleaned)
  cleaned = re.sub(r"\b\d{4,}\b", " ", cleaned)
  cleaned = re.sub(r"\b\d{3}[\s\-]\d{3}[\s\-]\d{4}\b", " ", cleaned)
  cleaned = re.sub(r"\b[a-z]{2}(?:\s+us)?\s*$", " ", cleaned)
  cleaned = re.sub(r"[^a-z0-9\s]", " ", cleaned)
  return re.sub(r"\s+", " ", cleaned).strip()


def normalize_series(
    descriptions: pd.Series,
    known_merchants: dict[str, dict[str, str]],
    similarity_threshold: float = 0.75,
) -> tuple[list[str], list[str], list[dict]]:
  """Returns normalized merchant names, categories, and unmatched entries for review."""
  discovered_merchants = []
  normalized_names = []
  normalized_categories = []
  unmatched_records = []

  sorted_rules = sorted(
      known_merchants.items(), key=lambda item: len(item[0]), reverse=True
  )

  for raw in descriptions.fillna(""):
    raw_str = str(raw)
    cleaned = strip_noise(raw_str)
    if not cleaned:
      normalized_names.append("")
      normalized_categories.append("")
      continue

    matched_name = None
    matched_category = None

    # Step 1: Check explicit external rules first
    for keyword, info in sorted_rules:
      if keyword in cleaned:
        matched_name = info["name"]
        matched_category = info["category"]
        break

    # Step 2: Fallback to fuzzy matching and log for review
    if not matched_name:
      close = get_close_matches(
          cleaned, discovered_merchants, n=1, cutoff=similarity_threshold
      )
      if close:
        matched_name = close[0].title()
        match_type = "Fuzzy Match"
      else:
        discovered_merchants.append(cleaned)
        matched_name = cleaned.title()
        match_type = "New / Unmatched"

      matched_category = "Uncategorized"

      unmatched_records.append({
          "Match Type": match_type,
          "Suggested Keyword": cleaned,
          "Assigned Clean Name": matched_name,
          "Assigned Category": matched_category,
          "Original Description": raw_str,
      })

    normalized_names.append(matched_name)
    normalized_categories.append(matched_category)

  return normalized_names, normalized_categories, unmatched_records


def save_review_file(unmatched_records: list[dict], review_path: str):
  """Saves a deduplicated CSV of unmatched/fuzzy merchants for easy rule updates."""
  if not unmatched_records:
    print("All transactions matched your known rules! No review file needed.")
    return

  review_df = pd.DataFrame(unmatched_records)

  summary_df = (
      review_df.groupby(
          [
              "Match Type",
              "Suggested Keyword",
              "Assigned Clean Name",
              "Assigned Category",
          ],
          as_index=False,
      )
      .agg(
          Occurrences=("Original Description", "count"),
          Sample_Description=("Original Description", "first"),
      )
      .sort_values(by="Occurrences", ascending=False)
  )

  out_review = Path(review_path)
  summary_df.to_csv(out_review, index=False)
  print(
      f"Review needed: Logged {len(summary_df)} unique unknown/fuzzy merchants"
      f" to '{out_review}'."
  )


def process_spreadsheet(
    input_path: str,
    rules_path: str = "merchants.json",
    output_path: str = None,
    review_path: str = "unmatched_review.csv",
    source_col: str = "Transaction Description",
    merchant_col: str = "Normalized Merchant",
    category_col: str = "Category",
):
  """Reads a spreadsheet, adds Normalized Merchant and Category columns, and saves."""
  in_file = Path(input_path)
  if not in_file.exists():
    raise FileNotFoundError(f"Could not find file: {in_file}")

  known_merchants = load_known_merchants(rules_path)
  print(f"Loaded {len(known_merchants)} merchant rules from '{rules_path}'.")

  if output_path is None:
    out_file = in_file.with_name(f"{in_file.stem}_normalized{in_file.suffix}")
  else:
    out_file = Path(output_path)

  ext = in_file.suffix.lower()
  if ext in [".xlsx", ".xls"]:
    df = pd.read_excel(in_file)
  elif ext == ".csv":
    df = pd.read_csv(in_file)
  else:
    raise ValueError(
        f"Unsupported file format: {ext}. Please use .xlsx or .csv."
    )

  if source_col not in df.columns:
    raise KeyError(
        f"Column '{source_col}' not found. Available columns:"
        f" {list(df.columns)}"
    )

  df[merchant_col], df[category_col], unmatched_records = normalize_series(
      df[source_col], known_merchants
  )

  out_ext = out_file.suffix.lower()
  if out_ext in [".xlsx", ".xls"]:
    df.to_excel(out_file, index=False)
  elif out_ext == ".csv":
    df.to_csv(out_file, index=False)
  else:
    raise ValueError(
        f"Unsupported output format: {out_ext}. Please use .xlsx or .csv."
    )

  print(
      f"Success! Saved {len(df)} rows with '{merchant_col}' and"
      f" '{category_col}' to: {out_file}"
  )
  save_review_file(unmatched_records, review_path)


if __name__ == "__main__":
  parser = argparse.ArgumentParser(
      description="Normalize bank transaction descriptions and assign categories."
  )
  parser.add_argument(
      "input_file",
      nargs="?",
      default="Book1.xlsx",
      help="Path to the input .xlsx or .csv file (default: Book1.xlsx)",
  )
  parser.add_argument(
      "-r",
      "--rules",
      default="merchants.json",
      help="Path to rules file (.json or .csv, default: merchants.json)",
  )
  parser.add_argument(
      "-o",
      "--output",
      default=None,
      help="Optional custom output file path",
  )
  parser.add_argument(
      "--review",
      default="unmatched_review.csv",
      help="Path for unmatched review CSV (default: unmatched_review.csv)",
  )
  parser.add_argument(
      "--sync",
      action="store_true",
      help="Merge edited entries from unmatched_review.csv into your rules file",
  )

  args = parser.parse_args()

  if args.sync:
    sync_review_to_rules(review_path=args.review, rules_path=args.rules)
  else:
    process_spreadsheet(
        input_path=args.input_file,
        rules_path=args.rules,
        output_path=args.output,
        review_path=args.review,
    )
```

---

## Turn 13: Running `merchants_normalizer.py`
**User:**
> How do I run the merchants_normalizer.py code

**Assistant:**
1. **Set Up Your Folder:** Place `merchants_normalizer.py`, `merchants.json`, and your spreadsheet (e.g., `2026-12-02_360Check.xlsx`) in the same folder.
2. **Install Dependencies (First Time Only):**
   ```bash
   cd path/to/BankNormalizer
   pip install pandas openpyxl
   ```
3. **Run the Script:**
   ```bash
   python merchants_normalizer.py "2026-12-02_360Check.xlsx"
   ```
4. **Review & Sync New Merchants:** Edit `unmatched_review.csv` and merge updates back into `merchants.json`:
   ```bash
   python merchants_normalizer.py --sync
   ```

---

## Turn 14–17: Converting a Text List to JSON (`txt_to_json.py`)
**User:**
> how do I convert a text file to a JSON file where each line in the list becomes a new JSON object

**Assistant:**
```python
import json
from pathlib import Path

def convert_txt_to_json(txt_path: str, json_path: str):
  input_file = Path(txt_path)
  if not input_file.exists():
    raise FileNotFoundError(f"Could not find file: {input_file}")

  result = {}

  # Read each non-empty line from the text file
  with open(input_file, "r", encoding="utf-8") as f:
    for line in f:
      original = line.strip()
      if not original:
        continue  # Skip blank lines

      key = original.lower()
      result[key] = {"name": original, "category": ""}

  # Write formatted JSON output
  with open(json_path, "w", encoding="utf-8") as f:
    json.dump(result, f, indent=2)

  print(f"Converted {len(result)} lines into '{json_path}'.")

if __name__ == "__main__":
  convert_txt_to_json("UnCatList.txt", "new_merchants.json")
```

---

## Turn 18–22: Stripping Numbers, State Codes, and Cities (`clean_merchants_json.py`)
**User:**
> remove all numbers from the new_merchants.json file  
> Update the script to also strip trailing 2-letter state codes and city names (such as LANCASTER PA or NY)?

**Assistant:**
```python
import json
from pathlib import Path
import re

# All 50 US state abbreviations + DC
US_STATES = (
    "AL|AK|AZ|AR|CA|CO|CT|DE|FL|GA|HI|ID|IL|IN|IA|KS|KY|LA|ME|MD|"
    "MA|MI|MN|MS|MO|MT|NE|NV|NH|NJ|NM|NY|NC|ND|OH|OK|OR|PA|RI|SC|"
    "SD|TN|TX|UT|VT|VA|WA|WV|WI|WY|DC"
)

# Add any multi-word or single-word cities you want stripped when appearing at the end
CITIES_TO_STRIP = [
    "lancaster",
    "danville",
    "east hanover",
    "brooklyn",
    "marlborough",
    "york",
    "harrisburg",
    "philadelphia",
    "reading",
    "lititz",
    "ephrata",
    "manheim",
    "elizabethtown",
    "columbia",
    "mill creek",
]

def clean_text(text: str) -> str:
  """Removes digits, trailing US state/country codes, and trailing city names."""
  # 1. Remove all digits and punctuation
  cleaned = re.sub(r"\d+", " ", text)
  cleaned = re.sub(r"[^\w\s']", " ", cleaned)
  cleaned = re.sub(r"\s+", " ", cleaned).strip()

  # 2. Strip trailing country/state codes (e.g., "PA", "PA US", "NY")
  state_pattern = rf"\b(?:{US_STATES})(?:\s+US)?\s*$"
  cleaned = re.sub(state_pattern, "", cleaned, flags=re.IGNORECASE).strip()

  # 3. Strip trailing city names (sorted longest-first so "east hanover" matches before "hanover")
  sorted_cities = sorted(CITIES_TO_STRIP, key=len, reverse=True)
  for city in sorted_cities:
    city_pattern = rf"\b{re.escape(city)}\s*$"
    cleaned = re.sub(city_pattern, "", cleaned, flags=re.IGNORECASE).strip()

  # 4. Run a second pass on state codes in case a city appeared after the state
  cleaned = re.sub(state_pattern, "", cleaned, flags=re.IGNORECASE).strip()

  return re.sub(r"\s+", " ", cleaned).strip()

def clean_merchants_file(
    input_path: str = "new_merchants.json",
    output_path: str = "new_merchants_cleaned.json",
):
  in_file = Path(input_path)
  if not in_file.exists():
    raise FileNotFoundError(f"Could not find file: {in_file}")

  with open(in_file, "r", encoding="utf-8") as f:
    data = json.load(f)

  cleaned_data = {}

  for raw_key, info in data.items():
    clean_key = clean_text(raw_key).lower()
    if not clean_key:
      continue

    if isinstance(info, dict):
      raw_name = str(info.get("name", ""))
      clean_name = clean_text(raw_name).title()
      cleaned_data[clean_key] = {
          "name": clean_name,
          "category": info.get("category", ""),
      }
    else:
      cleaned_data[clean_key] = clean_text(str(info)).title()

  with open(output_path, "w", encoding="utf-8") as f:
    json.dump(dict(sorted(cleaned_data.items())), f, indent=2)

  print(f"Cleaned {len(cleaned_data)} entries and saved to '{output_path}'.")

if __name__ == "__main__":
  clean_merchants_file("new_merchants.json", "new_merchants_cleaned.json")
```

---

## Turn 23: Identifying Specific Bank Entries
**User:**
> Given the following list, search the web to identify what each item in the list might be as well as a category of what it might fall into:
> 2 LINCARE CLEARWATER FL
> 2730 SANTANDER ARENA READING PA
> 2ND AND CHARLES 2107 HARRISBURG PA
> 360 Checking Card Adjustment
> 360 Checking Card Adjustment
> 360 Checking XXXXXXX0081
> 7 ELEVEN 35933 CHARLESTON WV
> 7-ELEVEN NEW YORK, NY US
> 770510487C FABULOUS PURCHASE
> 770510487C MAKLABU GMBH PURCHASE
> ACTBLUE DCCC HOUSEDEM 6175177600 MA
> ACTBLUE DEMOCRATSWHOW 6175177600 MA
> ACTBLUE GINA HINOJOSA 6175177600 MA
> ACTBLUE STRAT INSTITU 6175177600 MA

**Assistant:**

| **Transaction Entry** | **Identified Entity / Description** | **Suggested Category** |
|---|---|---|
| **`2 LINCARE CLEARWATER FL`** | **Lincare** — Home respiratory care and durable medical equipment (DME) supplier in Clearwater, FL. | **Pharmacy & Health** |
| **`2730 SANTANDER ARENA READING PA`** | **Santander Arena** — Multi-purpose arena and entertainment venue in Reading, PA. | **Entertainment** |
| **`2ND AND CHARLES 2107 HARRISBURG PA`** | **2nd & Charles** — Specialty retail store in Harrisburg, PA buying and selling books, games, vinyl, and collectibles. | **Shopping** |
| **`360 Checking Card Adjustment`** *(x2)* | **Capital One 360 Checking** — Internal bank debit card transaction adjustment. | **Banking & Transfers** |
| **`360 Checking XXXXXXX0081`** | **Capital One 360 Checking** — Internal transfer to or from another 360 Checking account ending in `0081`. | **Banking & Transfers** |
| **`7 ELEVEN 35933 CHARLESTON WV`** | **7-Eleven** — Convenience store and gas station in Charleston, WV. | **Gas & Convenience** |
| **`7-ELEVEN NEW YORK, NY US`** | **7-Eleven** — Convenience store in New York, NY. | **Gas & Convenience** |
| **`770510487C FABULOUS PURCHASE`** | **Fabulous** — Subscription charge for the Fabulous daily routine and wellness app. | **Subscriptions** |
| **`770510487C MAKLABU GMBH PURCHASE`** | **Maklabu GmbH** — Swiss software company behind Calligraphr and Barcode-Studio. | **Software & Apps** |
| **`ACTBLUE DCCC HOUSEDEM 6175177600 MA`** | **ActBlue (DCCC)** — Political contribution to the Democratic Congressional Campaign Committee. | **Donations & Political** |
| **`ACTBLUE DEMOCRATSWHOW 6175177600 MA`** | **ActBlue** — Political contribution to a Democratic campaign/PAC (*"Democrats Who Win"*). | **Donations & Political** |
| **`ACTBLUE GINA HINOJOSA 6175177600 MA`** | **ActBlue (Gina Hinojosa)** — Political contribution for Texas gubernatorial candidate Gina Hinojosa. | **Donations & Political** |
| **`ACTBLUE STRAT INSTITU 6175177600 MA`** | **ActBlue** — Contribution to a political or advocacy organization (*"Strategic/Strategy Institute"*). | **Donations & Political** |

---

## Turn 24–25: Full Uncategorized Merchant Analysis & Expanded `merchants.json`
**User:**
> *(Uploaded `UnCatList_i_nRvv.txt`)*  
> Given the following list, search the web to identify what each item in the list might be as well as a category of what it might fall into  
> Generate this expanded JSON as a downloadable `merchants.json` file merged together with your original 36 rules?

**Assistant:**
Analyzed and categorized 300+ uncategorized bank transaction lines across 8 major spending categories:
1. **Dining, Coffee, Bakeries & Bars**
2. **Groceries, Specialty Foods & Alcohol**
3. **Conventions, Events, Arts & Entertainment**
4. **Travel, Transit, Parking & Auto**
5. **Retail, Shopping, Crafts & Hobbies**
6. **Digital Apps, Streaming, Software & Telecom**
7. **Health, Medical, Pets & Services**
8. **Banking, Credit Cards, Transfers & Donations**

Generated the downloadable **`merchants.json`** file containing **407 total rules** (combining the original 36 rules with 371 newly identified merchant mappings), each structured with standardized `name` and `category` values for use with `merchants_normalizer.py`.
