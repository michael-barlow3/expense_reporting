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
    "giant": {"name": "Giant", "category": "Groceries"},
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

US_STATES = (
    "AL|AK|AZ|AR|CA|CO|CT|DE|FL|GA|HI|ID|IL|IN|IA|KS|KY|LA|ME|MD|"
    "MA|MI|MN|MS|MO|MT|NE|NV|NH|NJ|NM|NY|NC|ND|OH|OK|OR|PA|RI|SC|"
    "SD|TN|TX|UT|VT|VA|WA|WV|WI|WY|DC"
)

COMMON_CITIES = [
    "lancaster", "lititz", "leola", "columbia", "ephrata", "etters",
    "danville", "harrisburg", "philadelphia", "pittsburgh", "reading",
    "york", "gettysburg", "new york", "brooklyn", "newark", "jersey city",
    "freehold", "atlanta", "wilmington", "marlborough", "east hanover",
    "mill creek", "east petersb", "bird in hand", "intercourse", "ronks",
]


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
        r"^atm withdrawal\s*-\s*",
        r"^withdrawal (?:from|to)\s+",
        r"^deposit (?:from|to)\s+",
        r"\b(?:sq|sp|fsp|py|tst|med\*|bm|pl\*)\b",
    ]
    for pattern in prefixes:
        cleaned = re.sub(pattern, " ", cleaned)

    cleaned = re.sub(r"x+\d+", " ", cleaned)
    cleaned = re.sub(r"\bbpf_dss_\S+", " ", cleaned)
    cleaned = re.sub(r"\b\d{4,}\b", " ", cleaned)
    cleaned = re.sub(r"\b\d{3}[\s\-]\d{3}[\s\-]\d{4}\b", " ", cleaned)
    cleaned = re.sub(rf"\b(?:{US_STATES})(?:\s+us)?\s*$", " ", cleaned, flags=re.IGNORECASE)
    cleaned = re.sub(r"[^a-z0-9\s]", " ", cleaned)
    return re.sub(r"\s+", " ", cleaned).strip()


def normalize_uncategorized_merchant(raw_description: str) -> str:
    """Dedicated cleanup procedure for rows flagged as Uncategorized.

    Strips leftover payment processor tags, store numbers, ACH/POS codes,
    batch file suffixes, cities, and state codes to produce a clean merchant name.
    """
    if not isinstance(raw_description, str) or not raw_description.strip():
        return ""

    cleaned = strip_noise(raw_description)

    # Remove leftover payment/ACH/POS tokens and batch file artifacts
    noise_tokens = [
        r"\bdebit crd ach tran\b",
        r"\bweb pmts?\b",
        r"\bbpf dss \d+ \d+ txt\b",
        r"\bpaygo cp\b",
        r"\bvending cp\b",
        r"\bq\d+\b",
        r"\b\d+\b",
    ]
    for pattern in noise_tokens:
        cleaned = re.sub(pattern, " ", cleaned)

    cleaned = re.sub(r"\s+", " ", cleaned).strip()

    # Strip trailing US state codes (e.g., PA, NJ, NY, DE, GA)
    state_pattern = rf"\b(?:{US_STATES})(?:\s+us)?\s*$"
    cleaned = re.sub(state_pattern, "", cleaned, flags=re.IGNORECASE).strip()

    # Strip trailing city names (longest-first so multi-word cities match first)
    for city in sorted(COMMON_CITIES, key=len, reverse=True):
        cleaned = re.sub(rf"\b{re.escape(city)}\s*$", "", cleaned, flags=re.IGNORECASE).strip()

    # Second pass on state codes in case state preceded city
    cleaned = re.sub(state_pattern, "", cleaned, flags=re.IGNORECASE).strip()
    cleaned = re.sub(r"\s+", " ", cleaned).strip()

    # Special formatting for common patterns
    if cleaned.startswith("check "):
        match = re.search(r"#?(\d+)", raw_description)
        return f"Check #{match.group(1)} Cashed" if match else "Check Cashed"
    if "highcompany" in cleaned:
        return "High Company"
    if cleaned.startswith("olo ") and "hg lanca" in cleaned:
        return "Honeygrow"

    return cleaned.title() if cleaned else strip_noise(raw_description).title()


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

        # Step 2: Run dedicated normalization procedure for Uncategorized rows
        if not matched_name or matched_category == "Uncategorized":
            clean_merchant = normalize_uncategorized_merchant(raw_str)
            close = get_close_matches(
                clean_merchant.lower(),
                discovered_merchants,
                n=1,
                cutoff=similarity_threshold,
            )
            if close:
                matched_name = close[0].title()
                match_type = "Fuzzy Match"
            else:
                discovered_merchants.append(clean_merchant.lower())
                matched_name = clean_merchant
                match_type = "New / Unmatched"

            matched_category = "Uncategorized"

            unmatched_records.append({
                "Match Type": match_type,
                "Suggested Keyword": clean_merchant.lower(),
                "Assigned Clean Name": matched_name,
                "Assigned Category": matched_category,
                "Original Description": raw_str,
            })

        normalized_names.append(matched_name)
        normalized_categories.append(matched_category)

    return normalized_names, normalized_categories, unmatched_records


def clean_existing_uncategorized(
    df: pd.DataFrame,
    source_col: str = "Transaction Description",
    merchant_col: str = "Normalized Merchant",
    category_col: str = "Category",
) -> pd.DataFrame:
    """Re-normalizes merchant names for any rows currently flagged as Uncategorized."""
    if category_col not in df.columns or source_col not in df.columns:
        return df

    uncat_mask = (
        df[category_col].fillna("").str.strip().str.lower() == "uncategorized"
    )
    if uncat_mask.any():
        df.loc[uncat_mask, merchant_col] = df.loc[uncat_mask, source_col].apply(
            normalize_uncategorized_merchant
        )
        print(
            f"Cleaned merchant names for {uncat_mask.sum()} 'Uncategorized' rows."
        )
    return df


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
    df = clean_existing_uncategorized(df, source_col, merchant_col, category_col)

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
