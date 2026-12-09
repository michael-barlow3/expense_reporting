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
