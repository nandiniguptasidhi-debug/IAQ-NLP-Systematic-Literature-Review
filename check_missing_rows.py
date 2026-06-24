import pandas as pd

INPUT_FILE = "pm25_step5_manual_pdf_extracted_FLEXIBLE.xlsx"
OUTPUT_FILE = "missing_rows_after_125_processed.xlsx"

df = pd.read_excel(INPUT_FILE)

status = df["Manual_Extraction_Status"].fillna("").astype(str).str.strip()

missing = df[status == ""].copy()

print("Total rows in Excel:", len(df))
print("Missing/unprocessed rows:", len(missing))

cols_to_show = []

for col in ["Row_Number", "Title", "DOI", "Source_URL"]:
    if col in missing.columns:
        cols_to_show.append(col)

print(missing[cols_to_show].head(30))

missing.to_excel(OUTPUT_FILE, index=False)

print("Saved:", OUTPUT_FILE)