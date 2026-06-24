import pandas as pd

INPUT_FILE = "pm25_step5_manual_pdf_extracted_FLEXIBLE.xlsx"
OUTPUT_FILE = "pm25_NLP_review_sheet.xlsx"

df = pd.read_excel(INPUT_FILE)

# Keep only rows where PDF/text extraction was done
processed = df[
    df["Manual_Extraction_Status"].astype(str).str.strip().ne("")
].copy()

review = pd.DataFrame()

review["Topic"] = processed["Title"]

# NLP extracted/candidate fields
review["NLP_City_or_Location"] = processed.get("Manual_Location_Candidate", "")
review["NLP_Coordinates"] = processed.get("Manual_Coordinate_Candidate", "")
review["NLP_IO_Ratio_Candidate"] = processed.get("Manual_IO_Candidate", "")

# Evidence snippets for manual checking
review["Location_Evidence_From_Paper"] = processed.get("Manual_Location_Evidence", "")
review["IO_Evidence_From_Paper"] = processed.get("Manual_IO_Evidence", "")

# PDF checking info
review["PDF_File"] = processed.get("Manual_PDF_File", "")
review["PDF_Identity_Status"] = processed.get("Manual_PDF_Identity_Status", "")
review["NLP_Extraction_Status"] = processed.get("Manual_Extraction_Status", "")

# Empty columns for your manual check
review["Manual_Final_City"] = ""
review["Manual_Final_Country"] = ""
review["Manual_Final_Longitude"] = ""
review["Manual_Final_Latitude"] = ""
review["Manual_Final_IO_Ratio"] = ""
review["Manual_Check_Status"] = ""
review["Manual_Notes"] = ""

review.to_excel(OUTPUT_FILE, index=False)

print("Created:", OUTPUT_FILE)
print("Rows for review:", len(review))
print()
print("Open this file and cross-check NLP results:")
print(OUTPUT_FILE)