import re
import pandas as pd
import spacy
from geopy.geocoders import Nominatim
from geopy.extra.rate_limiter import RateLimiter

# ==================================================
# INPUT / OUTPUT
# ==================================================

INPUT_FILE = "pm25_step5_manual_pdf_extracted.xlsx"
OUTPUT_FILE = "pm25_ONE_ROW_PER_PAPER_ALL_VALUES_IO_FIRST.xlsx"

MAX_REPORTED_VALUES = 40

# ==================================================
# NLP MODEL
# ==================================================

nlp = spacy.load("en_core_web_sm")

geolocator = Nominatim(user_agent="pm25_one_row_nlp_project")
geocode = RateLimiter(geolocator.geocode, min_delay_seconds=1)

# ==================================================
# BASIC HELPERS
# ==================================================

def safe_text(x):
    if pd.isna(x):
        return ""
    return str(x).replace("\n", " ").replace("\r", " ").strip()


def clean_spaces(s):
    return re.sub(r"\s+", " ", safe_text(s)).strip()


def short_evidence(text, start, end, window=180):
    text = clean_spaces(text)
    s = max(0, start - window)
    e = min(len(text), end + window)
    snippet = text[s:e]
    snippet = clean_spaces(snippet)

    # Keep evidence short/medium, not very long
    if len(snippet) > 700:
        snippet = snippet[:700] + "..."

    return snippet


def valid_number(x):
    try:
        x = float(x)
    except Exception:
        return False

    # broad range because concentrations/temperature/RH/ACH can vary
    if x < 0:
        return False
    if x > 10000:
        return False

    return True


# ==================================================
# LOCATION EXTRACTION
# ==================================================

def clean_location(loc):
    loc = clean_spaces(loc)

    stop_words = [
        " during ", " using ", " with ", " by ", " for ",
        " from ", " among ", " across ", " where ", " while ",
        " because ", " due ", " and ", " respectively"
    ]

    lower = loc.lower()

    for s in stop_words:
        if s in lower:
            loc = loc[:lower.find(s)]
            break

    loc = re.sub(r"[^A-Za-z0-9,\-\s]", "", loc)
    loc = clean_spaces(loc).strip(" ,-")

    bad = [
        "Indoor", "Outdoor", "Sampling", "Monitoring", "Table",
        "Figure", "Results", "Methods", "Concentration", "Ratio",
        "Summer", "Winter", "Spring", "Autumn", "Fall"
    ]

    if loc in bad or len(loc) < 3:
        return ""

    return loc


def extract_location_candidate(title, location_evidence):
    combined = clean_spaces(title + " " + location_evidence)

    patterns = [
        r"case study in ([A-Z][A-Za-z\s,\-]+)",
        r"conducted in ([A-Z][A-Za-z\s,\-]+)",
        r"carried out in ([A-Z][A-Za-z\s,\-]+)",
        r"performed in ([A-Z][A-Za-z\s,\-]+)",
        r"located in ([A-Z][A-Za-z\s,\-]+)",
        r"measurements were conducted in ([A-Z][A-Za-z\s,\-]+)",
        r"sampling was conducted in ([A-Z][A-Za-z\s,\-]+)",
        r"residential buildings in ([A-Z][A-Za-z\s,\-]+)",
        r"residences in ([A-Z][A-Za-z\s,\-]+)",
        r"homes in ([A-Z][A-Za-z\s,\-]+)",
        r"households in ([A-Z][A-Za-z\s,\-]+)",
        r"schools in ([A-Z][A-Za-z\s,\-]+)",
        r"classrooms in ([A-Z][A-Za-z\s,\-]+)",
        r"in ([A-Z][A-Za-z\s\-]+,\s*[A-Z][A-Za-z\s\-]+)"
    ]

    candidates = []

    for p in patterns:
        m = re.search(p, combined)
        if m:
            loc = clean_location(m.group(1))
            if loc:
                candidates.append(loc)

    doc = nlp(combined[:5000])

    for ent in doc.ents:
        if ent.label_ in ["GPE", "LOC"]:
            loc = clean_location(ent.text)
            if loc:
                candidates.append(loc)

    final = []
    for c in candidates:
        if c not in final:
            final.append(c)

    return final[0] if final else ""


def geocode_location(location_candidate):
    if not location_candidate:
        return "", "", "", ""

    try:
        loc = geocode(location_candidate, addressdetails=True)
    except Exception:
        return "", "", "", ""

    if not loc:
        return "", "", "", ""

    address = loc.raw.get("address", {})

    city = (
        address.get("city") or
        address.get("town") or
        address.get("village") or
        address.get("municipality") or
        address.get("county") or
        ""
    )

    country = address.get("country", "")

    return city, country, loc.latitude, loc.longitude


# ==================================================
# CLASSIFICATION
# ==================================================

def detect_metric_type(text):
    t = text.lower()

    if "i/o ratio" in t or "indoor/outdoor ratio" in t or "indoor-to-outdoor ratio" in t or "indoor outdoor ratio" in t:
        return "I/O ratio"

    if "infiltration factor" in t:
        return "Infiltration factor"

    if "penetration factor" in t:
        return "Penetration factor"

    if "indoor concentration" in t or "indoor pm" in t or "indoor levels" in t:
        return "Indoor concentration"

    if "outdoor concentration" in t or "ambient concentration" in t or "outdoor pm" in t:
        return "Outdoor concentration"

    if "temperature" in t or "temp" in t:
        return "Temperature"

    if "relative humidity" in t or " rh " in f" {t} " or "humidity" in t:
        return "Relative humidity"

    if "air exchange" in t or "ach" in t or "ventilation" in t:
        return "Ventilation / ACH"

    if "co2" in t or "carbon dioxide" in t:
        return "CO2"

    if "pm2.5" in t or "pm10" in t or "particle" in t:
        return "Particle concentration"

    return "Other reported value"


def detect_pollutant(text):
    t = text.lower()

    if "pm2.5" in t or "pm 2.5" in t or "pm25" in t:
        return "PM2.5"

    if "pm10" in t or "pm 10" in t:
        return "PM10"

    if "pm1" in t or "pm 1" in t:
        return "PM1"

    if "particle number" in t or "pnc" in t:
        return "Particle number"

    if "ultrafine" in t or "ufp" in t:
        return "Ultrafine particles"

    if "black carbon" in t or " bc " in f" {t} ":
        return "Black carbon"

    if "co2" in t or "carbon dioxide" in t:
        return "CO2"

    if "temperature" in t:
        return "Temperature"

    if "humidity" in t or "rh" in t:
        return "Relative humidity"

    return "Check manually"


def detect_season(text):
    t = text.lower()
    seasons = []

    for s in ["summer", "winter", "spring", "autumn", "fall", "monsoon", "heating season", "non-heating season"]:
        if s in t:
            seasons.append(s)

    return "; ".join(sorted(set(seasons)))


def detect_condition(text):
    t = text.lower()
    conditions = []

    condition_map = {
        "residential": ["residential", "home", "homes", "household", "households", "residence", "residences"],
        "school": ["school", "classroom", "kindergarten"],
        "office": ["office"],
        "dormitory": ["dormitory", "dormitories"],
        "laboratory": ["laboratory", "lab"],
        "window open": ["window open", "windows open", "open window"],
        "window closed": ["window closed", "windows closed", "closed window"],
        "heating": ["heating season", "heating period"],
        "non-heating": ["non-heating", "non heating"],
        "urban": ["urban"],
        "rural": ["rural"],
        "traffic": ["traffic", "roadside", "road proximity"],
        "cooking": ["cooking", "kitchen"]
    }

    for label, words in condition_map.items():
        for w in words:
            if w in t:
                conditions.append(label)
                break

    return "; ".join(sorted(set(conditions)))


def detect_unit(text):
    t = text.lower()

    if "µg/m3" in t or "μg/m3" in t or "ug/m3" in t or "µg m" in t or "μg m" in t:
        return "µg/m³"

    if "ppm" in t:
        return "ppm"

    if "%" in t:
        return "%"

    if "°c" in t or "degc" in t or " c " in f" {t} ":
        return "°C"

    if "h−1" in t or "h-1" in t or "ach" in t:
        return "h⁻¹ / ACH"

    if "i/o" in t or "ratio" in t or "factor" in t:
        return "dimensionless"

    return "check manually"


def statistic_type(value, min_v, max_v, mean_v, sd_v):
    if min_v != "" and max_v != "":
        return "Range"
    if mean_v != "" and sd_v != "":
        return "Mean ± SD"
    if mean_v != "":
        return "Mean"
    if value != "":
        return "Single value"
    return "Check manually"


def priority_score(item):
    metric = item["Metric_Type"].lower()
    pollutant = item["Pollutant"].lower()

    # I/O ratio first always
    if metric == "i/o ratio" and pollutant == "pm2.5":
        return 1
    if metric == "i/o ratio":
        return 2

    # Then related building infiltration metrics
    if metric == "infiltration factor" and pollutant == "pm2.5":
        return 3
    if metric == "infiltration factor":
        return 4
    if metric == "penetration factor":
        return 5

    # Then concentrations
    if pollutant == "pm2.5":
        return 6
    if pollutant in ["pm10", "pm1", "particle number", "ultrafine particles"]:
        return 7

    # Then environmental/other values
    if metric in ["temperature", "relative humidity", "ventilation / ach", "co2"]:
        return 8

    return 9


# ==================================================
# VALUE EXTRACTION
# ==================================================

def extract_values_from_chunk(chunk):
    chunk = clean_spaces(chunk)

    extracted = []

    metric_type = detect_metric_type(chunk)
    pollutant = detect_pollutant(chunk)
    season = detect_season(chunk)
    condition = detect_condition(chunk)
    unit = detect_unit(chunk)

    # Range patterns
    range_patterns = [
        r"(\d+(?:\.\d+)?)\s*(?:to|–|-|—)\s*(\d+(?:\.\d+)?)",
        r"between\s*(\d+(?:\.\d+)?)\s*(?:and|to|–|-)\s*(\d+(?:\.\d+)?)",
        r"ranged from\s*(\d+(?:\.\d+)?)\s*(?:to|–|-)\s*(\d+(?:\.\d+)?)",
        r"range(?:d)?(?:\s+from|\s+of)?\s*(\d+(?:\.\d+)?)\s*(?:to|–|-)\s*(\d+(?:\.\d+)?)"
    ]

    for p in range_patterns:
        for m in re.finditer(p, chunk, flags=re.IGNORECASE):
            a = float(m.group(1))
            b = float(m.group(2))

            if valid_number(a) and valid_number(b):
                min_v = min(a, b)
                max_v = max(a, b)

                extracted.append({
                    "Metric_Type": metric_type,
                    "Pollutant": pollutant,
                    "Statistic": "Range",
                    "Season": season,
                    "Condition": condition,
                    "Value": "",
                    "Min": min_v,
                    "Max": max_v,
                    "Mean": round((min_v + max_v) / 2, 4),
                    "SD": "",
                    "Unit": unit,
                    "Evidence": short_evidence(chunk, m.start(), m.end())
                })

    # Mean ± SD
    plus_minus_patterns = [
        r"(\d+(?:\.\d+)?)\s*(?:±|\+/-|\+-)\s*(\d+(?:\.\d+)?)"
    ]

    for p in plus_minus_patterns:
        for m in re.finditer(p, chunk):
            mean_v = float(m.group(1))
            sd_v = float(m.group(2))

            if valid_number(mean_v) and valid_number(sd_v):
                extracted.append({
                    "Metric_Type": metric_type,
                    "Pollutant": pollutant,
                    "Statistic": "Mean ± SD",
                    "Season": season,
                    "Condition": condition,
                    "Value": "",
                    "Min": "",
                    "Max": "",
                    "Mean": mean_v,
                    "SD": sd_v,
                    "Unit": unit,
                    "Evidence": short_evidence(chunk, m.start(), m.end())
                })

    # Single values near key metric words
    metric_words = (
        r"I/O ratio|indoor/outdoor ratio|indoor-to-outdoor ratio|"
        r"infiltration factor|penetration factor|"
        r"indoor concentration|outdoor concentration|"
        r"PM2\.5|PM10|PM1|temperature|relative humidity|humidity|ACH|air exchange|CO2"
    )

    single_pattern = rf"(?:{metric_words})(?:[^0-9]{{0,100}})(\d+(?:\.\d+)?)"

    for m in re.finditer(single_pattern, chunk, flags=re.IGNORECASE):
        val = float(m.group(1))

        if valid_number(val):
            extracted.append({
                "Metric_Type": metric_type,
                "Pollutant": pollutant,
                "Statistic": "Single value",
                "Season": season,
                "Condition": condition,
                "Value": val,
                "Min": "",
                "Max": "",
                "Mean": "",
                "SD": "",
                "Unit": unit,
                "Evidence": short_evidence(chunk, m.start(), m.end())
            })

    return extracted


def split_into_chunks(text):
    text = clean_spaces(text)

    chunks = []

    # Existing evidence separator from previous extraction
    for part in text.split("|||"):
        part = clean_spaces(part)
        if part:
            chunks.append(part)

    # Sentence-level fallback
    sentences = re.split(r"(?<=[.!?])\s+", text)

    for s in sentences:
        s = clean_spaces(s)
        if len(s) > 30:
            chunks.append(s)

    # Deduplicate
    final = []
    for c in chunks:
        if c not in final:
            final.append(c)

    return final


def extract_all_reported_values(io_evidence, location_evidence):
    all_text = clean_spaces(io_evidence + " ||| " + location_evidence)

    chunks = split_into_chunks(all_text)

    values = []

    for chunk in chunks:
        vals = extract_values_from_chunk(chunk)
        values.extend(vals)

    # Remove duplicate values/evidence
    unique = []
    seen = set()

    for v in values:
        key = (
            v["Metric_Type"],
            v["Pollutant"],
            str(v["Value"]),
            str(v["Min"]),
            str(v["Max"]),
            str(v["Mean"]),
            str(v["SD"]),
            v["Evidence"][:100]
        )

        if key not in seen:
            seen.add(key)
            unique.append(v)

    # I/O ratio first, then other values
    unique = sorted(unique, key=priority_score)

    return unique[:MAX_REPORTED_VALUES]


# ==================================================
# MAIN
# ==================================================

df = pd.read_excel(INPUT_FILE)

output_rows = []

for i, row in df.iterrows():

    title = safe_text(row.get("Title", ""))
    doi = safe_text(row.get("DOI", ""))
    source_url = safe_text(row.get("Source_URL", ""))

    location_evidence = (
        safe_text(row.get("Combined_Location_Evidence", "")) or
        safe_text(row.get("Manual_Location_Evidence", "")) or
        safe_text(row.get("Location_Evidence_From_Paper", ""))
    )

    io_evidence = (
        safe_text(row.get("Combined_IO_Evidence", "")) or
        safe_text(row.get("Manual_IO_Evidence", "")) or
        safe_text(row.get("IO_Evidence_From_Paper", ""))
    )

    location_candidate = extract_location_candidate(title, location_evidence)
    city, country, latitude, longitude = geocode_location(location_candidate)

    reported_values = extract_all_reported_values(io_evidence, location_evidence)

    out = {
        "Topic": title,
        "DOI": doi,
        "Source_URL": source_url,
        "City": city,
        "Country": country,
        "Latitude": latitude,
        "Longitude": longitude,
        "NLP_Location_Candidate": location_candidate,
        "Location_Evidence_Text": location_evidence,
        "Original_IO_Evidence_Text": io_evidence,
        "NLP_Extraction_Status": "NLP extracted",
        "Manual_Check_Status": "Check before final use",
        "Manual_Notes": ""
    }

    for n in range(1, MAX_REPORTED_VALUES + 1):
        if n <= len(reported_values):
            item = reported_values[n - 1]
        else:
            item = {
                "Metric_Type": "",
                "Pollutant": "",
                "Statistic": "",
                "Season": "",
                "Condition": "",
                "Value": "",
                "Min": "",
                "Max": "",
                "Mean": "",
                "SD": "",
                "Unit": "",
                "Evidence": ""
            }

        out[f"Reported_{n}_Metric_Type"] = item["Metric_Type"]
        out[f"Reported_{n}_Pollutant"] = item["Pollutant"]
        out[f"Reported_{n}_Statistic"] = item["Statistic"]
        out[f"Reported_{n}_Season"] = item["Season"]
        out[f"Reported_{n}_Condition"] = item["Condition"]
        out[f"Reported_{n}_Value"] = item["Value"]
        out[f"Reported_{n}_Min"] = item["Min"]
        out[f"Reported_{n}_Max"] = item["Max"]
        out[f"Reported_{n}_Mean"] = item["Mean"]
        out[f"Reported_{n}_SD"] = item["SD"]
        out[f"Reported_{n}_Unit"] = item["Unit"]
        out[f"Reported_{n}_Evidence"] = item["Evidence"]

    output_rows.append(out)

    print(f"Processed {i + 1}/{len(df)}: {title[:80]}")

out_df = pd.DataFrame(output_rows)

out_df.to_excel(OUTPUT_FILE, index=False)

print("\nDONE")
print("Created:", OUTPUT_FILE)
print("Rows:", len(out_df))
print("Reported value blocks:", MAX_REPORTED_VALUES)