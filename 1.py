import re
import pandas as pd


INPUT_FILE  = r"C:\Users\likkitha\Downloads\Dlrs details master.xlsb"
OUTPUT_FILE = r"C:\Users\likkitha\Downloads\dealers_dump_mapped_production.xlsx"

DUMP_SHEET = "Dealers dump"
CORR_SHEET = "Dlrs corrected data"

DUMP_CUSTOMER = "Customer"
DUMP_NAME     = "Name 1"
DUMP_CITY     = "City"
DUMP_PHONE    = "Contact No."


CORR_CODE  = "Dealer Code"
CORR_NAME  = "Dealer Name"
CORR_CITY  = "Dealer City"
CORR_PHONE = "Contact No"


def norm_code(x):
    if pd.isna(x): return ""
    s = str(x).strip()
    s = re.sub(r"\.0$", "", s) 
    return s.upper()

def norm_name(x):
    if pd.isna(x): return ""
    s = str(x).strip().lower()
    s = re.sub(r"\s+", " ", s)
    s = re.sub(r"[^\w\s]", "", s)  
    return s.strip()

def is_blank(x):
    return pd.isna(x) or str(x).strip() == ""

def all_zeros(d):
    return d != "" and set(d) == {"0"}

def clean_phone(raw):
    """
    - keep digits only
    - 91XXXXXXXXXX (12 digits) -> last 10
    - 0XXXXXXXXXX (11 digits) -> drop leading 0 (06742253410 -> 6742253410)
    - >10 digits -> last 10
    - blanks / all zeros / <10 -> NA
    """
    if pd.isna(raw):
        return "NA"
    digits = re.sub(r"\D", "", str(raw).strip())

    if digits == "" or all_zeros(digits):
        return "NA"

    if len(digits) == 12 and digits.startswith("91"):
        digits = digits[-10:]
    elif len(digits) == 11 and digits.startswith("0"):
        digits = digits[1:]     
    elif len(digits) > 10:
        digits = digits[-10:]

    if digits == "" or all_zeros(digits) or len(digits) < 10:
        return "NA"
    return digits

def is_valid_mobile(d):
    return bool(re.fullmatch(r"[6-9]\d{9}", d))

def phone_type(d):
    if d == "NA" or not re.fullmatch(r"\d{10}", d):
        return "Invalid/NA"
    return "Mobile" if is_valid_mobile(d) else "Landline"


dump = pd.read_excel(INPUT_FILE, sheet_name=DUMP_SHEET, dtype=str)
corr = pd.read_excel(INPUT_FILE, sheet_name=CORR_SHEET, dtype=str)

dump.columns = [c.strip() for c in dump.columns]
corr.columns = [c.strip() for c in corr.columns]

dump["ROW_ID"] = range(1, len(dump) + 1)
dump_row_count = len(dump)


dump["__code__"] = dump[DUMP_CUSTOMER].apply(norm_code)
dump["__name__"] = dump[DUMP_NAME].apply(norm_name)

corr["__code__"] = corr[CORR_CODE].apply(norm_code)
corr["__name__"] = corr[CORR_NAME].apply(norm_name)

dup_codes = set(corr["__code__"][corr["__code__"].duplicated(keep=False)].dropna())
corr_unique = corr[~corr["__code__"].isin(dup_codes)].copy()

corr_city_by_code = (
    corr_unique.loc[~corr_unique[CORR_CITY].apply(is_blank), ["__code__", CORR_CITY]]
    .drop_duplicates("__code__")
    .set_index("__code__")[CORR_CITY]
    .to_dict()
)

corr_phone_by_code = (
    corr_unique.loc[~corr_unique[CORR_PHONE].apply(is_blank), ["__code__", CORR_PHONE]]
    .drop_duplicates("__code__")
    .set_index("__code__")[CORR_PHONE]
    .to_dict()
)

name_counts = corr_unique.groupby("__name__")["__code__"].nunique()
unique_names = set(name_counts[name_counts == 1].index)
name_to_code = (
    corr_unique[corr_unique["__name__"].isin(unique_names)]
    .drop_duplicates("__name__")
    .set_index("__name__")["__code__"]
    .to_dict()
)

=
audit = []
exceptions = []

def log(row, field, old, new, source, reason):
    audit.append({
        "ROW_ID": row["ROW_ID"],
        "Customer": row[DUMP_CUSTOMER],
        "Name 1": row[DUMP_NAME],
        "Field": field,
        "Old Value": "" if pd.isna(old) else str(old),
        "New Value": "" if pd.isna(new) else str(new),
        "Source": source,
        "Reason": reason
    })

def resolve_code(row):
    c = row["__code__"]
    if c and c in corr_unique["__code__"].values and c not in dup_codes:
        return c, "code"
    n = row["__name__"]
    if n and n in name_to_code:
        return name_to_code[n], "name_unique"
    return c, "no_match"


new_city = []
new_phone = []

for _, row in dump.iterrows():
    resolved_code, match_type = resolve_code(row)
    issues = []

  
    old_c = row[DUMP_CITY]
    if resolved_code in corr_city_by_code:
        corrected_city = corr_city_by_code[resolved_code]
       
        if (not is_blank(corrected_city)) and (str(old_c).strip() != str(corrected_city).strip()):
            log(row, "City", old_c, corrected_city, "Dlrs corrected data",
                f"City corrected using {match_type} match")
            new_city.append(corrected_city)
        else:
            new_city.append(old_c)
    else:
        new_city.append(old_c)

  
    old_p = row[DUMP_PHONE]
    cleaned_dump = clean_phone(old_p)

    if str(old_p).strip() != str(cleaned_dump).strip():
        log(row, "Contact No.", old_p, cleaned_dump, "Dealers dump", "Phone format cleaned")

    final_p = cleaned_dump

    
    if final_p == "NA" and resolved_code in corr_phone_by_code:
        corrected_clean = clean_phone(corr_phone_by_code[resolved_code])
        if corrected_clean != "NA":
            log(row, "Contact No.", cleaned_dump, corrected_clean, "Dlrs corrected data",
                f"Phone replaced from corrected sheet using {match_type} match")
            final_p = corrected_clean

    new_phone.append(final_p)

    
    if is_blank(resolved_code) and is_blank(row["__name__"]):
        issues.append("No key (blank Customer and blank Name 1)")
    if row["__code__"] in dup_codes:
        issues.append("Duplicate Dealer Code in corrected sheet (skipped code mapping)")
    if match_type == "no_match":
        issues.append("No match in corrected sheet")
    if is_blank(new_city[-1]):
        issues.append("City blank after correction (corrected city not available)")
    if final_p == "NA":
        issues.append("Phone NA after cleaning/correction")

    if issues:
        exceptions.append({
            "ROW_ID": row["ROW_ID"],
            "Customer": row[DUMP_CUSTOMER],
            "Name 1": row[DUMP_NAME],
            "Resolved Dealer Code": resolved_code,
            "Match Type": match_type,
            "City": new_city[-1],
            "Contact No.": final_p,
            "Issue": " | ".join(issues)
        })

dump[DUMP_CITY] = new_city
dump[DUMP_PHONE] = new_phone
dump["Phone Type"] = dump[DUMP_PHONE].apply(phone_type)


if len(dump) != dump_row_count:
    raise RuntimeError(f"Row count changed! Input={dump_row_count}, Output={len(dump)}")

dump.drop(columns=["__code__", "__name__"], inplace=True)

audit_df = pd.DataFrame(audit)
exceptions_df = pd.DataFrame(exceptions)

==
with pd.ExcelWriter(OUTPUT_FILE, engine="openpyxl") as writer:
    dump.to_excel(writer, index=False, sheet_name="Dealers dump cleaned")
    audit_df.to_excel(writer, index=False, sheet_name="Audit Log")
    exceptions_df.to_excel(writer, index=False, sheet_name="Exceptions")

print("✅ Done:", OUTPUT_FILE)
print("✅ Dump rows preserved:", dump_row_count)
print("⚠️ Exceptions:", len(exceptions_df))
