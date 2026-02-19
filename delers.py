import re
import pandas as pd

# =========================
# CONFIG
# =========================
INPUT_FILE  = r"C:\Users\likkitha\Downloads\Dlrs details master.xlsb"
OUTPUT_FILE = r"C:\Users\likkitha\Downloads\dealers_dump_cleaned_with_audit1.xlsx"

DUMP_SHEET = "Dealers dump"
CORR_SHEET = "Dlrs corrected data"

# Dump columns
DUMP_CUSTOMER = "Customer"
DUMP_NAME     = "Name 1"
DUMP_CITY     = "City"
DUMP_PHONE    = "Contact No."

# Corrected columns
CORR_CODE  = "Dealer Code"
CORR_NAME  = "Dealer Name"
CORR_CITY  = "Dealer City"
CORR_PHONE = "Contact No"

# =========================
# HELPERS
# =========================
def norm_code(x: object) -> str:
    if pd.isna(x):
        return ""
    s = str(x).strip()
    s = re.sub(r"\.0$", "", s)  # Excel numeric -> string clean
    return s.upper()

def norm_name(x: object) -> str:
    """Safe normalization for name-based matching (exact match only)."""
    if pd.isna(x):
        return ""
    s = str(x).strip().lower()
    s = re.sub(r"\s+", " ", s)
    s = re.sub(r"[^\w\s]", "", s)  # remove punctuation
    return s.strip()

def is_blank(x: object) -> bool:
    return pd.isna(x) or str(x).strip() == ""

def all_zeros(digits: str) -> bool:
    return digits != "" and set(digits) == {"0"}

def clean_phone(raw: object) -> str:
    """
    Rules:
    - Keep digits only
    - If starts with 91 and len==12 -> keep last 10
    - If 11 digits starting with 0 -> drop leading 0 (06742253410 -> 6742253410)
    - If >10 digits (other) -> keep last 10
    - all zeros / blank / <10 -> NA
    """
    if pd.isna(raw):
        return "NA"

    digits = re.sub(r"\D", "", str(raw).strip())

    if digits == "" or all_zeros(digits):
        return "NA"

    if len(digits) == 12 and digits.startswith("91"):
        digits = digits[-10:]
    elif len(digits) == 11 and digits.startswith("0"):
        digits = digits[1:]  # ✅ your requirement
    elif len(digits) > 10:
        digits = digits[-10:]

    if digits == "" or all_zeros(digits) or len(digits) < 10:
        return "NA"

    return digits

def phone_type(digits: str) -> str:
    if digits == "NA" or not re.fullmatch(r"\d{10}", digits):
        return "Invalid/NA"
    return "Mobile" if digits[0] in "6789" else "Landline"

# =========================
# LOAD (DO NOT DROP ANY ROWS)
# =========================
dump = pd.read_excel(INPUT_FILE, sheet_name=DUMP_SHEET, dtype=str)
corr = pd.read_excel(INPUT_FILE, sheet_name=CORR_SHEET, dtype=str)

dump.columns = [c.strip() for c in dump.columns]
corr.columns = [c.strip() for c in corr.columns]

# Basic column safety check
missing_dump_cols = [c for c in [DUMP_CUSTOMER, DUMP_NAME, DUMP_CITY, DUMP_PHONE] if c not in dump.columns]
missing_corr_cols = [c for c in [CORR_CODE, CORR_NAME, CORR_CITY, CORR_PHONE] if c not in corr.columns]
if missing_dump_cols:
    raise ValueError(f"Missing columns in '{DUMP_SHEET}': {missing_dump_cols}")
if missing_corr_cols:
    raise ValueError(f"Missing columns in '{CORR_SHEET}': {missing_corr_cols}")

# Preserve row count + order forever
dump["ROW_ID"] = range(1, len(dump) + 1)
original_row_count = len(dump)

# =========================
# BUILD LOOKUPS (WITH DUPLICATE-PROTECTION + NAME FALLBACK)
# =========================
corr["__key__"] = corr[CORR_CODE].apply(norm_code)
dump["__key__"] = dump[DUMP_CUSTOMER].apply(norm_code)

corr["__name_key__"] = corr[CORR_NAME].apply(norm_name)
dump["__name_key__"] = dump[DUMP_NAME].apply(norm_name)

# Detect duplicate dealer codes in corrected sheet (dangerous to map -> skip)
dup_code_keys = set(corr["__key__"][corr["__key__"].duplicated(keep=False)].dropna())

# Use only unique dealer codes for code-based mapping
corr_unique_code = corr[~corr["__key__"].isin(dup_code_keys)].copy()

# Code-based maps (safe)
corr_city_map = (
    corr_unique_code.loc[~corr_unique_code[CORR_CITY].apply(is_blank), ["__key__", CORR_CITY]]
    .drop_duplicates("__key__")
    .set_index("__key__")[CORR_CITY]
    .to_dict()
)

corr_phone_map = (
    corr_unique_code.loc[~corr_unique_code[CORR_PHONE].apply(is_blank), ["__key__", CORR_PHONE]]
    .drop_duplicates("__key__")
    .set_index("__key__")[CORR_PHONE]
    .to_dict()
)

# Name-based fallback mapping (ONLY if dealer name uniquely maps to ONE dealer code)
name_to_codes = corr_unique_code.groupby("__name_key__")["__key__"].nunique()
unique_name_keys = set(name_to_codes[name_to_codes == 1].index)

corr_name_map = (
    corr_unique_code[corr_unique_code["__name_key__"].isin(unique_name_keys)]
    .drop_duplicates("__name_key__")
    .set_index("__name_key__")["__key__"]
    .to_dict()
)

corr_keys_set = set(corr["__key__"].dropna().astype(str))

# =========================
# AUDIT LOG
# =========================
audit_rows = []

def log_change(row_id, key, customer, name1, field, old, new, source, reason):
    audit_rows.append({
        "ROW_ID": row_id,
        "Key(Customer/DealerCode)": key,
        "Customer": customer,
        "Name 1": name1,
        "Field": field,
        "Old Value": "" if pd.isna(old) else str(old),
        "New Value": "" if pd.isna(new) else str(new),
        "Source": source,
        "Reason": reason
    })

# =========================
# RESOLVE BEST KEY PER ROW (code first, then unique name match)
# =========================
def resolve_key(row):
    k = row["__key__"]
    if k and (k in corr_keys_set) and (k not in dup_code_keys):
        return k, "Code match"

    # fallback by Name only if unique exact match
    nk = row["__name_key__"]
    if nk and (nk in corr_name_map):
        return corr_name_map[nk], "Name fallback (unique exact)"

    return k, "No safe match"

dump["__resolved_key__"], dump["__match_type__"] = zip(*dump.apply(resolve_key, axis=1))

# =========================
# APPLY CITY CORRECTION (ONLY WHEN DUMP CITY BLANK)
# =========================
old_city = dump[DUMP_CITY].copy()

new_city = []
for _, row in dump.iterrows():
    k = row["__resolved_key__"]

    if is_blank(row[DUMP_CITY]) and k in corr_city_map:
        new_city.append(corr_city_map[k])
        log_change(
            row_id=row["ROW_ID"],
            key=k,
            customer=row[DUMP_CUSTOMER],
            name1=row[DUMP_NAME],
            field="City",
            old=row[DUMP_CITY],
            new=corr_city_map[k],
            source="Dlrs corrected data",
            reason=f"Dump City blank; filled via {row['__match_type__']}"
        )
    else:
        new_city.append(row[DUMP_CITY])

dump[DUMP_CITY] = new_city

# =========================
# APPLY PHONE CLEANING + BACKFILL FROM CORRECTED
# =========================
old_phone_raw = dump[DUMP_PHONE].copy()

final_phone = []
for _, row in dump.iterrows():
    k = row["__resolved_key__"]
    p_raw = row[DUMP_PHONE]
    cleaned = clean_phone(p_raw)

    # audit: format cleaned
    if str(p_raw).strip() != str(cleaned).strip():
        log_change(
            row_id=row["ROW_ID"],
            key=k,
            customer=row[DUMP_CUSTOMER],
            name1=row[DUMP_NAME],
            field="Contact No.",
            old=p_raw,
            new=cleaned,
            source="Dealers dump",
            reason="Cleaned format (+91/spaces/non-digits/11-digit leading 0 normalization)"
        )

    # backfill only if NA after cleaning (and safe resolved key)
    if cleaned == "NA" and k in corr_phone_map:
        corr_cleaned = clean_phone(corr_phone_map[k])
        if corr_cleaned != "NA":
            log_change(
                row_id=row["ROW_ID"],
                key=k,
                customer=row[DUMP_CUSTOMER],
                name1=row[DUMP_NAME],
                field="Contact No.",
                old=cleaned,
                new=corr_cleaned,
                source="Dlrs corrected data",
                reason=f"Dump phone NA after cleaning; replaced via {row['__match_type__']}"
            )
            cleaned = corr_cleaned

    final_phone.append(cleaned)

dump[DUMP_PHONE] = final_phone
dump["Phone Type"] = dump[DUMP_PHONE].apply(phone_type)

# =========================
# EXCEPTIONS (NO SILENT FAILURES)
# =========================
exceptions = []
for _, row in dump.iterrows():
    reasons = []
    orig_k = row["__key__"]
    resolved_k = row["__resolved_key__"]

    if is_blank(orig_k) and is_blank(row["__name_key__"]):
        reasons.append("Blank Customer and Name 1 -> cannot match")

    if orig_k in dup_code_keys:
        reasons.append("Duplicate Dealer Code in corrected sheet -> mapping skipped")

    # If still no safe match
    if (resolved_k not in corr_keys_set) or (resolved_k in dup_code_keys):
        reasons.append("No safe match found (code missing/unmatched, name not unique)")

    if is_blank(row[DUMP_CITY]):
        reasons.append("City still blank after mapping")

    if row[DUMP_PHONE] == "NA":
        reasons.append("Phone still NA after cleaning/mapping")

    if reasons:
        exceptions.append({
            "ROW_ID": row["ROW_ID"],
            "Original Key(Customer)": orig_k,
            "Resolved Key": resolved_k,
            "Match Type": row["__match_type__"],
            "Customer": row[DUMP_CUSTOMER],
            "Name 1": row[DUMP_NAME],
            "City": row[DUMP_CITY],
            "Contact No.": row[DUMP_PHONE],
            "Phone Type": row["Phone Type"],
            "Issue": " | ".join(reasons)
        })

audit_df = pd.DataFrame(audit_rows)
exceptions_df = pd.DataFrame(exceptions)

# =========================
# FINAL SAFETY CHECKS
# =========================
if len(dump) != original_row_count:
    raise RuntimeError(f"Row count changed! Input={original_row_count}, Output={len(dump)}. Aborting.")

# Remove helper cols (keep ROW_ID for traceability)
dump.drop(columns=["__key__", "__name_key__", "__resolved_key__", "__match_type__"], inplace=True)

# =========================
# EXPORT
# =========================
with pd.ExcelWriter(OUTPUT_FILE, engine="openpyxl") as writer:
    dump.to_excel(writer, index=False, sheet_name="Dealers dump cleaned")
    audit_df.to_excel(writer, index=False, sheet_name="Audit Log")
    exceptions_df.to_excel(writer, index=False, sheet_name="Exceptions")

print("✅ Done. Output saved to:", OUTPUT_FILE)
print("✅ Rows preserved:", original_row_count)
print("⚠️ Exceptions count:", len(exceptions_df))
