#!/usr/bin/env python3
"""
import_from_source.py
======================
Reads rows from your surveillance export (Source_CIF_file.xlsx) and appends
them into CIF_Data_Template.xlsx's CIF_Data sheet, using the column mapping
below. Existing rows, formatting, and dropdowns in the template are left
untouched — new rows are just added after the last existing row.

Usage:
    python import_from_source.py --source Source_CIF_file.xlsx --template CIF_Data_Template.xlsx
"""

import argparse
import re
import sys
from pathlib import Path

import openpyxl
from openpyxl.utils import column_index_from_string

# ---------------------------------------------------------------------------
# Direct column mapping: our CIF_Data column -> source column letter
# ---------------------------------------------------------------------------
DIRECT_MAP = {
    "date_focal_person_notified": "F",
    "date_investigation": "BJ",
    "medical_record_no": "AH",
    "health_facility_name": "Y",
    "patient_name": "AK",
    "father_guardian_name": "AL",
    "date_of_birth": "AQ",
    "house_street_address": "X",
    "rural_village": "AD",
    "rural_union": "W",
    "rural_upazila": "V",
    "rural_district": "T",
    "date_onset_fever": "CE",
    "date_onset_rash": "CD",
    "mr_date_last_dose": "BQ",
    "case_investigated_by_date": "BJ",
}

# Source columns needed for special-case logic (not a direct copy)
SEX_COL = "AR"
AGE_YEARS_COL = "AO"
AGE_MONTHS_COL = "AP"
NATIONALITY_COL = "AT"
SYMPTOMS_COL = "CC"  # bracketed pipe-separated list, e.g. "[Fever | Rash | Cough | Coryza]"
VACCINATION_VERIFIED_COL = "BO"  # e.g. "[Vaccination card seen]" or "[None]"
TOTAL_DOSES_COL = "BP"  # word, e.g. "Two", "Unknown", or blank

# Symptoms-column keyword -> our CIF_Data Yes/No column
SYMPTOM_FLAGS = {
    "fever": "fever",
    "rash": "generalized_maculopapular_rash",
    "cough": "cough",
    "coryza": "coryza",
    "conjunctivitis": "conjunctivitis",
}

SEX_MAP = {"male": "M", "female": "F"}
NATIONALITY_MAP = {"forcibly-displaced myanmar national": "FDMN"}
WORD_TO_NUM = {
    "zero": 0, "one": 1, "two": 2, "three": 3, "four": 4, "five": 5,
    "six": 6, "seven": 7, "eight": 8, "nine": 9, "ten": 10,
}


def word_to_number(raw):
    raw = clean(raw).lower()
    if not raw:
        return ""
    if raw in WORD_TO_NUM:
        return str(WORD_TO_NUM[raw])
    try:
        return str(int(float(raw)))
    except ValueError:
        return ""


def card_confirmed(verified_raw):
    raw = clean(verified_raw).lower()
    return "vaccination card seen" in raw


def derive_vaccination_doses(verified_raw, total_doses_raw):
    """Returns (doses_by_card, doses_by_history) — exactly one populated."""
    doses = word_to_number(total_doses_raw)
    if not doses:
        return "", ""
    if card_confirmed(verified_raw):
        return doses, ""
    return "", doses


def format_nationality(raw):
    raw = clean(raw)
    return NATIONALITY_MAP.get(raw.lower(), raw)


def col_letter_to_values(ws, letter):
    idx = column_index_from_string(letter)
    return [ws.cell(row=r, column=idx).value for r in range(2, ws.max_row + 1)]


def clean(val):
    if val is None:
        return ""
    return str(val).strip()


def format_age(years_raw, months_raw):
    """Combine 'Age in years' + 'Age in months' into one value for the
    form's single Age field, e.g. years=0,months=3 -> '3m'; years=2,months=0 -> '2y'."""
    def to_int(v):
        v = clean(v)
        if v == "":
            return None
        try:
            return int(float(v))
        except ValueError:
            return None

    years, months = to_int(years_raw), to_int(months_raw)
    parts = []
    if years:
        parts.append(f"{years}y")
    if months:
        parts.append(f"{months}m")
    if not parts:
        if years == 0:
            return "0y"
        return ""
    return " ".join(parts)


def parse_symptoms(raw):
    """'[Fever | Rash | Cough | Coryza]' -> {'fever','rash','cough','coryza'} (lowercase)"""
    if not raw:
        return set()
    inner = str(raw).strip().strip("[]")
    tokens = [t.strip().lower() for t in inner.split("|")]
    return {t for t in tokens if t and t != "none"}


def build_rows(source_path: Path):
    wb = openpyxl.load_workbook(source_path)
    ws = wb["Sheet1"] if "Sheet1" in wb.sheetnames else wb.worksheets[0]

    direct_idx = {col: column_index_from_string(letter) for col, letter in DIRECT_MAP.items()}
    sex_idx = column_index_from_string(SEX_COL)
    age_years_idx = column_index_from_string(AGE_YEARS_COL)
    age_months_idx = column_index_from_string(AGE_MONTHS_COL)
    nationality_idx = column_index_from_string(NATIONALITY_COL)
    vax_verified_idx = column_index_from_string(VACCINATION_VERIFIED_COL)
    total_doses_idx = column_index_from_string(TOTAL_DOSES_COL)
    symptoms_idx = column_index_from_string(SYMPTOMS_COL)

    rows_out = []
    for r in range(2, ws.max_row + 1):
        # skip fully blank rows
        if all(ws.cell(row=r, column=c).value in (None, "") for c in range(1, ws.max_column + 1)):
            continue

        row_dict = {}
        for col_name, idx in direct_idx.items():
            row_dict[col_name] = clean(ws.cell(row=r, column=idx).value)

        sex_raw = clean(ws.cell(row=r, column=sex_idx).value).lower()
        row_dict["sex"] = SEX_MAP.get(sex_raw, "")
        row_dict["age"] = format_age(
            ws.cell(row=r, column=age_years_idx).value,
            ws.cell(row=r, column=age_months_idx).value,
        )
        row_dict["nationality"] = format_nationality(ws.cell(row=r, column=nationality_idx).value)
        by_card, by_history = derive_vaccination_doses(
            ws.cell(row=r, column=vax_verified_idx).value,
            ws.cell(row=r, column=total_doses_idx).value,
        )
        row_dict["mr_doses_by_card"] = by_card
        row_dict["mr_doses_by_history"] = by_history

        symptoms = parse_symptoms(ws.cell(row=r, column=symptoms_idx).value)
        for keyword, target_col in SYMPTOM_FLAGS.items():
            row_dict[target_col] = "Yes" if keyword in symptoms else "No"

        rows_out.append(row_dict)

    return rows_out


def append_to_template(template_path: Path, rows_out, sheet_name="CIF_Data"):
    wb = openpyxl.load_workbook(template_path)
    ws = wb[sheet_name]

    headers = [ws.cell(row=1, column=c).value for c in range(1, ws.max_column + 1)]
    header_idx = {h: i + 1 for i, h in enumerate(headers) if h}

    next_row = ws.max_row + 1
    # If row 2 is the pre-filled example row (grey italic), append after it regardless —
    # we never overwrite existing rows, only add new ones below.

    unmapped_written = set()
    for row_dict in rows_out:
        for col_name, value in row_dict.items():
            if col_name in header_idx:
                ws.cell(row=next_row, column=header_idx[col_name], value=value)
            else:
                unmapped_written.add(col_name)
        next_row += 1

    wb.save(template_path)
    return next_row - 1, unmapped_written


def main():
    parser = argparse.ArgumentParser(description="Import rows from the surveillance export into CIF_Data_Template.xlsx")
    parser.add_argument("--source", default="Source_CIF_file.xlsx")
    parser.add_argument("--template", default="CIF_Data_Template.xlsx")
    args = parser.parse_args()

    source_path = Path(args.source)
    template_path = Path(args.template)
    if not source_path.exists():
        sys.exit(f"ERROR: Source file not found: {source_path}")
    if not template_path.exists():
        sys.exit(f"ERROR: Template file not found: {template_path}")

    rows_out = build_rows(source_path)
    if not rows_out:
        print("No data rows found in the source file.")
        return

    last_row, unmapped = append_to_template(template_path, rows_out)
    print(f"Added {len(rows_out)} row(s) to '{template_path}' (now through row {last_row}).")

    all_target_cols = set(DIRECT_MAP.keys()) | {"sex"} | set(SYMPTOM_FLAGS.values())
    print("\nColumns populated from the source file:")
    for c in sorted(all_target_cols):
        print(f"  - {c}")
    print(
        "\nAll other CIF_Data columns (case_id_*, outbreak_id_*, vaccination "
        "SIA/by-history, specimen collection, sign-off, etc.) were left "
        "blank — they aren't in the mapping yet."
    )


if __name__ == "__main__":
    main()
