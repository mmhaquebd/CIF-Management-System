#!/usr/bin/env python3
"""
build_template_from_source.py
==============================
One-command pipeline: reads your surveillance export (Source_CIF_file.xlsx)
and produces a complete, ready-to-use CIF_Data_Template.xlsx — full column
headers, dropdowns, the Field_Guide sheet, AND your mapped data rows already
filled in.

Run this any time you have a fresh export and want a clean template built
from it. (If you'd rather ADD new rows to an existing template without
rebuilding it, use import_from_source.py instead.)

Usage:
    python build_template_from_source.py --source Source_CIF_file.xlsx --output CIF_Data_Template.xlsx
"""

import argparse
import sys
from pathlib import Path

import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.utils import get_column_letter, column_index_from_string

FONT_NAME = "Arial"

# ---------------------------------------------------------------------------
# 1. Column list for the CIF_Data sheet — must match generate_cif_overlay.py
# ---------------------------------------------------------------------------
COLUMNS = [
    ("outbreak_id_district_code", "ID"), ("outbreak_id_upz_mun_code", "ID"),
    ("outbreak_id_onset_year", "ID"), ("outbreak_number", "ID"), ("is_index_case", "ID"),

    ("date_focal_person_notified", "BG"), ("name_person_notifying", "BG"),
    ("date_investigation", "BG"), ("investigator_designation_address", "BG"),
    ("date_visit_admission", "BG"), ("medical_record_no", "BG"), ("health_facility_name", "BG"),

    ("case_id_district_code", "PID"), ("case_id_upz_mun_code", "PID"),
    ("case_id_onset_year", "PID"), ("case_id_case_number", "PID"),
    ("patient_name", "PID"), ("father_guardian_name", "PID"), ("date_of_birth", "PID"),
    ("age", "PID"), ("sex", "PID"), ("religion", "PID"), ("nationality", "PID"), ("house_street_address", "PID"),
    ("contact_number", "PID"), ("rural_village", "PID"), ("rural_union", "PID"),
    ("rural_upazila", "PID"), ("rural_district", "PID"), ("urban_mahalla", "PID"),
    ("urban_ward_no", "PID"), ("urban_zone", "PID"), ("urban_municipality_cc", "PID"),
    ("urban_district", "PID"),

    ("fever", "CLIN"), ("date_onset_fever", "CLIN"),
    ("generalized_maculopapular_rash", "CLIN"), ("date_onset_rash", "CLIN"),

    ("cough", "ACLIN"), ("coryza", "ACLIN"), ("conjunctivitis", "ACLIN"),
    ("joint_pain", "ACLIN"), ("joint_pain_which_joints", "ACLIN"),
    ("lymph_node_swelling", "ACLIN"), ("lymph_suboccipital", "ACLIN"),
    ("lymph_post_auricular", "ACLIN"), ("lymph_cervical", "ACLIN"),
    ("pregnant", "ACLIN"), ("pregnant_duration_weeks", "ACLIN"),

    ("mr_doses_by_card", "VAX"), ("mr_doses_by_history", "VAX"), ("mr_doses_sia", "VAX"),
    ("mr_date_last_dose", "VAX"), ("measles_doses_by_card", "VAX"),
    ("measles_doses_by_history", "VAX"), ("measles_doses_sia", "VAX"),
    ("measles_date_last_dose", "VAX"), ("mmr_doses_by_card", "VAX"),
    ("mmr_doses_by_history", "VAX"), ("mmr_doses_sia", "VAX"), ("mmr_date_last_dose", "VAX"),

    ("travel_outside_area", "TRAV"), ("travel_period_from", "TRAV"),
    ("travel_period_to", "TRAV"), ("travel_place_address", "TRAV"),
    ("travel_village_mahalla", "TRAV"), ("travel_union_ward", "TRAV"),
    ("travel_upazila_muni_cc", "TRAV"), ("travel_district", "TRAV"),

    ("serum_date_collected", "SPEC"), ("serum_date_sent_to_npml", "SPEC"),
    ("serum_date_received_npml", "SPEC"), ("serum_specimen_code", "SPEC"),
    ("dbs_date_collected", "SPEC"), ("dbs_date_sent_to_npml", "SPEC"),
    ("dbs_date_received_npml", "SPEC"), ("dbs_specimen_code", "SPEC"),
    ("urine_date_collected", "SPEC"), ("urine_date_sent_to_npml", "SPEC"),
    ("urine_date_received_npml", "SPEC"), ("urine_specimen_code", "SPEC"),
    ("np_swab_date_collected", "SPEC"), ("np_swab_date_sent_to_npml", "SPEC"),
    ("np_swab_date_received_npml", "SPEC"), ("np_swab_specimen_code", "SPEC"),

    ("mt_lab_signature_date", "SIGN"), ("case_investigated_by", "SIGN"),
    ("case_investigated_by_designation", "SIGN"), ("case_investigated_by_date", "SIGN"),
    ("report_sent_by", "SIGN"), ("report_sent_by_designation", "SIGN"),
    ("report_sent_by_date", "SIGN"),
]

GROUP_COLORS = {
    "ID": "1F4E78", "BG": "2E75B6", "PID": "548235", "CLIN": "BF8F00",
    "ACLIN": "BF8F00", "VAX": "833C0C", "TRAV": "7030A0", "SPEC": "C00000", "SIGN": "404040",
}

# ---------------------------------------------------------------------------
# 2. Source -> CIF_Data column mapping (from Source_CIF_file.xlsx)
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
SEX_COL = "AR"
AGE_YEARS_COL = "AO"
AGE_MONTHS_COL = "AP"
NATIONALITY_COL = "AT"
SYMPTOMS_COL = "CC"
VACCINATION_VERIFIED_COL = "BO"  # e.g. "[Vaccination card seen]" or "[None]"
TOTAL_DOSES_COL = "BP"  # word, e.g. "Two", "Unknown", or blank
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


def format_nationality(raw):
    raw = clean(raw)
    return NATIONALITY_MAP.get(raw.lower(), raw)


def clean(val):
    return "" if val is None else str(val).strip()


def word_to_number(raw):
    """'Two' -> '2'; 'Unknown' or blank -> ''."""
    raw = clean(raw).lower()
    if not raw:
        return ""
    if raw in WORD_TO_NUM:
        return str(WORD_TO_NUM[raw])
    try:
        return str(int(float(raw)))
    except ValueError:
        return ""  # e.g. "Unknown"


def card_confirmed(verified_raw):
    """True if the bracketed verification list mentions a card being seen."""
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
    if not raw:
        return set()
    inner = str(raw).strip().strip("[]")
    return {t.strip().lower() for t in inner.split("|") if t.strip() and t.strip().lower() != "none"}


def read_source_rows(source_path: Path):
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
        if all(ws.cell(row=r, column=c).value in (None, "") for c in range(1, ws.max_column + 1)):
            continue
        row_dict = {col: clean(ws.cell(row=r, column=idx).value) for col, idx in direct_idx.items()}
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


# ---------------------------------------------------------------------------
# 3. Build the workbook
# ---------------------------------------------------------------------------

def build_workbook(rows_out):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "CIF_Data"

    header_font = Font(name=FONT_NAME, size=10, bold=True, color="FFFFFF")
    thin = Side(style="thin", color="BFBFBF")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    for idx, (name, group) in enumerate(COLUMNS, start=1):
        cell = ws.cell(row=1, column=idx, value=name)
        cell.font = header_font
        cell.fill = PatternFill("solid", fgColor=GROUP_COLORS[group])
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = border
        ws.column_dimensions[get_column_letter(idx)].width = 24
    ws.row_dimensions[1].height = 32
    ws.freeze_panes = "A2"
    ws.sheet_view.showGridLines = False

    n_cols = len(COLUMNS)
    col_index_by_name = {name: i + 1 for i, (name, _g) in enumerate(COLUMNS)}

    plain_font = Font(name=FONT_NAME, size=10)
    for r, row_dict in enumerate(rows_out, start=2):
        for col_name, value in row_dict.items():
            if col_name in col_index_by_name:
                c = ws.cell(row=r, column=col_index_by_name[col_name], value=value)
                c.font = plain_font
                c.border = border

    # Data validations (dropdowns), rows 2-1000
    def add_dv(formula, col_names):
        dv = DataValidation(type="list", formula1=formula, allow_blank=True, showDropDown=False)
        dv.error = "Please choose a value from the dropdown list."
        dv.errorTitle = "Invalid entry"
        ws.add_data_validation(dv)
        for name in col_names:
            col_letter = get_column_letter(col_index_by_name[name])
            dv.add(f"{col_letter}2:{col_letter}1000")

    yes_no_cols = [
        "is_index_case", "fever", "generalized_maculopapular_rash", "cough", "coryza",
        "conjunctivitis", "joint_pain", "lymph_node_swelling", "lymph_suboccipital",
        "lymph_post_auricular", "lymph_cervical",
    ]
    add_dv('"Yes,No"', yes_no_cols)
    add_dv('"Yes,No,Unknown"', ["pregnant", "travel_outside_area"])
    add_dv('"M,F"', ["sex"])

    # Field_Guide sheet
    guide = wb.create_sheet("Field_Guide")
    guide_headers = ["Column name", "Source", "Notes"]
    for i, h in enumerate(guide_headers, start=1):
        c = guide.cell(row=1, column=i, value=h)
        c.font = Font(name=FONT_NAME, size=11, bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="1F4E78")

    guide_rows = []
    for name, _g in COLUMNS:
        if name in DIRECT_MAP:
            src = f"Source column {DIRECT_MAP[name]}"
        elif name == "sex":
            src = f"Source column {SEX_COL} (Male/Female -> M/F)"
        elif name == "age":
            src = f"Combined from source columns {AGE_YEARS_COL} (years) + {AGE_MONTHS_COL} (months)"
        elif name == "nationality":
            src = f"Source column {NATIONALITY_COL} ('Forcibly-Displaced Myanmar National' -> 'FDMN')"
        elif name in ("mr_doses_by_card", "mr_doses_by_history"):
            src = (f"Derived from {VACCINATION_VERIFIED_COL} (verification method) + "
                   f"{TOTAL_DOSES_COL} (total doses, word->number); By Card only if "
                   "'Vaccination card seen' is listed, else By History")
        elif name in SYMPTOM_FLAGS.values():
            keyword = [k for k, v in SYMPTOM_FLAGS.items() if v == name][0]
            src = f"Derived from source column {SYMPTOMS_COL} (Yes if '{keyword}' listed)"
        else:
            src = "(not mapped — fill in manually)"
        guide_rows.append((name, src, ""))

    for r, row in enumerate(guide_rows, start=2):
        for c_idx, val in enumerate(row, start=1):
            cell = guide.cell(row=r, column=c_idx, value=val)
            cell.font = Font(name=FONT_NAME, size=10)
            cell.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
    guide.column_dimensions["A"].width = 34
    guide.column_dimensions["B"].width = 55
    guide.column_dimensions["C"].width = 30
    guide.freeze_panes = "A2"
    guide.sheet_view.showGridLines = False

    return wb


def main():
    parser = argparse.ArgumentParser(description="Build a complete CIF_Data_Template.xlsx directly from the source export.")
    parser.add_argument("--source", default="Source_CIF_file.xlsx")
    parser.add_argument("--output", default="CIF_Data_Template.xlsx")
    args = parser.parse_args()

    source_path = Path(args.source)
    output_path = Path(args.output)
    if not source_path.exists():
        sys.exit(f"ERROR: Source file not found: {source_path}")

    rows_out = read_source_rows(source_path)
    wb = build_workbook(rows_out)
    wb.save(output_path)

    print(f"Built '{output_path}' with {len(rows_out)} row(s) from '{source_path}'.")
    print(
        "\nNote: case_id_district_code, case_id_upz_mun_code, case_id_onset_year, "
        "case_id_case_number, and outbreak_id_* are NOT mapped from the source — "
        "fill those in by hand before generating PDFs (generate_cif_overlay.py "
        "skips any row missing them)."
    )


if __name__ == "__main__":
    main()
