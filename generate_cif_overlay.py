#!/usr/bin/env python3
"""
generate_cif_overlay.py
========================
Generates filled CIF PDFs by drawing each answer directly on top of the
original scanned CIF form image — guaranteeing a visual match, since the
form itself IS the background.

Needs only: pip install pandas openpyxl reportlab pypdf
No Word, no LibreOffice, no COM automation — pure Python.
"""

import argparse
import sys
from pathlib import Path

import pandas as pd
from reportlab.pdfgen import canvas
from reportlab.lib.utils import ImageReader
from pypdf import PdfReader, PdfWriter
import io

# ---------------------------------------------------------------------------
# Background image + coordinate system
# ---------------------------------------------------------------------------
BG_IMAGE = "cif_background.png"     # the original scanned form
IMG_W, IMG_H = 648, 889             # background image pixel size
PAGE_W = 595.27                     # A4 width in points
SCALE = PAGE_W / IMG_W
PAGE_H = IMG_H * SCALE

FONT = "Helvetica-Bold"
FONT_SIZE = 7.6
TEXT_COLOR = (0, 0, 0.65)  # blue

def pt(x_px, y_px_top):
    """Convert (x, y-from-top) in background image pixels to PDF points (y-from-bottom)."""
    return x_px * SCALE, PAGE_H - y_px_top * SCALE


# ---------------------------------------------------------------------------
# Field coordinate map — (image-pixel x, y) for where each answer is drawn.
# y is the text BASELINE, measured down from the top of the image, in the
# original 648x889 scan.
# ---------------------------------------------------------------------------

TEXT_FIELDS = {
    # Outbreak ID line
    "outbreak_id_district_code": (265, 77),
    "outbreak_id_upz_mun_code": (318, 77),
    "outbreak_id_onset_year": (398, 77),
    "outbreak_number": (458, 77),

    # Background information
    "date_focal_person_notified": (212, 139),
    "name_person_notifying": (456, 137),
    "date_investigation": (152, 156),
    "investigator_designation_address": (384, 155),
    "health_facility_name": (130, 174),
    "date_visit_admission": (398, 172),
    "medical_record_no": (555, 171),

    # Case ID line
    "case_id_district_code": (372, 191),
    "case_id_upz_mun_code": (430, 191),
    "case_id_onset_year": (506, 191),
    "case_id_case_number": (560, 191),

    # Patient identification
    "patient_name": (103, 222),
    "father_guardian_name": (315, 221),
    "contact_number": (502, 219),
    "date_of_birth": (85, 239),
    "age": (196, 239),
    "religion": (326, 239),
    "house_street_address": (494, 238),
    "rural_village": (100, 257),
    "rural_union": (221, 255),
    "rural_upazila": (361, 255),
    "rural_district": (479, 256),
    "urban_mahalla": (108, 274),
    "urban_ward_no": (230, 274),
    "urban_zone": (282, 274),
    "urban_municipality_cc": (381, 274),
    "urban_district": (494, 274),

    # Clinical information
    "date_onset_fever": (444, 314),
    "date_onset_rash": (441, 336),

    # Additional clinical
    "joint_pain_which_joints": (465, 403),
    "pregnant_duration_weeks": (468, 467),

    # Vaccination history (centered in their cells — see CENTERED_FIELDS)

    # Travel history
    "travel_period_from": (500, 649),
    "travel_period_to": (32, 666),
    "travel_place_address": (351, 666),
    "travel_village_mahalla": (102, 683),
    "travel_union_ward": (249, 682),
    "travel_upazila_muni_cc": (410, 683),
    "travel_district": (531, 683),

    # Sign-off
    "mt_lab_signature_date": (535, 830),
    "case_investigated_by": (128, 856),
    "case_investigated_by_designation": (282, 856),
    "case_investigated_by_date": (560, 855),
    "report_sent_by": (100, 873),
    "report_sent_by_designation": (282, 872),
    "report_sent_by_date": (560, 872),
}

# Fields whose value should be horizontally CENTERED on the given x (used for
# small table cells rather than left-aligned running text)
# Fields drawn right-aligned to a fixed x (so longer values grow leftward
# instead of running off the page edge)
RIGHT_ALIGNED_FIELDS = {
    "nationality": (625, 22),
}

CENTERED_FIELDS = {
    "mr_doses_by_card": (173, 551),
    "mr_doses_by_history": (259, 551),
    "mr_doses_sia": (341, 551),
    "mr_date_last_dose": (425, 551),
    "measles_doses_by_card": (173, 566),
    "measles_doses_by_history": (259, 566),
    "measles_doses_sia": (341, 566),
    "measles_date_last_dose": (425, 566),
    "mmr_doses_by_card": (173, 581),
    "mmr_doses_by_history": (259, 581),
    "mmr_doses_sia": (341, 581),
    "mmr_date_last_dose": (425, 581),

    "serum_date_collected": (219, 750),
    "serum_date_sent_to_npml": (324, 750),
    "serum_date_received_npml": (434, 750),
    "serum_specimen_code": (539, 750),
    "dbs_date_collected": (219, 772),
    "dbs_date_sent_to_npml": (324, 772),
    "dbs_date_received_npml": (434, 772),
    "dbs_specimen_code": (539, 772),
    "urine_date_collected": (219, 795),
    "urine_date_sent_to_npml": (324, 795),
    "urine_date_received_npml": (434, 795),
    "urine_specimen_code": (539, 795),
    "np_swab_date_collected": (219, 817),
    "np_swab_date_sent_to_npml": (324, 817),
    "np_swab_date_received_npml": (434, 817),
    "np_swab_specimen_code": (539, 817),
}

# Checkbox / mark fields: tag -> {value: (x_center, y_center)}
# An "X" is drawn at the matching position when row[tag] == value.
CHECKBOX_FIELDS = {
    "is_index_case": {"Yes": (516, 114), "No": (562, 114)},
    "fever": {"Yes": (208, 308), "No": (244, 308)},
    "generalized_maculopapular_rash": {"Yes": (208, 330), "No": (244, 330)},
    "cough": {"Yes": (186, 378), "No": (222, 378)},
    "coryza": {"Yes": (360, 378), "No": (397, 378)},
    "conjunctivitis": {"Yes": (520, 377), "No": (559, 377)},
    "joint_pain": {"Yes": (209, 400), "No": (245, 400)},
    "lymph_node_swelling": {"Yes": (249, 422), "No": (286, 422)},
    "lymph_suboccipital": {"Yes": (134, 443), "No": (171, 443)},
    "lymph_post_auricular": {"Yes": (322, 443), "No": (358, 443)},
    "lymph_cervical": {"Yes": (489, 443), "No": (526, 443)},
    "pregnant": {"Yes": (181, 465), "No": (218, 465), "Unknown": (248, 465)},
    "sex": {"M": (253, 236), "F": (270, 236)},
    "travel_outside_area": {"Yes": (277, 648), "No": (313, 648), "Unknown": (377, 647)},
}

# Fields whose pre-printed blank (e.g. "___/___/___") should be painted over
# with white before the value is drawn, so no stray slash/underscore shows
# through a shorter typed value. (x, y_top, width, height) in image pixels.
WHITEOUT_FIELDS = {
    "date_focal_person_notified": (208, 131, 90, 11),
    "date_investigation": (150, 146, 95, 11),
    "date_visit_admission": (398, 163, 70, 11),
    "travel_period_from": (496, 638, 65, 11),
    "travel_period_to": (28, 655, 105, 11),
}


# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------

def clean_value(value):
    if pd.isna(value):
        return ""
    return str(value).strip()


def format_date(value: str) -> str:
    if not value:
        return value
    parsed = pd.to_datetime(value, errors="coerce", dayfirst=False)
    if pd.isna(parsed):
        return value
    return parsed.strftime("%d/%m/%Y")


DATE_LIKE_FIELDS = {"travel_period_from", "travel_period_to"}


def is_date_field(tag: str) -> bool:
    return "date" in tag.lower() or tag in DATE_LIKE_FIELDS


def build_case_id(row) -> str:
    parts = [
        str(row.get("case_id_district_code", "")).strip(),
        str(row.get("case_id_upz_mun_code", "")).strip(),
        str(row.get("case_id_onset_year", "")).strip(),
        str(row.get("case_id_case_number", "")).strip(),
    ]
    return "-".join(parts)


def _part_key(part: str):
    """Sort key for one Case ID part: numeric when possible, so 3 < 12 and
    '003' == '3'; falls back to text for anything non-numeric."""
    part = str(part).strip()
    try:
        return (0, float(part), "")
    except ValueError:
        return (1, 0.0, part.lower())


def case_id_key(case_id: str):
    """Turn '10-24-2026-3' into a comparable key (district, upazila, year, number)."""
    return tuple(_part_key(p) for p in str(case_id).strip().split("-"))


def row_case_id_key(row):
    return tuple(_part_key(row.get(f, "")) for f in (
        "case_id_district_code", "case_id_upz_mun_code",
        "case_id_onset_year", "case_id_case_number"))


def sanitize_filename(text: str) -> str:
    keep = "-_."
    return "".join(c for c in text if c.isalnum() or c in keep)


def draw_overlay(row) -> bytes:
    """Return PDF bytes for a single transparent overlay page for this row."""
    buf = io.BytesIO()
    c = canvas.Canvas(buf, pagesize=(PAGE_W, PAGE_H))
    c.setFont(FONT, FONT_SIZE)
    c.setFillColorRGB(*TEXT_COLOR)

    for tag, (x, y) in TEXT_FIELDS.items():
        val = clean_value(row.get(tag))
        if not val:
            continue
        if is_date_field(tag):
            val = format_date(val)
        if tag in WHITEOUT_FIELDS:
            wx, wy_top, ww, wh = WHITEOUT_FIELDS[tag]
            rx, ry = pt(wx, wy_top + wh)  # bottom-left corner of the rect in PDF space
            c.setFillColorRGB(1, 1, 1)
            c.rect(rx, ry, ww * SCALE, wh * SCALE, fill=1, stroke=0)
            c.setFillColorRGB(*TEXT_COLOR)
        px, py = pt(x, y)
        c.drawString(px, py, val)

    for tag, (x, y) in CENTERED_FIELDS.items():
        val = clean_value(row.get(tag))
        if not val:
            continue
        if is_date_field(tag):
            val = format_date(val)
        px, py = pt(x, y)
        c.drawCentredString(px, py, val)

    for tag, (x, y) in RIGHT_ALIGNED_FIELDS.items():
        val = clean_value(row.get(tag))
        if not val:
            continue
        px, py = pt(x, y)
        c.drawRightString(px, py, val)

    for tag, options in CHECKBOX_FIELDS.items():
        val = clean_value(row.get(tag))
        if val in options:
            x, y = options[val]
            px, py = pt(x, y)
            c.setFont(FONT, FONT_SIZE + 1)
            c.drawCentredString(px, py, "X")
            c.setFont(FONT, FONT_SIZE)

    c.save()
    buf.seek(0)
    return buf.read()


def render_case(row, bg_path: Path) -> bytes:
    """Merge the overlay for this row onto the background image, return PDF bytes."""
    overlay_pdf = PdfReader(io.BytesIO(draw_overlay(row)))

    # Build a one-page PDF containing just the background image, sized to match.
    bg_buf = io.BytesIO()
    c = canvas.Canvas(bg_buf, pagesize=(PAGE_W, PAGE_H))
    c.drawImage(ImageReader(str(bg_path)), 0, 0, width=PAGE_W, height=PAGE_H)
    c.save()
    bg_buf.seek(0)
    bg_pdf = PdfReader(bg_buf)

    page = bg_pdf.pages[0]
    page.merge_page(overlay_pdf.pages[0])

    writer = PdfWriter()
    writer.add_page(page)
    out_buf = io.BytesIO()
    writer.write(out_buf)
    return out_buf.getvalue()


# ---------------------------------------------------------------------------
# Data loading / selection (same logic as generate_cif.py)
# ---------------------------------------------------------------------------

REQUIRED_FIELDS = [
    "case_id_district_code", "case_id_upz_mun_code", "case_id_onset_year",
    "case_id_case_number", "patient_name", "date_investigation",
]


def missing_required_fields(row) -> list:
    missing = []
    for field in REQUIRED_FIELDS:
        val = row.get(field)
        if pd.isna(val) or str(val).strip() == "":
            missing.append(field)
    return missing


def load_data(excel_path: Path) -> pd.DataFrame:
    if not excel_path.exists():
        sys.exit(f"ERROR: Excel file not found: {excel_path}")
    df = pd.read_excel(excel_path, sheet_name="CIF_Data", dtype=str)
    df.columns = [str(c).strip() for c in df.columns]
    return df


def select_rows(df: pd.DataFrame, args) -> pd.DataFrame:
    if args.case_id:
        mask = df.apply(lambda r: build_case_id(r) == args.case_id, axis=1)
        selected = df[mask]
        if selected.empty:
            sys.exit(f"ERROR: No case found with Case ID '{args.case_id}'.")
        return selected
    if getattr(args, "case_range", None):
        start_id, end_id = args.case_range[0].strip(), args.case_range[1].strip()
        for cid in (start_id, end_id):
            if len(cid.split("-")) != 4:
                sys.exit(f"ERROR: '{cid}' is not a valid Case ID. Use district-upazila-year-number, e.g. 10-24-2026-3")
        lo, hi = case_id_key(start_id), case_id_key(end_id)
        if lo > hi:
            lo, hi = hi, lo
            start_id, end_id = end_id, start_id
        keys = df.apply(row_case_id_key, axis=1)
        mask = keys.apply(lambda k: lo <= k <= hi)
        selected = df[mask]
        if selected.empty:
            sys.exit(f"No cases found with Case ID from {start_id} to {end_id}.")
        # print in Case ID order
        order = sorted(selected.index, key=lambda i: keys[i])
        return selected.loc[order]
    if getattr(args, "date_range", None):
        start, end = pd.to_datetime(args.date_range[0]), pd.to_datetime(args.date_range[1])
        dates = pd.to_datetime(df["date_investigation"], errors="coerce")
        mask = (dates >= start) & (dates <= end)
        selected = df[mask]
        if selected.empty:
            sys.exit(f"No cases found with date_investigation between {args.date_range[0]} and {args.date_range[1]}.")
        return selected
    return df


def generate(args):
    excel_path = Path(args.excel)
    bg_path = Path(args.background)
    out_dir = Path(args.outdir)
    out_dir.mkdir(parents=True, exist_ok=True)

    if not bg_path.exists():
        sys.exit(f"ERROR: Background form image not found: {bg_path}")

    df = load_data(excel_path)
    rows = select_rows(df, args)

    generated = 0
    skipped = []
    for _, row in rows.iterrows():
        missing = missing_required_fields(row)
        if missing:
            skipped.append((row.get("patient_name", "(unnamed)"), f"missing: {', '.join(missing)}"))
            continue
        case_id = build_case_id(row)
        pdf_bytes = render_case(row, bg_path)
        out_path = out_dir / f"CIF_{sanitize_filename(case_id)}.pdf"
        out_path.write_bytes(pdf_bytes)
        print(f"  - {out_path.name}   (Case ID {case_id}, {row.get('patient_name','')})")
        generated += 1

    if skipped:
        print("\nSkipped rows:")
        for label, reason in skipped:
            print(f"  - {label}: {reason}")

    print(f"\nDone. {generated} PDF(s) saved to: {out_dir.resolve()}")


def main():
    parser = argparse.ArgumentParser(description="Generate filled CIF PDFs using the scanned form as background.")
    group = parser.add_mutually_exclusive_group(required=True)
    group.add_argument("--case-id", help="Generate a single case, e.g. --case-id 10-24-2026-003")
    group.add_argument("--all", action="store_true", help="Generate every valid case in the sheet")
    group.add_argument("--case-range", nargs=2, metavar=("FROM_ID", "TO_ID"),
                       help="Generate all cases from one Case ID to another (inclusive), "
                            "e.g. --case-range 10-24-2026-1 10-24-2026-15")
    group.add_argument("--date-range", nargs=2, metavar=("START", "END"))

    parser.add_argument("--excel", default="CIF_Data_Template.xlsx")
    parser.add_argument("--background", default=BG_IMAGE)
    parser.add_argument("--outdir", default="generated_cifs")

    args = parser.parse_args()
    generate(args)


if __name__ == "__main__":
    main()
