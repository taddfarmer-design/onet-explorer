"""
O*NET Web Services Data Puller
================================
Pulls occupational data from the O*NET Web Services API and exports
it to a formatted Excel workbook with separate sheets for:
  - Occupation Overview (job titles & SOC codes)
  - Skills & Abilities
  - Education & Training
  - Wages & Outlook

SETUP:
  pip install requests openpyxl

USAGE:
  1. Fill in your O*NET credentials below (USERNAME / PASSWORD)
  2. Edit SEARCH_KEYWORDS to specify the occupations you want
  3. Run: python onet_data_puller.py
  4. Open onet_occupational_data.xlsx when complete

O*NET API credentials:  https://services.onetcenter.org/developer/
"""

import requests
import sys
import json
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# ─────────────────────────────────────────────
#  CONFIGURATION  ← Edit these before running
# ─────────────────────────────────────────────
USERNAME = "YOUR_ONET_USERNAME"
PASSWORD = "YOUR_ONET_PASSWORD"

# Keywords to search (each produces a separate batch of results)
SEARCH_KEYWORDS = [
    "software developer",
    "registered nurse",
    "data analyst",
    "project manager",
]

MAX_RESULTS_PER_KEYWORD = 5   # Max occupations returned per keyword (1–20)
OUTPUT_FILE = "onet_occupational_data.xlsx"
JSON_FILE   = "data.json"   # Used by the website (index.html)
# ─────────────────────────────────────────────

BASE_URL = "https://services.onetcenter.org/ws"

HEADER_FONT      = Font(name="Arial", bold=True, color="FFFFFF", size=11)
HEADER_FILL      = PatternFill("solid", start_color="1F4E79")
ALT_ROW_FILL     = PatternFill("solid", start_color="D6E4F0")
TITLE_FONT       = Font(name="Arial", bold=True, size=13, color="1F4E79")
SUBHEADER_FONT   = Font(name="Arial", bold=True, size=10)
NORMAL_FONT      = Font(name="Arial", size=10)
THIN_BORDER      = Border(
    left=Side(style="thin", color="BFBFBF"),
    right=Side(style="thin", color="BFBFBF"),
    top=Side(style="thin", color="BFBFBF"),
    bottom=Side(style="thin", color="BFBFBF"),
)


def get(session, path, params=None):
    url = f"{BASE_URL}{path}"
    r = session.get(url, params=params, headers={"Accept": "application/json"})
    if r.status_code == 401:
        print("ERROR: Invalid O*NET credentials. Check USERNAME and PASSWORD.")
        sys.exit(1)
    r.raise_for_status()
    return r.json()


def search_occupations(session, keyword, count):
    data = get(session, "/online/search", params={"keyword": keyword, "end": count})
    return data.get("occupation", [])


def get_occupation_details(session, code):
    return get(session, f"/online/occupations/{code}")


def get_skills(session, code):
    return get(session, f"/online/occupations/{code}/skills")


def get_abilities(session, code):
    return get(session, f"/online/occupations/{code}/abilities")


def get_education(session, code):
    return get(session, f"/online/occupations/{code}/education_training_experience")


def get_wages(session, code):
    try:
        return get(session, f"/online/occupations/{code}/wages")
    except requests.HTTPError:
        return {}


def style_header_row(sheet, row_num, num_cols):
    for col in range(1, num_cols + 1):
        cell = sheet.cell(row=row_num, column=col)
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = THIN_BORDER


def style_data_row(sheet, row_num, num_cols, alternate=False):
    fill = ALT_ROW_FILL if alternate else None
    for col in range(1, num_cols + 1):
        cell = sheet.cell(row=row_num, column=col)
        cell.font = NORMAL_FONT
        cell.alignment = Alignment(vertical="top", wrap_text=True)
        cell.border = THIN_BORDER
        if fill:
            cell.fill = fill


def set_col_widths(sheet, widths):
    for i, w in enumerate(widths, start=1):
        sheet.column_dimensions[get_column_letter(i)].width = w


def add_sheet_title(sheet, title):
    sheet["A1"] = title
    sheet["A1"].font = TITLE_FONT
    sheet["A1"].alignment = Alignment(horizontal="left", vertical="center")
    sheet.row_dimensions[1].height = 24


# ─────────────────────────────────────────────
#  Sheet builders
# ─────────────────────────────────────────────

def build_overview_sheet(sheet, occupations):
    add_sheet_title(sheet, "Occupation Overview — Job Titles & SOC Codes")
    sheet.append([])  # blank spacer row

    headers = ["SOC Code", "Occupation Title", "Description", "Search Keyword"]
    sheet.append(headers)
    style_header_row(sheet, 3, len(headers))
    sheet.row_dimensions[3].height = 20

    for i, occ in enumerate(occupations):
        row = [
            occ.get("code", ""),
            occ.get("title", ""),
            occ.get("description", ""),
            occ.get("_keyword", ""),
        ]
        sheet.append(row)
        style_data_row(sheet, sheet.max_row, len(headers), alternate=(i % 2 == 1))

    set_col_widths(sheet, [14, 38, 80, 20])
    sheet.freeze_panes = "A4"


def build_skills_sheet(sheet, skill_rows, ability_rows):
    add_sheet_title(sheet, "Skills & Abilities")
    sheet.append([])

    # Skills section
    sheet.append(["— SKILLS —"])
    sheet.cell(row=sheet.max_row, column=1).font = SUBHEADER_FONT
    skill_headers = ["SOC Code", "Occupation Title", "Skill", "Category", "Level Score", "Importance Score"]
    sheet.append(skill_headers)
    style_header_row(sheet, sheet.max_row, len(skill_headers))

    for i, row in enumerate(skill_rows):
        sheet.append(row)
        style_data_row(sheet, sheet.max_row, len(skill_headers), alternate=(i % 2 == 1))

    sheet.append([])

    # Abilities section
    sheet.append(["— ABILITIES —"])
    sheet.cell(row=sheet.max_row, column=1).font = SUBHEADER_FONT
    ability_headers = ["SOC Code", "Occupation Title", "Ability", "Category", "Level Score", "Importance Score"]
    sheet.append(ability_headers)
    style_header_row(sheet, sheet.max_row, len(ability_headers))

    for i, row in enumerate(ability_rows):
        sheet.append(row)
        style_data_row(sheet, sheet.max_row, len(ability_headers), alternate=(i % 2 == 1))

    set_col_widths(sheet, [14, 38, 40, 24, 14, 18])
    sheet.freeze_panes = "A2"


def build_education_sheet(sheet, edu_rows):
    add_sheet_title(sheet, "Education & Training Requirements")
    sheet.append([])

    headers = ["SOC Code", "Occupation Title", "Category", "Requirement / Level", "Percentage (%)"]
    sheet.append(headers)
    style_header_row(sheet, 3, len(headers))

    for i, row in enumerate(edu_rows):
        sheet.append(row)
        style_data_row(sheet, sheet.max_row, len(headers), alternate=(i % 2 == 1))

    set_col_widths(sheet, [14, 38, 28, 50, 16])
    sheet.freeze_panes = "A4"


def build_wages_sheet(sheet, wage_rows):
    add_sheet_title(sheet, "Wages & Outlook")
    sheet.append([])

    headers = ["SOC Code", "Occupation Title", "Area", "Period", "Median Wage", "10th Pct", "25th Pct", "75th Pct", "90th Pct"]
    sheet.append(headers)
    style_header_row(sheet, 3, len(headers))

    for i, row in enumerate(wage_rows):
        sheet.append(row)
        style_data_row(sheet, sheet.max_row, len(headers), alternate=(i % 2 == 1))

    set_col_widths(sheet, [14, 38, 30, 12, 14, 12, 12, 12, 12])
    sheet.freeze_panes = "A4"


# ─────────────────────────────────────────────
#  Main
# ─────────────────────────────────────────────

def main():
    if USERNAME == "YOUR_ONET_USERNAME":
        print("ERROR: Please set your O*NET USERNAME and PASSWORD in the script before running.")
        sys.exit(1)

    session = requests.Session()
    session.auth = (USERNAME, PASSWORD)

    print("Connecting to O*NET Web Services...")

    # Deduplicate occupations by SOC code across all keywords
    seen_codes = {}
    ordered_occs = []

    for keyword in SEARCH_KEYWORDS:
        print(f"  Searching: '{keyword}'...")
        results = search_occupations(session, keyword, MAX_RESULTS_PER_KEYWORD)
        for occ in results:
            code = occ.get("code", "")
            if code not in seen_codes:
                seen_codes[code] = True
                occ["_keyword"] = keyword
                ordered_occs.append(occ)

    print(f"\nFound {len(ordered_occs)} unique occupations. Fetching detailed data...\n")

    occupations = []
    skill_rows  = []
    ability_rows = []
    edu_rows    = []
    wage_rows   = []

    for occ in ordered_occs:
        code  = occ.get("code", "")
        title = occ.get("title", "")
        print(f"  [{code}] {title}")

        # Overview details
        details = get_occupation_details(session, code)
        occupations.append({
            "code":        code,
            "title":       title,
            "description": details.get("description", ""),
            "_keyword":    occ.get("_keyword", ""),
        })

        # Skills
        skills_data = get_skills(session, code)
        for element in skills_data.get("element", []):
            skill_rows.append([
                code,
                title,
                element.get("name", ""),
                element.get("category", {}).get("title", "") if isinstance(element.get("category"), dict) else "",
                element.get("score", {}).get("level", {}).get("value", "") if isinstance(element.get("score"), dict) else "",
                element.get("score", {}).get("importance", {}).get("value", "") if isinstance(element.get("score"), dict) else "",
            ])

        # Abilities
        abilities_data = get_abilities(session, code)
        for element in abilities_data.get("element", []):
            ability_rows.append([
                code,
                title,
                element.get("name", ""),
                element.get("category", {}).get("title", "") if isinstance(element.get("category"), dict) else "",
                element.get("score", {}).get("level", {}).get("value", "") if isinstance(element.get("score"), dict) else "",
                element.get("score", {}).get("importance", {}).get("value", "") if isinstance(element.get("score"), dict) else "",
            ])

        # Education
        edu_data = get_education(session, code)
        for category in ["education", "training", "experience"]:
            section = edu_data.get(category, {})
            cat_label = category.capitalize()
            for entry in section.get("level", []):
                edu_rows.append([
                    code,
                    title,
                    cat_label,
                    entry.get("name", ""),
                    entry.get("score", {}).get("value", "") if isinstance(entry.get("score"), dict) else "",
                ])

        # Wages
        wages_data = get_wages(session, code)
        for area in wages_data.get("area", []):
            area_name = area.get("title", "National")
            for wage in area.get("wage", []):
                wage_rows.append([
                    code,
                    title,
                    area_name,
                    wage.get("period", {}).get("name", "") if isinstance(wage.get("period"), dict) else "",
                    wage.get("median", ""),
                    wage.get("pct10", ""),
                    wage.get("pct25", ""),
                    wage.get("pct75", ""),
                    wage.get("pct90", ""),
                ])

    # Build workbook
    print("\nBuilding Excel workbook...")
    wb = Workbook()

    ws_overview = wb.active
    ws_overview.title = "Overview"
    build_overview_sheet(ws_overview, occupations)

    ws_skills = wb.create_sheet("Skills & Abilities")
    build_skills_sheet(ws_skills, skill_rows, ability_rows)

    ws_edu = wb.create_sheet("Education & Training")
    build_education_sheet(ws_edu, edu_rows)

    ws_wages = wb.create_sheet("Wages & Outlook")
    build_wages_sheet(ws_wages, wage_rows)

    wb.save(OUTPUT_FILE)

    # Build structured JSON for the website
    print("Building data.json for website...")
    json_data = []
    for occ in occupations:
        code  = occ["code"]
        title = occ["title"]

        entry = {
            "code":        code,
            "title":       title,
            "description": occ["description"],
            "keyword":     occ["_keyword"],
            "skills":      [{"name": r[2], "category": r[3], "level": r[4], "importance": r[5]}
                            for r in skill_rows if r[0] == code],
            "abilities":   [{"name": r[2], "category": r[3], "level": r[4], "importance": r[5]}
                            for r in ability_rows if r[0] == code],
            "education":   [{"category": r[2], "requirement": r[3], "pct": r[4]}
                            for r in edu_rows if r[0] == code],
            "wages":       [{"area": r[2], "period": r[3], "median": r[4],
                             "pct10": r[5], "pct25": r[6], "pct75": r[7], "pct90": r[8]}
                            for r in wage_rows if r[0] == code],
        }
        json_data.append(entry)

    with open(JSON_FILE, "w", encoding="utf-8") as f:
        json.dump(json_data, f, indent=2)

    print(f"\nDone!")
    print(f"  Excel file  : {OUTPUT_FILE}")
    print(f"  Website data: {JSON_FILE}")
    print(f"  Occupations : {len(occupations)}")
    print(f"  Skill rows  : {len(skill_rows)}")
    print(f"  Ability rows: {len(ability_rows)}")
    print(f"  Edu rows    : {len(edu_rows)}")
    print(f"  Wage rows   : {len(wage_rows)}")


if __name__ == "__main__":
    main()
