#!/usr/bin/env python3
"""
Build Job_Search_Tracker_Master.xlsx — a production-ready, Google-Sheets-compatible
Job Search Tracker workbook with 9 tabs, pre-populated formulas (rows 2..500),
cross-sheet data validations, conditional formatting, freeze panes, and sample data.

Usage:
    python build_job_tracker.py
    python build_job_tracker.py --blank
    python build_job_tracker.py --blank --output Job_Search_Tracker_Blank.xlsx
"""

from __future__ import annotations

import argparse
from datetime import date, timedelta
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.formatting.rule import CellIsRule, FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.worksheet import Worksheet


MAX_DATA_ROW = 500

# ---------------------------------------------------------------------------
# Color Palette & Shared Styles (Clean, high-contrast, Google-Sheets-safe)
# ---------------------------------------------------------------------------
FONT_FAMILY = "Arial"

HEADER_FILL = PatternFill("solid", fgColor="1E293B")
HEADER_FONT = Font(name=FONT_FAMILY, size=10, bold=True, color="FFFFFF")

SUBHEADER_FILL = PatternFill("solid", fgColor="334155")
SUBHEADER_FONT = Font(name=FONT_FAMILY, size=10, bold=True, color="FFFFFF")

TITLE_FILL = PatternFill("solid", fgColor="0F172A")
TITLE_FONT = Font(name=FONT_FAMILY, size=15, bold=True, color="FFFFFF")
SUBTITLE_FONT = Font(name=FONT_FAMILY, size=10, italic=True, color="CBD5E1")

SECTION_FILL = PatternFill("solid", fgColor="E2E8F0")
SECTION_FONT = Font(name=FONT_FAMILY, size=11, bold=True, color="0F172A")

FORMULA_FILL = PatternFill("solid", fgColor="F8FAFC")
CARD_FILL = PatternFill("solid", fgColor="F8FAFC")
WHITE_FILL = PatternFill("solid", fgColor="FFFFFF")

BODY_FONT = Font(name=FONT_FAMILY, size=10, color="0F172A")
BOLD_BODY_FONT = Font(name=FONT_FAMILY, size=10, bold=True, color="0F172A")
MUTED_FONT = Font(name=FONT_FAMILY, size=10, color="475569")
KPI_VALUE_FONT = Font(name=FONT_FAMILY, size=14, bold=True, color="0F172A")

THIN_BORDER_SIDE = Side(border_style="thin", color="CBD5E1")
GRID_BORDER = Border(
    left=THIN_BORDER_SIDE,
    right=THIN_BORDER_SIDE,
    top=THIN_BORDER_SIDE,
    bottom=THIN_BORDER_SIDE,
)
CARD_BORDER = Border(
    left=Side(border_style="thin", color="94A3B8"),
    right=Side(border_style="thin", color="94A3B8"),
    top=Side(border_style="thin", color="94A3B8"),
    bottom=Side(border_style="thin", color="94A3B8"),
)

# Conditional formatting styles
CF_GREEN_FILL = PatternFill("solid", fgColor="DCFCE7")
CF_GREEN_FONT = Font(name=FONT_FAMILY, size=10, bold=True, color="166534")

CF_BLUE_FILL = PatternFill("solid", fgColor="DBEAFE")
CF_BLUE_FONT = Font(name=FONT_FAMILY, size=10, bold=True, color="1E40AF")

CF_YELLOW_FILL = PatternFill("solid", fgColor="FEF3C7")
CF_YELLOW_FONT = Font(name=FONT_FAMILY, size=10, bold=True, color="92400E")

CF_ORANGE_FILL = PatternFill("solid", fgColor="FFEDD5")
CF_ORANGE_FONT = Font(name=FONT_FAMILY, size=10, bold=True, color="9A3412")

CF_RED_FILL = PatternFill("solid", fgColor="FEE2E2")
CF_RED_FONT = Font(name=FONT_FAMILY, size=10, bold=True, color="991B1B")

CF_GRAY_FILL = PatternFill("solid", fgColor="F1F5F9")
CF_GRAY_FONT = Font(name=FONT_FAMILY, size=10, color="475569")


# ---------------------------------------------------------------------------
# Schema & Config Definitions
# ---------------------------------------------------------------------------
CONFIG_LISTS_DATA: dict[str, list[str]] = {
    "Stage_Reached": [
        "Lead",
        "Applied",
        "Screening",
        "OA/Assessment",
        "Technical",
        "Hiring Manager",
        "Final",
        "Offer",
    ],
    "Outcome_Status": [
        "Active",
        "Rejected",
        "Ghosted (Assumed)",
        "Withdrawn",
        "On Hold",
        "Accepted",
    ],
    "Rejection_Or_Withdrawal_Reason": [
        "N/A",
        "Resume Screen",
        "OA Cutoff",
        "Technical Gap",
        "System Design Gap",
        "Role Frozen",
        "Comp Mismatch",
        "Culture Red Flag",
        "Accepted Other Offer",
        "Location/Timezone",
        "No Feedback",
    ],
    "Source_Channel": [
        "Referral",
        "LinkedIn",
        "Company Career Page",
        "Cold Email",
        "Recruiter Inbound",
        "Staffing Agency",
    ],
    "Portal_Platform": [
        "Workday",
        "Greenhouse",
        "Lever",
        "Ashby",
        "iCIMS",
        "SmartRecruiters",
        "Taleo",
        "Company Direct",
        "Other",
    ],
    "Referral_Status": [
        "N/A",
        "Requested",
        "Confirmed",
        "Submitted",
        "No Response",
    ],
    "Work_Mode": [
        "Remote",
        "Hybrid",
        "On-Site",
        "Flexible",
    ],
    "Seniority_Level": [
        "Intern",
        "Entry / New Grad",
        "Mid-Level",
        "Senior",
        "Staff",
        "Principal",
        "Lead / Manager",
    ],
    "Role_Type": [
        "Recruiter",
        "Hiring Manager",
        "Referrer",
        "Interviewer",
        "Agency Recruiter",
    ],
    "Warmth_Level": [
        "Cold",
        "Warm",
        "Strong",
    ],
    "Round_Type": [
        "Recruiter Screen",
        "Online Assessment",
        "Take-Home",
        "Coding",
        "System Design",
        "Domain/ML",
        "Behavioral",
        "Panel",
        "Hiring Manager",
        "Final",
    ],
    "Round_Status": [
        "Scheduled",
        "Completed",
        "Rescheduled",
        "Cancelled",
        "No-Show",
    ],
    "Round_Outcome": [
        "Pending",
        "Passed",
        "Failed",
        "Withdrawn",
    ],
    "Yes_No": [
        "Yes",
        "No",
    ],
    "Offer_Status": [
        "Pending",
        "Negotiating",
        "Accepted",
        "Declined",
        "Expired",
    ],
    "Event_Type": [
        "STAGE_CHANGE",
        "OUTCOME_CHANGE",
        "ROLE_PIVOT",
        "EMAIL_INBOUND",
        "EMAIL_OUTBOUND",
        "FOLLOW_UP",
        "NOTE",
    ],
    "Log_Source": [
        "Manual",
        "Auto_onEdit",
        "Gmail_Bridge",
    ],
    "Review_Status": [
        "Pending Review",
        "Approved",
        "Dismissed",
        "Auto-Logged",
    ],
    "Direction": [
        "Inbound",
        "Outbound",
    ],
    "Match_Method": [
        "Thread_ID",
        "Contact_Email",
        "Company_Domain",
        "Unmatched",
        "Ambiguous_Multi_Role",
    ],
    "Detected_Event_Type": [
        "APPLICATION_CONFIRMED",
        "ASSESSMENT_INVITE",
        "INTERVIEW_INVITE",
        "INTERVIEW_RESCHEDULED",
        "INTERVIEW_CANCELLED",
        "REJECTION",
        "OFFER",
        "FOLLOW_UP_NEEDED",
        "RECRUITER_OUTREACH",
        "NOISE",
    ],
    "Currency": [
        "USD",
        "EUR",
        "GBP",
        "CAD",
        "INR",
    ],
    "Priority_Score": [
        "1",
        "2",
        "3",
        "4",
        "5",
    ],
}

SETTINGS_ROWS: list[tuple[str, Any]] = [
    ("Ghosting_Threshold_Days", 21),
    ("Default_Cooldown_Months", 6),
    ("Gmail_Sync_Label", "JobSearch"),
    ("Gmail_Lookback_Days", 7),
]

ATS_DOMAINS_ALLOWLIST: list[str] = [
    "greenhouse.io",
    "lever.co",
    "myworkday.com",
    "ashbyhq.com",
    "smartrecruiters.com",
    "icims.com",
    "hackerrank.com",
    "codility.com",
]

NOISE_BLOCKLIST_KEYWORDS: list[str] = [
    "jobs for you",
    "new jobs matching",
    "job alert",
    "daily digest",
    "recommended jobs",
    "unsubscribe",
]

SAMPLE_RESUME_VERSIONS: list[tuple[str, str, str, str]] = [
    (
        "RES-SWE-Backend-v3",
        "Backend / Distributed Systems",
        "https://drive.google.com/file/d/example-backend-v3",
        "Emphasized high-throughput payments, Go/Java microservices, p99 latency wins",
    ),
    (
        "RES-Platform-Infra-v1",
        "Platform / Developer Infrastructure",
        "https://drive.google.com/file/d/example-platform-v1",
        "Highlighted CI/CD tooling, Kubernetes orchestration, observability pipelines",
    ),
    (
        "RES-FullStack-v2",
        "Full-Stack / AI Product",
        "https://drive.google.com/file/d/example-fullstack-v2",
        "Added LLM workflow integration, TypeScript/React UI metrics, end-to-end delivery",
    ),
    (
        "RES-ML-Systems-v1",
        "ML Infrastructure / Data",
        "https://drive.google.com/file/d/example-ml-v1",
        "Focused on Spark/Ray feature stores, model serving, GPU cluster efficiency",
    ),
]


# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------
def style_header_row(ws: Worksheet, headers: list[str], widths: list[int]) -> None:
    """Write and style row 1 headers, freeze panes, and set column widths."""
    ws.row_dimensions[1].height = 28
    for idx, (header, width) in enumerate(zip(headers, widths), start=1):
        cell = ws.cell(row=1, column=idx, value=header)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        cell.border = GRID_BORDER
        ws.column_dimensions[get_column_letter(idx)].width = width
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(headers))}{MAX_DATA_ROW}"


def apply_data_row_formatting(
    ws: Worksheet,
    num_cols: int,
    formula_cols: set[int] | None = None,
    date_cols: set[int] | None = None,
    int_cols: set[int] | None = None,
    currency_cols: set[int] | None = None,
    float_cols: set[int] | None = None,
) -> None:
    """Apply consistent formatting across rows 2..MAX_DATA_ROW."""
    formula_cols = formula_cols or set()
    date_cols = date_cols or set()
    int_cols = int_cols or set()
    currency_cols = currency_cols or set()
    float_cols = float_cols or set()

    for r in range(2, MAX_DATA_ROW + 1):
        for c in range(1, num_cols + 1):
            cell = ws.cell(row=r, column=c)
            cell.font = BODY_FONT
            cell.alignment = Alignment(vertical="center", wrap_text=False)
            if c in formula_cols:
                cell.fill = FORMULA_FILL
            if c in date_cols:
                cell.number_format = "yyyy-mm-dd"
            elif c in currency_cols:
                cell.number_format = "#,##0"
            elif c in int_cols:
                cell.number_format = "0"
            elif c in float_cols:
                cell.number_format = "0.00"


def add_dropdown(
    ws: Worksheet,
    col_letter: str,
    formula1: str,
    start_row: int = 2,
    end_row: int = MAX_DATA_ROW,
) -> None:
    """Attach a Google-Sheets-compatible list DataValidation to a column range."""
    dv = DataValidation(type="list", formula1=formula1, allow_blank=True)
    dv.showErrorMessage = False
    dv.promptTitle = ""
    dv.prompt = ""
    ws.add_data_validation(dv)
    dv.add(f"{col_letter}{start_row}:{col_letter}{end_row}")


def add_eq_cf(
    ws: Worksheet,
    cell_range: str,
    value: str,
    fill: PatternFill,
    font: Font,
) -> None:
    """Add an exact-match conditional formatting rule."""
    rule = CellIsRule(
        operator="equal",
        formula=[f'"{value}"'],
        stopIfTrue=True,
        fill=fill,
        font=font,
    )
    ws.conditional_formatting.add(cell_range, rule)


# ---------------------------------------------------------------------------
# Sheet Builders
# ---------------------------------------------------------------------------
def build_config_lists(wb: openpyxl.Workbook, blank: bool) -> dict[str, str]:
    """Build Config_Lists tab and return exact formula1 ranges for dropdowns."""
    ws = wb.create_sheet(title="Config_Lists")
    ws.views.sheetView[0].showGridLines = True

    dropdown_ranges: dict[str, str] = {}
    col_idx = 1

    # Enum dropdown columns (A..W)
    for name, values in CONFIG_LISTS_DATA.items():
        col_letter = get_column_letter(col_idx)
        header_cell = ws.cell(row=1, column=col_idx, value=name)
        header_cell.fill = HEADER_FILL
        header_cell.font = HEADER_FONT
        header_cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        header_cell.border = GRID_BORDER

        for r_offset, val in enumerate(values, start=2):
            c = ws.cell(row=r_offset, column=col_idx, value=val)
            c.font = BODY_FONT
            c.border = GRID_BORDER

        end_row = 1 + len(values)
        dropdown_ranges[name] = f"=Config_Lists!${col_letter}$2:${col_letter}${end_row}"
        ws.column_dimensions[col_letter].width = max(len(name) + 4, max(len(str(v)) for v in values) + 4, 16)
        col_idx += 1

    # Spacer Col X (24)
    ws.column_dimensions[get_column_letter(col_idx)].width = 3
    col_idx += 1

    # Settings block: Col Y (25) = Setting_Key, Col Z (26) = Setting_Value
    settings_key_col = col_idx
    settings_val_col = col_idx + 1
    for c_i, title, width in (
        (settings_key_col, "Setting_Key", 26),
        (settings_val_col, "Setting_Value", 18),
    ):
        cell = ws.cell(row=1, column=c_i, value=title)
        cell.fill = SUBHEADER_FILL
        cell.font = SUBHEADER_FONT
        cell.alignment = Alignment(horizontal="left", vertical="center")
        cell.border = GRID_BORDER
        ws.column_dimensions[get_column_letter(c_i)].width = width

    for r_offset, (k, v) in enumerate(SETTINGS_ROWS, start=2):
        kc = ws.cell(row=r_offset, column=settings_key_col, value=k)
        kc.font = BOLD_BODY_FONT
        kc.fill = FORMULA_FILL
        kc.border = GRID_BORDER
        vc = ws.cell(row=r_offset, column=settings_val_col, value=v)
        vc.font = BODY_FONT
        vc.border = GRID_BORDER

    col_idx += 2

    # Spacer Col AA (27)
    ws.column_dimensions[get_column_letter(col_idx)].width = 3
    col_idx += 1

    # Col AB (28): ATS_Domains_Allowlist, Col AC (29): Noise_Blocklist_Keywords
    for title, items, width in (
        ("ATS_Domains_Allowlist", ATS_DOMAINS_ALLOWLIST, 24),
        ("Noise_Blocklist_Keywords", NOISE_BLOCKLIST_KEYWORDS, 26),
    ):
        cell = ws.cell(row=1, column=col_idx, value=title)
        cell.fill = SUBHEADER_FILL
        cell.font = SUBHEADER_FONT
        cell.alignment = Alignment(horizontal="left", vertical="center")
        cell.border = GRID_BORDER
        ws.column_dimensions[get_column_letter(col_idx)].width = width
        for r_offset, item in enumerate(items, start=2):
            ic = ws.cell(row=r_offset, column=col_idx, value=item)
            ic.font = BODY_FONT
            ic.border = GRID_BORDER
        col_idx += 1

    # Spacer Col AD (30)
    ws.column_dimensions[get_column_letter(col_idx)].width = 3
    col_idx += 1

    # Cols AE..AH (31..34): Resume_Versions table
    resume_headers = [
        ("Resume_Version_ID", 24),
        ("Target_Role_Family", 30),
        ("File_Link", 40),
        ("Key_Changes_Notes", 48),
    ]
    resume_start_col = col_idx
    for offset, (title, width) in enumerate(resume_headers):
        c_i = resume_start_col + offset
        cell = ws.cell(row=1, column=c_i, value=title)
        cell.fill = SUBHEADER_FILL
        cell.font = SUBHEADER_FONT
        cell.alignment = Alignment(horizontal="left", vertical="center")
        cell.border = GRID_BORDER
        ws.column_dimensions[get_column_letter(c_i)].width = width

    if not blank:
        for r_offset, row_vals in enumerate(SAMPLE_RESUME_VERSIONS, start=2):
            for offset, val in enumerate(row_vals):
                c = ws.cell(row=r_offset, column=resume_start_col + offset, value=val)
                c.font = BODY_FONT
                c.border = GRID_BORDER

    res_col_letter = get_column_letter(resume_start_col)
    dropdown_ranges["Resume_Version_ID"] = f"=Config_Lists!${res_col_letter}$2:${res_col_letter}$20"

    ws.row_dimensions[1].height = 28
    ws.freeze_panes = "A2"
    return dropdown_ranges


def build_companies(wb: openpyxl.Workbook, blank: bool) -> None:
    """Build Companies tab (A..O)."""
    ws = wb.create_sheet(title="Companies")
    headers = [
        "Company_ID",
        "Company_Name",
        "Primary_Domain",
        "Website",
        "Industry",
        "Company_Stage_Size",
        "HQ_Location",
        "Target_Office",
        "Tech_Stack",
        "Reapply_Cooldown_Months",
        "Culture_Green_Red_Flags",
        "Glassdoor_Blind_Notes",
        "Recent_News_Funding",
        "Total_Applications",
        "Active_Applications",
    ]
    widths = [14, 24, 22, 28, 22, 20, 22, 22, 28, 22, 34, 34, 34, 18, 18]
    style_header_row(ws, headers, widths)

    for r in range(2, MAX_DATA_ROW + 1):
        ws.cell(row=r, column=14, value=f'=IF(A{r}="", "", COUNTIF(Applications!$B$2:$B$500, A{r}))')
        ws.cell(
            row=r,
            column=15,
            value=f'=IF(A{r}="", "", COUNTIFS(Applications!$B$2:$B$500, A{r}, Applications!$Z$2:$Z$500, "Active"))',
        )

    apply_data_row_formatting(ws, len(headers), formula_cols={14, 15}, int_cols={10, 14, 15})

    if not blank:
        rows = [
            [
                "COMP-001",
                "Stripe",
                "stripe.com",
                "https://stripe.com",
                "Fintech / Payments",
                "Late-Stage / 8,000+",
                "South San Francisco, CA",
                "Remote / Seattle",
                "Ruby, Go, Java, React, AWS",
                6,
                "Green: high engineering rigor, clear writing culture. Watch: intense on-call in core billing.",
                "4.1/5 Glassdoor; strong comp & solid internal mobility",
                "Expanded global billing & stablecoin settlement platform",
            ],
            [
                "COMP-002",
                "Databricks",
                "databricks.com",
                "https://databricks.com",
                "Data & AI Infrastructure",
                "Pre-IPO / 7,000+",
                "San Francisco, CA",
                "San Francisco (Hybrid)",
                "Scala, Python, Spark, C++, Kubernetes",
                6,
                "Green: deep systems problems. Watch: fast-paced growth orgs",
                "4.3/5 Glassdoor; technical bar heavy on distributed systems",
                "Series J $10B raise; investing heavily in AI query engines",
            ],
            [
                "COMP-003",
                "Vanguard Stealth AI",
                "vanguard-stealth.io",
                "https://vanguard-stealth.io",
                "AI Developer Tools",
                "Series B / 120",
                "New York, NY",
                "New York (Hybrid)",
                "Python, Rust, TypeScript, Postgres",
                3,
                "Green: founding-adjacent ownership, direct CEO demo days",
                "Small team; strong ex-FAANG founding engineers",
                "Raised $45M Series B led by Benchmark",
            ],
        ]
        for r_idx, row in enumerate(rows, start=2):
            for c_idx, val in enumerate(row, start=1):
                ws.cell(row=r_idx, column=c_idx, value=val)


def build_applications(
    wb: openpyxl.Workbook,
    dropdowns: dict[str, str],
    blank: bool,
    today: date,
) -> None:
    """Build Applications core pipeline tab (A..AQ)."""
    ws = wb.create_sheet(title="Applications")
    headers = [
        "App_ID",                         # A (1)
        "Company_ID",                     # B (2)
        "Company_Name",                   # C (3) - Formula
        "Recruiting_Agency",              # D (4)
        "Attempt_Number",                 # E (5)
        "Previous_App_ID",                # F (6)
        "Applied_Role",                   # G (7)
        "Current_Role",                   # H (8)
        "Seniority_Level",                # I (9)
        "Department_Team",                # J (10)
        "Work_Mode",                      # K (11)
        "Location",                       # L (12)
        "Company_Timezone",               # M (13)
        "Job_URL",                        # N (14)
        "JD_Snapshot_Link_or_Notes",      # O (15)
        "Portal_Platform",                # P (16)
        "Portal_URL",                     # Q (17)
        "Source_Channel",                 # R (18)
        "Referrer_Contact_ID",            # S (19)
        "Referral_Status",                # T (20)
        "Resume_Version_ID",              # U (21)
        "Cover_Letter_Version",           # V (22)
        "Portfolio_Link",                 # W (23)
        "Custom_QA_Notes",                # X (24)
        "Stage_Reached",                  # Y (25)
        "Outcome_Status",                 # Z (26)
        "Rejection_Or_Withdrawal_Reason", # AA (27)
        "Priority_Score",                 # AB (28)
        "Listed_Comp_Range",              # AC (29)
        "Stated_Salary_Expectation",      # AD (30)
        "Date_Added",                     # AE (31)
        "Date_Applied",                   # AF (32)
        "First_Response_Date",            # AG (33)
        "Last_Activity_Date",             # AH (34)
        "Next_FollowUp_Date",             # AI (35)
        "On_Hold_Recheck_Date",           # AJ (36)
        "Eligible_Reapply_Date",          # AK (37) - Formula
        "Days_To_First_Response",         # AL (38) - Formula
        "Days_Since_Activity",            # AM (39) - Formula
        "Auto_Ghost_Flag",                # AN (40) - Formula
        "Action_Alert",                   # AO (41) - Formula
        "Gmail_Thread_ID",                # AP (42)
        "Gmail_Deep_Link",                # AQ (43)
    ]
    widths = [
        12, 13, 22, 20, 14, 15, 28, 28, 16, 20,
        12, 18, 18, 30, 36, 16, 28, 20, 18, 15,
        22, 18, 24, 30, 16, 18, 26, 14, 18, 22,
        13, 13, 17, 17, 17, 18, 18, 20, 18, 18,
        20, 20, 38,
    ]
    style_header_row(ws, headers, widths)

    # Pre-populate formulas down to row 500
    for r in range(2, MAX_DATA_ROW + 1):
        # C: Company_Name
        ws.cell(
            row=r,
            column=3,
            value=(
                f'=IF(A{r}="", "", IF(B{r}="", "Confidential / TBD", '
                f'IFERROR(INDEX(Companies!$B$2:$B$500, MATCH(B{r}, Companies!$A$2:$A$500, 0)), "Confidential / TBD")))'
            ),
        )
        # AK: Eligible_Reapply_Date
        ws.cell(
            row=r,
            column=37,
            value=(
                f'=IF(A{r}="", "", IF(AND(Z{r}="Rejected", AH{r}<>""), '
                f'AH{r} + IF(IFERROR(INDEX(Companies!$J$2:$J$500, MATCH(B{r}, Companies!$A$2:$A$500, 0)), 0)>0, '
                f'INDEX(Companies!$J$2:$J$500, MATCH(B{r}, Companies!$A$2:$A$500, 0)), Config_Lists!$Z$3) * 30, ""))'
            ),
        )
        # AL: Days_To_First_Response
        ws.cell(
            row=r,
            column=38,
            value=f'=IF(A{r}="", "", IF(AND(AG{r}<>"", AF{r}<>""), AG{r} - AF{r}, ""))',
        )
        # AM: Days_Since_Activity
        ws.cell(
            row=r,
            column=39,
            value=f'=IF(A{r}="", "", IF(AND(Z{r}="Active", AH{r}<>""), TODAY() - AH{r}, ""))',
        )
        # AN: Auto_Ghost_Flag
        ws.cell(
            row=r,
            column=40,
            value=f'=IF(A{r}="", "", IF(AND(Z{r}="Active", AM{r}<>"", AM{r}>=Config_Lists!$Z$2), "LIKELY GHOSTED", ""))',
        )
        # AO: Action_Alert (nested IF for universal GS/Excel compatibility without _xlfn prefixes)
        ws.cell(
            row=r,
            column=41,
            value=(
                f'=IF(A{r}="", "", '
                f'IF(AND(Z{r}="Active", AI{r}<>"", AI{r}<=TODAY()), "OVERDUE FOLLOW-UP", '
                f'IF(AND(Z{r}="On Hold", AJ{r}<>"", AJ{r}<=TODAY()), "RECHECK ON-HOLD", '
                f'IF(AN{r}="LIKELY GHOSTED", "REVIEW GHOSTING", "OK"))))'
            ),
        )

    apply_data_row_formatting(
        ws,
        len(headers),
        formula_cols={3, 37, 38, 39, 40, 41},
        date_cols={31, 32, 33, 34, 35, 36, 37},
        int_cols={5, 28, 38, 39},
    )

    # Dropdown validations
    add_dropdown(ws, "B", "=Companies!$A$2:$A$500")
    add_dropdown(ws, "F", "=Applications!$A$2:$A$500")
    add_dropdown(ws, "I", dropdowns["Seniority_Level"])
    add_dropdown(ws, "K", dropdowns["Work_Mode"])
    add_dropdown(ws, "P", dropdowns["Portal_Platform"])
    add_dropdown(ws, "R", dropdowns["Source_Channel"])
    add_dropdown(ws, "S", "=Contacts!$A$2:$A$500")
    add_dropdown(ws, "T", dropdowns["Referral_Status"])
    add_dropdown(ws, "U", dropdowns["Resume_Version_ID"])
    add_dropdown(ws, "Y", dropdowns["Stage_Reached"])
    add_dropdown(ws, "Z", dropdowns["Outcome_Status"])
    add_dropdown(ws, "AA", dropdowns["Rejection_Or_Withdrawal_Reason"])
    add_dropdown(ws, "AB", dropdowns["Priority_Score"])

    # Conditional formatting
    add_eq_cf(ws, f"Z2:Z{MAX_DATA_ROW}", "Active", CF_BLUE_FILL, CF_BLUE_FONT)
    add_eq_cf(ws, f"Z2:Z{MAX_DATA_ROW}", "Rejected", CF_RED_FILL, CF_RED_FONT)
    add_eq_cf(ws, f"Z2:Z{MAX_DATA_ROW}", "Ghosted (Assumed)", CF_GRAY_FILL, CF_GRAY_FONT)
    add_eq_cf(ws, f"Z2:Z{MAX_DATA_ROW}", "Withdrawn", CF_GRAY_FILL, CF_GRAY_FONT)
    add_eq_cf(ws, f"Z2:Z{MAX_DATA_ROW}", "On Hold", CF_YELLOW_FILL, CF_YELLOW_FONT)
    add_eq_cf(ws, f"Z2:Z{MAX_DATA_ROW}", "Accepted", CF_GREEN_FILL, CF_GREEN_FONT)

    add_eq_cf(ws, f"AN2:AN{MAX_DATA_ROW}", "LIKELY GHOSTED", CF_ORANGE_FILL, CF_ORANGE_FONT)

    add_eq_cf(ws, f"AO2:AO{MAX_DATA_ROW}", "OVERDUE FOLLOW-UP", CF_RED_FILL, CF_RED_FONT)
    add_eq_cf(ws, f"AO2:AO{MAX_DATA_ROW}", "RECHECK ON-HOLD", CF_YELLOW_FILL, CF_YELLOW_FONT)
    add_eq_cf(ws, f"AO2:AO{MAX_DATA_ROW}", "REVIEW GHOSTING", CF_ORANGE_FILL, CF_ORANGE_FONT)
    add_eq_cf(ws, f"AO2:AO{MAX_DATA_ROW}", "OK", CF_GREEN_FILL, CF_GREEN_FONT)

    if not blank:
        sample_apps: list[dict[int, Any]] = [
            # 1) Stripe #1 — Rejected at Technical with cooldown date calculated
            {
                1: "APP-001",
                2: "COMP-001",
                4: "",
                5: 1,
                6: "",
                7: "Senior Backend Engineer, Billing",
                8: "Senior Backend Engineer, Billing",
                9: "Senior",
                10: "Billing & Ledger",
                11: "Remote",
                12: "Seattle, WA (Remote)",
                13: "America/Los_Angeles",
                14: "https://stripe.com/jobs/listing/senior-backend-billing",
                15: "Archived JD: Distributed idempotency, Go/Java ledger services, 5+ yrs payments",
                16: "Greenhouse",
                17: "https://boards.greenhouse.io/stripe/jobs/1001",
                18: "Referral",
                19: "CON-002",
                20: "Submitted",
                21: "RES-SWE-Backend-v3",
                22: "CL-Stripe-v1",
                23: "https://github.com/example/ledger-sim",
                24: "Referred by Devon; focused on ledger consistency",
                25: "Technical",
                26: "Rejected",
                27: "System Design Gap",
                28: 5,
                29: "$195k - $235k",
                30: "$220k base",
                31: today - timedelta(days=65),
                32: today - timedelta(days=63),
                33: today - timedelta(days=56),
                34: today - timedelta(days=35),
                35: "",
                36: "",
                42: "194a8b12c3d4e501",
                43: "https://mail.google.com/mail/u/0/#all/194a8b12c3d4e501",
            },
            # 2) Stripe #2 — Active for different team after mid-process role pivot
            {
                1: "APP-002",
                2: "COMP-001",
                4: "",
                5: 2,
                6: "APP-001",
                7: "Software Engineer, Developer Productivity",
                8: "Senior Platform Engineer, Core Infra",
                9: "Senior",
                10: "Core Infrastructure",
                11: "Remote",
                12: "Seattle, WA (Remote)",
                13: "America/Los_Angeles",
                14: "https://stripe.com/jobs/listing/dev-productivity",
                15: "Recruiter Maya pivoted role from DevProd to Core Infra Senior Platform",
                16: "Greenhouse",
                17: "https://boards.greenhouse.io/stripe/jobs/1042",
                18: "Recruiter Inbound",
                19: "CON-001",
                20: "N/A",
                21: "RES-Platform-Infra-v1",
                22: "",
                23: "https://github.com/example/k8s-scheduler",
                24: "Re-engaged by Maya for Core Infra; skipped OA due to recent strong coding signal",
                25: "Hiring Manager",
                26: "Active",
                27: "N/A",
                28: 5,
                29: "$200k - $245k",
                30: "$230k base",
                31: today - timedelta(days=18),
                32: today - timedelta(days=16),
                33: today - timedelta(days=14),
                34: today - timedelta(days=2),
                35: today + timedelta(days=3),
                36: "",
                42: "194a8b12c3d4e502",
                43: "https://mail.google.com/mail/u/0/#all/194a8b12c3d4e502",
            },
            # 3) Databricks — Active > 21 days without activity (Auto_Ghost_Flag = LIKELY GHOSTED)
            {
                1: "APP-003",
                2: "COMP-002",
                4: "",
                5: 1,
                6: "",
                7: "Staff Distributed Systems Engineer",
                8: "Staff Distributed Systems Engineer",
                9: "Staff",
                10: "Photon Query Engine",
                11: "Hybrid",
                12: "San Francisco, CA",
                13: "America/Los_Angeles",
                14: "https://databricks.com/company/careers/staff-dist-sys",
                15: "JD saved in Drive (404-safe): C++/Scala vectorized execution, query optimization",
                16: "Greenhouse",
                17: "https://boards.greenhouse.io/databricks/jobs/2008",
                18: "Company Career Page",
                19: "CON-003",
                20: "N/A",
                21: "RES-SWE-Backend-v3",
                22: "CL-Databricks-v1",
                23: "https://github.com/example/query-exec",
                24: "Recruiter screen completed; awaiting HM review > 3 weeks",
                25: "Screening",
                26: "Active",
                27: "N/A",
                28: 4,
                29: "$230k - $275k",
                30: "$250k base",
                31: today - timedelta(days=36),
                32: today - timedelta(days=35),
                33: today - timedelta(days=30),
                34: today - timedelta(days=25),
                35: "",
                36: "",
                42: "194a8b12c3d4e503",
                43: "https://mail.google.com/mail/u/0/#all/194a8b12c3d4e503",
            },
            # 4) Vanguard Stealth AI — Agency + Rescheduled Panel + Take-Home + Offer
            {
                1: "APP-004",
                2: "COMP-003",
                4: "Apex Search Partners",
                5: 1,
                6: "",
                7: "Senior Full-Stack AI Engineer",
                8: "Senior Full-Stack AI Engineer",
                9: "Senior",
                10: "Agent Runtime",
                11: "Hybrid",
                12: "New York, NY",
                13: "America/New_York",
                14: "https://vanguard-stealth.io/careers/ai-eng",
                15: "Take-home + systems panel; Rust/Python backend & TypeScript agent studio",
                16: "Ashby",
                17: "https://jobs.ashbyhq.com/vanguard-stealth/3004",
                18: "Staffing Agency",
                19: "CON-004",
                20: "N/A",
                21: "RES-FullStack-v2",
                22: "",
                23: "https://github.com/example/agent-eval",
                24: "Sourced via Marcus @ Apex Search; negotiating offer against Stripe HM round",
                25: "Offer",
                26: "Active",
                27: "N/A",
                28: 5,
                29: "$185k - $215k + equity",
                30: "$205k base",
                31: today - timedelta(days=32),
                32: today - timedelta(days=30),
                33: today - timedelta(days=28),
                34: today - timedelta(days=1),
                35: today + timedelta(days=2),
                36: "",
                42: "194a8b12c3d4e504",
                43: "https://mail.google.com/mail/u/0/#all/194a8b12c3d4e504",
            },
        ]
        for r_idx, row_dict in enumerate(sample_apps, start=2):
            for c_idx, val in row_dict.items():
                if val != "":
                    ws.cell(row=r_idx, column=c_idx, value=val)


def build_contacts(
    wb: openpyxl.Workbook,
    dropdowns: dict[str, str],
    blank: bool,
    today: date,
) -> None:
    """Build Contacts tab (A..M)."""
    ws = wb.create_sheet(title="Contacts")
    headers = [
        "Contact_ID",
        "Full_Name",
        "Company_ID",
        "Company_Name",
        "Role_Type",
        "Job_Title",
        "Email",
        "LinkedIn_URL",
        "Phone",
        "Warmth_Level",
        "Last_Outreach_Date",
        "Next_FollowUp_Date",
        "Outreach_Notes",
    ]
    widths = [13, 22, 13, 22, 18, 28, 28, 34, 16, 14, 18, 18, 38]
    style_header_row(ws, headers, widths)

    for r in range(2, MAX_DATA_ROW + 1):
        ws.cell(
            row=r,
            column=4,
            value=(
                f'=IF(A{r}="", "", IF(C{r}="", "", '
                f'IFERROR(INDEX(Companies!$B$2:$B$500, MATCH(C{r}, Companies!$A$2:$A$500, 0)), "")))'
            ),
        )

    apply_data_row_formatting(ws, len(headers), formula_cols={4}, date_cols={11, 12})
    add_dropdown(ws, "C", "=Companies!$A$2:$A$500")
    add_dropdown(ws, "E", dropdowns["Role_Type"])
    add_dropdown(ws, "J", dropdowns["Warmth_Level"])

    if not blank:
        rows = [
            [
                "CON-001",
                "Maya Lin",
                "COMP-001",
                "Recruiter",
                "Senior Technical Recruiter",
                "maya.lin@stripe.com",
                "https://linkedin.com/in/mayalin-recruiting",
                "+1-415-555-0101",
                "Warm",
                today - timedelta(days=2),
                today + timedelta(days=3),
                "Reached out about Core Infra Senior Platform role after Billing rejection",
            ],
            [
                "CON-002",
                "Devon Patel",
                "COMP-001",
                "Referrer",
                "Staff Software Engineer",
                "devon.patel@stripe.com",
                "https://linkedin.com/in/devonpatel",
                "",
                "Strong",
                today - timedelta(days=35),
                "",
                "Former teammate; submitted referral for APP-001",
            ],
            [
                "CON-003",
                "Elena Rostova",
                "COMP-002",
                "Hiring Manager",
                "Engineering Manager, Photon",
                "elena.rostova@databricks.com",
                "https://linkedin.com/in/elenarostova",
                "",
                "Warm",
                today - timedelta(days=25),
                today - timedelta(days=4),
                "Met at systems meetup; follow up on screening status",
            ],
            [
                "CON-004",
                "Marcus Vance",
                "COMP-003",
                "Agency Recruiter",
                "Principal Talent Partner (Apex Search)",
                "marcus@apexsearch.co",
                "https://linkedin.com/in/marcusvance",
                "+1-212-555-0199",
                "Warm",
                today - timedelta(days=1),
                today + timedelta(days=2),
                "Coordinating counter-offer conversation with Vanguard Stealth AI",
            ],
        ]
        # Note: col 4 (Company_Name) is formula, so map cols 1,2,3 and 5..13
        col_map = [1, 2, 3, 5, 6, 7, 8, 9, 10, 11, 12, 13]
        for r_idx, vals in enumerate(rows, start=2):
            for c_idx, val in zip(col_map, vals):
                if val != "":
                    ws.cell(row=r_idx, column=c_idx, value=val)


def build_interviews(
    wb: openpyxl.Workbook,
    dropdowns: dict[str, str],
    blank: bool,
    today: date,
) -> None:
    """Build Interviews tab (A..W)."""
    ws = wb.create_sheet(title="Interviews")
    headers = [
        "Interview_ID",              # A (1)
        "App_ID",                    # B (2)
        "Company_Name",              # C (3) - Formula
        "Current_Role",              # D (4) - Formula
        "Round_Number",              # E (5)
        "Round_Type",                # F (6)
        "Round_Status",              # G (7)
        "Scheduled_Date_UTC",        # H (8)
        "Scheduled_Time_UTC",        # I (9)
        "Interviewer_Timezone",      # J (10)
        "Local_DateTime_Display",    # K (11)
        "Duration_Mins",             # L (12)
        "Meeting_Link",              # M (13)
        "Interviewer_Contact_IDs",   # N (14)
        "Assignment_Received_Date",  # O (15)
        "Assignment_Deadline",       # P (16)
        "Hours_Spent",               # Q (17)
        "Deliverable_Repo_Link",     # R (18)
        "Prep_Notes",                # S (19)
        "Questions_Asked",           # T (20)
        "What_Went_Well_And_Gaps",   # U (21)
        "Thank_You_Sent",            # V (22)
        "Round_Outcome",             # W (23)
    ]
    widths = [
        13, 12, 22, 28, 13, 19, 15, 18, 18, 22,
        24, 14, 34, 28, 22, 18, 12, 34, 34, 34,
        34, 15, 15,
    ]
    style_header_row(ws, headers, widths)

    for r in range(2, MAX_DATA_ROW + 1):
        ws.cell(
            row=r,
            column=3,
            value=f'=IF(A{r}="", "", IFERROR(INDEX(Applications!$C$2:$C$500, MATCH(B{r}, Applications!$A$2:$A$500, 0)), ""))',
        )
        ws.cell(
            row=r,
            column=4,
            value=f'=IF(A{r}="", "", IFERROR(INDEX(Applications!$H$2:$H$500, MATCH(B{r}, Applications!$A$2:$A$500, 0)), ""))',
        )

    apply_data_row_formatting(
        ws,
        len(headers),
        formula_cols={3, 4},
        date_cols={8, 15, 16},
        int_cols={5, 12},
        float_cols={17},
    )

    add_dropdown(ws, "B", "=Applications!$A$2:$A$500")
    add_dropdown(ws, "F", dropdowns["Round_Type"])
    add_dropdown(ws, "G", dropdowns["Round_Status"])
    add_dropdown(ws, "V", dropdowns["Yes_No"])
    add_dropdown(ws, "W", dropdowns["Round_Outcome"])

    add_eq_cf(ws, f"G2:G{MAX_DATA_ROW}", "Scheduled", CF_BLUE_FILL, CF_BLUE_FONT)
    add_eq_cf(ws, f"G2:G{MAX_DATA_ROW}", "Completed", CF_GREEN_FILL, CF_GREEN_FONT)
    add_eq_cf(ws, f"G2:G{MAX_DATA_ROW}", "Rescheduled", CF_YELLOW_FILL, CF_YELLOW_FONT)
    add_eq_cf(ws, f"G2:G{MAX_DATA_ROW}", "Cancelled", CF_RED_FILL, CF_RED_FONT)
    add_eq_cf(ws, f"G2:G{MAX_DATA_ROW}", "No-Show", CF_RED_FILL, CF_RED_FONT)

    add_eq_cf(ws, f"W2:W{MAX_DATA_ROW}", "Passed", CF_GREEN_FILL, CF_GREEN_FONT)
    add_eq_cf(ws, f"W2:W{MAX_DATA_ROW}", "Failed", CF_RED_FILL, CF_RED_FONT)

    if not blank:
        sample_interviews: list[dict[int, Any]] = [
            {
                1: "INT-001",
                2: "APP-004",
                5: 1,
                6: "Take-Home",
                7: "Completed",
                8: today - timedelta(days=20),
                9: "14:00",
                10: "America/New_York",
                11: "10:00 EDT (14:00 UTC)",
                12: 0,
                13: "",
                14: "CON-004",
                15: today - timedelta(days=24),
                16: today - timedelta(days=20),
                17: 6.5,
                18: "https://github.com/example/vanguard-agent-takehome",
                19: "Built streaming tool-call runner with deterministic replay tests",
                20: "Async evaluation harness + retry backoff design",
                21: "Strong test coverage; reviewer praised clean Rust/Python boundary",
                22: "Yes",
                23: "Passed",
            },
            {
                1: "INT-002",
                2: "APP-004",
                5: 2,
                6: "Panel",
                7: "Rescheduled",
                8: today - timedelta(days=12),
                9: "18:00",
                10: "America/New_York",
                11: "14:00 EDT (18:00 UTC)",
                12: 120,
                13: "https://zoom.us/j/9988776655",
                14: "CON-004, Staff Eng (Alex K.), EM (Priya S.)",
                19: "Original panel slot; interviewer conflict moved to INT-003",
                22: "No",
                23: "Pending",
            },
            {
                1: "INT-003",
                2: "APP-004",
                5: 2,
                6: "Panel",
                7: "Completed",
                8: today - timedelta(days=9),
                9: "18:00",
                10: "America/New_York",
                11: "14:00 EDT (18:00 UTC)",
                12: 120,
                13: "https://zoom.us/j/9988776655",
                14: "CON-004, Staff Eng (Alex K.), EM (Priya S.)",
                19: "Rescheduled panel: 45m Architecture, 45m Live Pairing, 30m Culture",
                20: "How to isolate multi-tenant sandboxed tool runs at 10k RPS",
                21: "Nailed isolation & rate-limiting; slight hesitation on billing metering edge case",
                22: "Yes",
                23: "Passed",
            },
            {
                1: "INT-004",
                2: "APP-002",
                5: 2,
                6: "Hiring Manager",
                7: "Scheduled",
                8: today + timedelta(days=2),
                9: "17:00",
                10: "America/Los_Angeles",
                11: "09:00 PST (17:00 UTC)",
                12: 45,
                13: "https://meet.google.com/abc-defg-hij",
                14: "CON-001, Core Infra HM (Jordan T.)",
                19: "Review Stripe Core Infra observability & multi-region failover stories",
                22: "No",
                23: "Pending",
            },
        ]
        for r_idx, row_dict in enumerate(sample_interviews, start=2):
            for c_idx, val in row_dict.items():
                if val != "":
                    ws.cell(row=r_idx, column=c_idx, value=val)


def build_offers(
    wb: openpyxl.Workbook,
    dropdowns: dict[str, str],
    blank: bool,
    today: date,
) -> None:
    """Build Offers tab (A..V)."""
    ws = wb.create_sheet(title="Offers")
    headers = [
        "Offer_ID",                     # A (1)
        "App_ID",                       # B (2)
        "Company_Name",                 # C (3) - Formula
        "Role",                         # D (4) - Formula
        "Offer_Status",                 # E (5)
        "Currency",                     # F (6)
        "Base_Salary",                  # G (7)
        "Variable_Bonus",               # H (8)
        "Joining_Relocation_Bonus",     # I (9)
        "Total_Equity_Grant",           # J (10)
        "Vesting_Years",                # K (11)
        "Annualized_Equity",            # L (12) - Formula
        "Annualized_Guaranteed_Cash",   # M (13) - Formula
        "Year1_Total_Comp",             # N (14) - Formula
        "Ongoing_Annual_Total_Comp",    # O (15) - Formula
        "Benefits_Notes",               # P (16)
        "Initial_Offer",                # Q (17)
        "Counter_Offer_Sent",           # R (18)
        "Final_Offer",                  # S (19)
        "Offer_Deadline",               # T (20)
        "Days_Until_Deadline",          # U (21) - Formula
        "Competing_Active_Apps_Notes",  # V (22)
    ]
    widths = [
        12, 12, 22, 28, 15, 11, 15, 16, 22, 18,
        14, 18, 24, 18, 24, 30, 15, 18, 15, 16,
        18, 36,
    ]
    style_header_row(ws, headers, widths)

    for r in range(2, MAX_DATA_ROW + 1):
        ws.cell(
            row=r,
            column=3,
            value=f'=IF(A{r}="", "", IFERROR(INDEX(Applications!$C$2:$C$500, MATCH(B{r}, Applications!$A$2:$A$500, 0)), ""))',
        )
        ws.cell(
            row=r,
            column=4,
            value=f'=IF(A{r}="", "", IFERROR(INDEX(Applications!$H$2:$H$500, MATCH(B{r}, Applications!$A$2:$A$500, 0)), ""))',
        )
        ws.cell(
            row=r,
            column=12,
            value=f'=IF(A{r}="", "", IF(AND(J{r}<>"", K{r}<>"", K{r}>0), J{r}/K{r}, 0))',
        )
        ws.cell(
            row=r,
            column=13,
            value=f'=IF(A{r}="", "", IF(G{r}="", 0, G{r}) + IF(H{r}="", 0, H{r}))',
        )
        ws.cell(
            row=r,
            column=14,
            value=f'=IF(A{r}="", "", M{r} + IF(I{r}="", 0, I{r}) + L{r})',
        )
        ws.cell(
            row=r,
            column=15,
            value=f'=IF(A{r}="", "", M{r} + L{r})',
        )
        ws.cell(
            row=r,
            column=21,
            value=f'=IF(A{r}="", "", IF(T{r}="", "", T{r} - TODAY()))',
        )

    apply_data_row_formatting(
        ws,
        len(headers),
        formula_cols={3, 4, 12, 13, 14, 15, 21},
        date_cols={20},
        int_cols={11, 21},
        currency_cols={7, 8, 9, 10, 12, 13, 14, 15, 17, 18, 19},
    )

    add_dropdown(ws, "B", "=Applications!$A$2:$A$500")
    add_dropdown(ws, "E", dropdowns["Offer_Status"])
    add_dropdown(ws, "F", dropdowns["Currency"])

    add_eq_cf(ws, f"E2:E{MAX_DATA_ROW}", "Negotiating", CF_BLUE_FILL, CF_BLUE_FONT)
    add_eq_cf(ws, f"E2:E{MAX_DATA_ROW}", "Accepted", CF_GREEN_FILL, CF_GREEN_FONT)
    add_eq_cf(ws, f"E2:E{MAX_DATA_ROW}", "Declined", CF_GRAY_FILL, CF_GRAY_FONT)
    add_eq_cf(ws, f"E2:E{MAX_DATA_ROW}", "Expired", CF_RED_FILL, CF_RED_FONT)
    ws.conditional_formatting.add(
        f"U2:U{MAX_DATA_ROW}",
        FormulaRule(formula=['AND(U2<>"", U2<=7)'], stopIfTrue=True, fill=CF_RED_FILL, font=CF_RED_FONT),
    )

    if not blank:
        sample_offer: dict[int, Any] = {
            1: "OFF-001",
            2: "APP-004",
            5: "Negotiating",
            6: "USD",
            7: 195000,
            8: 20000,
            9: 25000,
            10: 240000,
            11: 4,
            16: "100% medical/dental, 4% 401k match, $2.5k WFH stipend",
            17: 280000,
            18: 310000,
            19: 300000,
            20: today + timedelta(days=5),
            22: "APP-002 (Stripe Core Infra HM round in 2 days); requested 5-day extension if needed",
        }
        for c_idx, val in sample_offer.items():
            ws.cell(row=2, column=c_idx, value=val)


def build_activity_log(wb: openpyxl.Workbook, dropdowns: dict[str, str], blank: bool, today: date) -> None:
    """Build Activity_Log append-only audit trail tab (A..K)."""
    ws = wb.create_sheet(title="Activity_Log")
    headers = [
        "Log_ID",
        "Timestamp_UTC",
        "App_ID",
        "Company_Name",
        "Event_Type",
        "Old_Value",
        "New_Value",
        "Source",
        "Gmail_Message_ID",
        "Gmail_Deep_Link",
        "Notes",
    ]
    widths = [16, 22, 12, 22, 18, 24, 24, 15, 22, 38, 42]
    style_header_row(ws, headers, widths)
    apply_data_row_formatting(ws, len(headers))

    add_dropdown(ws, "C", "=Applications!$A$2:$A$500")
    add_dropdown(ws, "E", dropdowns["Event_Type"])
    add_dropdown(ws, "H", dropdowns["Log_Source"])

    if not blank:
        rows = [
            [
                "LOG-0001",
                f"{(today - timedelta(days=35)).isoformat()}T18:10:00Z",
                "APP-001",
                "Stripe",
                "OUTCOME_CHANGE",
                "Active",
                "Rejected",
                "Gmail_Bridge",
                "194a8b12c3d4e501",
                "https://mail.google.com/mail/u/0/#all/194a8b12c3d4e501",
                "Approved from queue; 6-month cooldown started",
            ],
            [
                "LOG-0002",
                f"{(today - timedelta(days=10)).isoformat()}T16:22:00Z",
                "APP-002",
                "Stripe",
                "ROLE_PIVOT",
                "Software Engineer, Developer Productivity",
                "Senior Platform Engineer, Core Infra",
                "Auto_onEdit",
                "",
                "",
                "Recruiter Maya proposed pivoting to Core Infra senior track",
            ],
            [
                "LOG-0003",
                f"{(today - timedelta(days=2)).isoformat()}T19:05:00Z",
                "APP-002",
                "Stripe",
                "EMAIL_OUTBOUND",
                "",
                "Confirmed HM slot for next week",
                "Gmail_Bridge",
                "194a8b12c3d4e599",
                "https://mail.google.com/mail/u/0/#all/194a8b12c3d4e599",
                "Outbound reply auto-logged on tracked thread",
            ],
            [
                "LOG-0004",
                f"{(today - timedelta(days=1)).isoformat()}T15:30:00Z",
                "APP-004",
                "Vanguard Stealth AI",
                "STAGE_CHANGE",
                "Final",
                "Offer",
                "Auto_onEdit",
                "194a8b12c3d4e504",
                "https://mail.google.com/mail/u/0/#all/194a8b12c3d4e504",
                "Written offer received; entered OFF-001",
            ],
        ]
        for r_idx, row in enumerate(rows, start=2):
            for c_idx, val in enumerate(row, start=1):
                ws.cell(row=r_idx, column=c_idx, value=val)


def build_gmail_queue(wb: openpyxl.Workbook, dropdowns: dict[str, str], blank: bool, today: date) -> None:
    """Build Gmail_Inbox_Queue human-in-the-loop staging tab (A..V)."""
    ws = wb.create_sheet(title="Gmail_Inbox_Queue")
    headers = [
        "Queue_ID",                # A (1)
        "Review_Status",           # B (2)
        "Gmail_Message_ID",        # C (3)
        "Gmail_Thread_ID",         # D (4)
        "Received_Timestamp_UTC",  # E (5)
        "Direction",               # F (6)
        "Sender_Display",          # G (7)
        "Sender_Email",            # H (8)
        "Subject",                 # I (9)
        "Matched_App_ID",          # J (10)
        "Match_Method",            # K (11)
        "Detected_Event_Type",     # L (12)
        "Confidence_Score",        # M (13)
        "Proposed_Stage",          # N (14)
        "Proposed_Outcome",        # O (15)
        "Extracted_Company",       # P (16)
        "Extracted_Role",          # Q (17)
        "Action_Required",         # R (18)
        "Deadline_Or_Event_UTC",   # S (19)
        "Meeting_Link",            # T (20)
        "AI_Summary",              # U (21)
        "Gmail_Deep_Link",         # V (22)
    ]
    widths = [
        12, 16, 22, 22, 22, 12, 22, 26, 36, 15,
        22, 24, 16, 16, 16, 20, 26, 34, 22, 30,
        42, 38,
    ]
    style_header_row(ws, headers, widths)
    apply_data_row_formatting(ws, len(headers), float_cols={13})

    add_dropdown(ws, "B", dropdowns["Review_Status"])
    add_dropdown(ws, "F", dropdowns["Direction"])
    add_dropdown(ws, "J", "=Applications!$A$2:$A$500")
    add_dropdown(ws, "K", dropdowns["Match_Method"])
    add_dropdown(ws, "L", dropdowns["Detected_Event_Type"])
    add_dropdown(ws, "N", dropdowns["Stage_Reached"])
    add_dropdown(ws, "O", dropdowns["Outcome_Status"])

    add_eq_cf(ws, f"B2:B{MAX_DATA_ROW}", "Pending Review", CF_YELLOW_FILL, CF_YELLOW_FONT)
    add_eq_cf(ws, f"B2:B{MAX_DATA_ROW}", "Approved", CF_BLUE_FILL, CF_BLUE_FONT)
    add_eq_cf(ws, f"B2:B{MAX_DATA_ROW}", "Auto-Logged", CF_GREEN_FILL, CF_GREEN_FONT)
    add_eq_cf(ws, f"B2:B{MAX_DATA_ROW}", "Dismissed", CF_GRAY_FILL, CF_GRAY_FONT)

    add_eq_cf(ws, f"K2:K{MAX_DATA_ROW}", "Ambiguous_Multi_Role", CF_ORANGE_FILL, CF_ORANGE_FONT)
    add_eq_cf(ws, f"K2:K{MAX_DATA_ROW}", "Unmatched", CF_RED_FILL, CF_RED_FONT)

    if not blank:
        row = [
            "QUE-001",
            "Pending Review",
            "194b112233445566",
            "194b112233445500",
            f"{today.isoformat()}T13:45:00Z",
            "Inbound",
            "Stripe Recruiting",
            "recruiting@stripe.com",
            "Next Steps: Engineering Architecture Interview",
            "",
            "Ambiguous_Multi_Role",
            "INTERVIEW_INVITE",
            0.88,
            "Technical",
            "Active",
            "Stripe",
            "Senior Engineering Role (unspecified team)",
            "Select Matched_App_ID (e.g., APP-002) and set Review_Status to Approved",
            f"{(today + timedelta(days=4)).isoformat()}T18:00:00Z",
            "https://meet.google.com/xyz-1234-uvw",
            "Stripe Recruiting sent an architecture interview scheduling link without specifying Billing vs Core Infra.",
            "https://mail.google.com/mail/u/0/#all/194b112233445566",
        ]
        for c_idx, val in enumerate(row, start=1):
            if val != "":
                ws.cell(row=2, column=c_idx, value=val)


def build_dashboard(wb: openpyxl.Workbook) -> None:
    """Build Dashboard tab as the first sheet with KPIs, funnel, ROI, A/B, and Needs Action."""
    ws = wb.create_sheet(title="Dashboard", index=0)
    ws.views.sheetView[0].showGridLines = True

    col_widths = {
        "A": 28,
        "B": 18,
        "C": 18,
        "D": 18,
        "E": 4,
        "F": 32,
        "G": 16,
        "H": 16,
        "I": 16,
    }
    for col, width in col_widths.items():
        ws.column_dimensions[col].width = width

    # Banner
    ws.merge_cells("A1:I1")
    ws.row_dimensions[1].height = 34
    banner = ws["A1"]
    banner.value = "JOB SEARCH COMMAND CENTER — EXECUTIVE DASHBOARD"
    banner.fill = TITLE_FILL
    banner.font = TITLE_FONT
    banner.alignment = Alignment(horizontal="left", vertical="center", indent=1)

    ws.merge_cells("A2:I2")
    ws.row_dimensions[2].height = 20
    sub = ws["A2"]
    sub.value = "Auto-computed from Applications, Interviews, Offers, Gmail_Inbox_Queue, and Config_Lists (no manual edits here)"
    sub.fill = SUBHEADER_FILL
    sub.font = SUBTITLE_FONT
    sub.alignment = Alignment(horizontal="left", vertical="center", indent=1)

    # -----------------------------------------------------------------------
    # 1. KPI Summary Block (Rows 4..7, 4 cards per row across A-D & F-I)
    # -----------------------------------------------------------------------
    ws.merge_cells("A4:I4")
    ws.row_dimensions[4].height = 24
    sec1 = ws["A4"]
    sec1.value = "KEY PERFORMANCE INDICATORS"
    sec1.fill = SECTION_FILL
    sec1.font = SECTION_FONT
    sec1.alignment = Alignment(horizontal="left", vertical="center", indent=1)

    kpis_row1 = [
        (
            "A",
            "Total Applications",
            '=COUNTIFS(Applications!$A$2:$A$500, "<>", Applications!$Y$2:$Y$500, "<>Lead")',
            "0",
        ),
        (
            "B",
            "Active Pipeline",
            '=COUNTIFS(Applications!$A$2:$A$500, "<>", Applications!$Z$2:$Z$500, "Active")',
            "0",
        ),
        (
            "C",
            "Response Rate %",
            '=IFERROR((COUNTIF(Applications!$Y$2:$Y$500, "Screening") + COUNTIF(Applications!$Y$2:$Y$500, "OA/Assessment") + COUNTIF(Applications!$Y$2:$Y$500, "Technical") + COUNTIF(Applications!$Y$2:$Y$500, "Hiring Manager") + COUNTIF(Applications!$Y$2:$Y$500, "Final") + COUNTIF(Applications!$Y$2:$Y$500, "Offer")) / COUNTIFS(Applications!$A$2:$A$500, "<>", Applications!$Y$2:$Y$500, "<>Lead"), 0)',
            "0.0%",
        ),
        (
            "D",
            "Interview Rate %",
            '=IFERROR((COUNTIF(Applications!$Y$2:$Y$500, "Technical") + COUNTIF(Applications!$Y$2:$Y$500, "Hiring Manager") + COUNTIF(Applications!$Y$2:$Y$500, "Final") + COUNTIF(Applications!$Y$2:$Y$500, "Offer")) / COUNTIFS(Applications!$A$2:$A$500, "<>", Applications!$Y$2:$Y$500, "<>Lead"), 0)',
            "0.0%",
        ),
        (
            "F",
            "Offer Rate %",
            '=IFERROR(COUNTIF(Applications!$Y$2:$Y$500, "Offer") / COUNTIFS(Applications!$A$2:$A$500, "<>", Applications!$Y$2:$Y$500, "<>Lead"), 0)',
            "0.0%",
        ),
        (
            "G",
            "Avg Days to 1st Response",
            '=IFERROR(AVERAGEIFS(Applications!$AL$2:$AL$500, Applications!$AL$2:$AL$500, ">=0"), 0)',
            "0.0",
        ),
        (
            "H",
            "Auto-Ghosted Count",
            '=COUNTIF(Applications!$AN$2:$AN$500, "LIKELY GHOSTED")',
            "0",
        ),
        (
            "I",
            "Pending Gmail Queue",
            '=COUNTIF(Gmail_Inbox_Queue!$B$2:$B$500, "Pending Review")',
            "0",
        ),
    ]

    ws.row_dimensions[5].height = 22
    ws.row_dimensions[6].height = 30
    for col_letter, label, formula, num_fmt in kpis_row1:
        lbl_cell = ws[f"{col_letter}5"]
        lbl_cell.value = label
        lbl_cell.font = MUTED_FONT
        lbl_cell.fill = HEADER_FILL
        lbl_cell.font = HEADER_FONT
        lbl_cell.alignment = Alignment(horizontal="center", vertical="center")
        lbl_cell.border = CARD_BORDER

        val_cell = ws[f"{col_letter}6"]
        val_cell.value = formula
        val_cell.font = KPI_VALUE_FONT
        val_cell.fill = CARD_FILL
        val_cell.alignment = Alignment(horizontal="center", vertical="center")
        val_cell.number_format = num_fmt
        val_cell.border = CARD_BORDER

    # -----------------------------------------------------------------------
    # 2. Conversion Funnel Table (Left: A8:D17) & Daily Needs Action (Right: F8:G15)
    # -----------------------------------------------------------------------
    ws.merge_cells("A8:D8")
    ws.row_dimensions[8].height = 24
    ws["A8"].value = "CONVERSION FUNNEL (BY STAGE REACHED)"
    ws["A8"].fill = SECTION_FILL
    ws["A8"].font = SECTION_FONT
    ws["A8"].alignment = Alignment(horizontal="left", vertical="center", indent=1)

    funnel_headers = ["Stage", "At Stage", "Reached (>= Stage)", "% of Applied"]
    ws.row_dimensions[9].height = 24
    for idx, h in enumerate(funnel_headers, start=1):
        c = ws.cell(row=9, column=idx, value=h)
        c.fill = HEADER_FILL
        c.font = HEADER_FONT
        c.alignment = Alignment(horizontal="left" if idx == 1 else "center", vertical="center")
        c.border = GRID_BORDER

    stages = CONFIG_LISTS_DATA["Stage_Reached"]
    # Funnel rows 10..17 (Lead=10, Applied=11, ..., Offer=17)
    for i, stage in enumerate(stages):
        r = 10 + i
        ws.row_dimensions[r].height = 20
        c1 = ws.cell(row=r, column=1, value=stage)
        c1.font = BOLD_BODY_FONT
        c1.border = GRID_BORDER

        c2 = ws.cell(row=r, column=2, value=f'=COUNTIF(Applications!$Y$2:$Y$500, A{r})')
        c2.font = BODY_FONT
        c2.alignment = Alignment(horizontal="center", vertical="center")
        c2.number_format = "0"
        c2.border = GRID_BORDER

        c3 = ws.cell(row=r, column=3, value=f"=SUM(B{r}:$B$17)")
        c3.font = BODY_FONT
        c3.alignment = Alignment(horizontal="center", vertical="center")
        c3.number_format = "0"
        c3.border = GRID_BORDER

        if stage == "Lead":
            pct_formula = f'=IFERROR(C{r}/C{r}, 0)'
        else:
            pct_formula = f'=IFERROR(C{r}/$C$11, 0)'
        c4 = ws.cell(row=r, column=4, value=pct_formula)
        c4.font = BODY_FONT
        c4.alignment = Alignment(horizontal="center", vertical="center")
        c4.number_format = "0.0%"
        c4.border = GRID_BORDER

    # Right side: Daily "Needs Action" Counters (F8:I15)
    ws.merge_cells("F8:I8")
    ws["F8"].value = 'DAILY "NEEDS ACTION" QUEUE'
    ws["F8"].fill = SECTION_FILL
    ws["F8"].font = SECTION_FONT
    ws["F8"].alignment = Alignment(horizontal="left", vertical="center", indent=1)

    for col_l, title in (("F", "Action Item"), ("G", "Count"), ("H", "Rule / Source"), ("I", "Status")):
        c = ws[f"{col_l}9"]
        c.value = title
        c.fill = HEADER_FILL
        c.font = HEADER_FONT
        c.alignment = Alignment(horizontal="left" if col_l in {"F", "H"} else "center", vertical="center")
        c.border = GRID_BORDER

    needs_action_rows = [
        (
            "Overdue Follow-Ups",
            '=COUNTIFS(Applications!$Z$2:$Z$500, "Active", Applications!$AI$2:$AI$500, "<="&TODAY(), Applications!$AI$2:$AI$500, ">0")',
            "Next_FollowUp <= Today",
        ),
        (
            "Auto-Ghosting Reviews",
            '=COUNTIF(Applications!$AN$2:$AN$500, "LIKELY GHOSTED")',
            "Inactive >= Threshold",
        ),
        (
            "On-Hold Rechecks Due",
            '=COUNTIFS(Applications!$Z$2:$Z$500, "On Hold", Applications!$AJ$2:$AJ$500, "<="&TODAY(), Applications!$AJ$2:$AJ$500, ">0")',
            "Recheck_Date <= Today",
        ),
        (
            "Upcoming Interviews (7d)",
            '=COUNTIFS(Interviews!$G$2:$G$500, "Scheduled", Interviews!$H$2:$H$500, ">="&TODAY(), Interviews!$H$2:$H$500, "<="&(TODAY()+7))',
            "Next 7 Days",
        ),
        (
            "Expiring Offers (7d)",
            '=COUNTIFS(Offers!$E$2:$E$500, "Pending", Offers!$T$2:$T$500, ">="&TODAY(), Offers!$T$2:$T$500, "<="&(TODAY()+7)) + COUNTIFS(Offers!$E$2:$E$500, "Negotiating", Offers!$T$2:$T$500, ">="&TODAY(), Offers!$T$2:$T$500, "<="&(TODAY()+7))',
            "Offer_Deadline <= 7d",
        ),
        (
            "Pending Gmail Queue",
            '=COUNTIF(Gmail_Inbox_Queue!$B$2:$B$500, "Pending Review")',
            "Gmail_Inbox_Queue",
        ),
    ]

    for idx, (label, formula, rule_desc) in enumerate(needs_action_rows, start=10):
        f_cell = ws[f"F{idx}"]
        f_cell.value = label
        f_cell.font = BOLD_BODY_FONT
        f_cell.border = GRID_BORDER

        g_cell = ws[f"G{idx}"]
        g_cell.value = formula
        g_cell.font = KPI_VALUE_FONT if idx == 10 else BOLD_BODY_FONT
        g_cell.font = BOLD_BODY_FONT
        g_cell.alignment = Alignment(horizontal="center", vertical="center")
        g_cell.number_format = "0"
        g_cell.border = GRID_BORDER

        h_cell = ws[f"H{idx}"]
        h_cell.value = rule_desc
        h_cell.font = MUTED_FONT
        h_cell.border = GRID_BORDER

        i_cell = ws[f"I{idx}"]
        i_cell.value = f'=IF(G{idx}>0, "ACTION", "CLEAR")'
        i_cell.font = BOLD_BODY_FONT
        i_cell.alignment = Alignment(horizontal="center", vertical="center")
        i_cell.border = GRID_BORDER

    add_eq_cf(ws, "I10:I15", "ACTION", CF_ORANGE_FILL, CF_ORANGE_FONT)
    add_eq_cf(ws, "I10:I15", "CLEAR", CF_GREEN_FILL, CF_GREEN_FONT)

    # -----------------------------------------------------------------------
    # 3. Source Channel ROI Table (Left: A19:D26)
    # -----------------------------------------------------------------------
    ws.merge_cells("A19:D19")
    ws.row_dimensions[19].height = 24
    ws["A19"].value = "SOURCE CHANNEL ROI"
    ws["A19"].fill = SECTION_FILL
    ws["A19"].font = SECTION_FONT
    ws["A19"].alignment = Alignment(horizontal="left", vertical="center", indent=1)

    roi_headers = ["Source Channel", "Total Applied", "Callbacks", "Callback Rate %"]
    ws.row_dimensions[20].height = 24
    for idx, h in enumerate(roi_headers, start=1):
        c = ws.cell(row=20, column=idx, value=h)
        c.fill = HEADER_FILL
        c.font = HEADER_FONT
        c.alignment = Alignment(horizontal="left" if idx == 1 else "center", vertical="center")
        c.border = GRID_BORDER

    for i, channel in enumerate(CONFIG_LISTS_DATA["Source_Channel"]):
        r = 21 + i
        ws.row_dimensions[r].height = 20
        c1 = ws.cell(row=r, column=1, value=channel)
        c1.font = BOLD_BODY_FONT
        c1.border = GRID_BORDER

        c2 = ws.cell(
            row=r,
            column=2,
            value=f'=COUNTIFS(Applications!$R$2:$R$500, A{r}, Applications!$Y$2:$Y$500, "<>Lead", Applications!$A$2:$A$500, "<>")',
        )
        c2.font = BODY_FONT
        c2.alignment = Alignment(horizontal="center", vertical="center")
        c2.number_format = "0"
        c2.border = GRID_BORDER

        c3 = ws.cell(
            row=r,
            column=3,
            value=f'=COUNTIFS(Applications!$R$2:$R$500, A{r}, Applications!$Y$2:$Y$500, "<>Lead", Applications!$Y$2:$Y$500, "<>Applied", Applications!$A$2:$A$500, "<>")',
        )
        c3.font = BODY_FONT
        c3.alignment = Alignment(horizontal="center", vertical="center")
        c3.number_format = "0"
        c3.border = GRID_BORDER

        c4 = ws.cell(row=r, column=4, value=f"=IFERROR(C{r}/B{r}, 0)")
        c4.font = BODY_FONT
        c4.alignment = Alignment(horizontal="center", vertical="center")
        c4.number_format = "0.0%"
        c4.border = GRID_BORDER

    # -----------------------------------------------------------------------
    # 4. Resume A/B Test Table (Right: F19:I29 -> pulls from Config_Lists!AE2:AE10)
    # -----------------------------------------------------------------------
    ws.merge_cells("F19:I19")
    ws["F19"].value = "RESUME A/B TEST PERFORMANCE"
    ws["F19"].fill = SECTION_FILL
    ws["F19"].font = SECTION_FONT
    ws["F19"].alignment = Alignment(horizontal="left", vertical="center", indent=1)

    ab_headers = [
        ("F", "Resume Version ID"),
        ("G", "Apps Sent"),
        ("H", "Callbacks"),
        ("I", "Offers / CB %"),
    ]
    # Actually let's give Offers & Callback Rate % cleanly! Wait: we have F, G, H, I (4 cols), or let's add J for Callback Rate %!
    # Adding Col J (width 16) makes Resume A/B Test have all 5 columns cleanly: Resume_Version_ID, Apps Sent, Callbacks, Offers, Callback Rate %
    ws.column_dimensions["J"].width = 16
    ws.unmerge_cells("F19:I19")
    ws.merge_cells("F19:J19")
    ws.unmerge_cells("A1:I1")
    ws.merge_cells("A1:J1")
    ws.unmerge_cells("A2:I2")
    ws.merge_cells("A2:J2")
    ws.unmerge_cells("A4:I4")
    ws.merge_cells("A4:J4")

    ab_headers_5 = [
        ("F", "Resume Version ID"),
        ("G", "Apps Sent"),
        ("H", "Callbacks"),
        ("I", "Offers"),
        ("J", "Callback Rate %"),
    ]
    for col_l, title in ab_headers_5:
        c = ws[f"{col_l}20"]
        c.value = title
        c.fill = HEADER_FILL
        c.font = HEADER_FONT
        c.alignment = Alignment(horizontal="left" if col_l == "F" else "center", vertical="center")
        c.border = GRID_BORDER

    for offset in range(9):  # pulls Config_Lists!AE2:AE10
        cfg_r = 2 + offset
        r = 21 + offset
        ws.row_dimensions[r].height = 20

        f_c = ws[f"F{r}"]
        f_c.value = f'=IF(Config_Lists!AE{cfg_r}="", "", Config_Lists!AE{cfg_r})'
        f_c.font = BOLD_BODY_FONT
        f_c.border = GRID_BORDER

        g_c = ws[f"G{r}"]
        g_c.value = f'=IF(F{r}="", "", COUNTIFS(Applications!$U$2:$U$500, F{r}, Applications!$Y$2:$Y$500, "<>Lead", Applications!$A$2:$A$500, "<>"))'
        g_c.font = BODY_FONT
        g_c.alignment = Alignment(horizontal="center", vertical="center")
        g_c.number_format = "0"
        g_c.border = GRID_BORDER

        h_c = ws[f"H{r}"]
        h_c.value = f'=IF(F{r}="", "", COUNTIFS(Applications!$U$2:$U$500, F{r}, Applications!$Y$2:$Y$500, "<>Lead", Applications!$Y$2:$Y$500, "<>Applied", Applications!$A$2:$A$500, "<>"))'
        h_c.font = BODY_FONT
        h_c.alignment = Alignment(horizontal="center", vertical="center")
        h_c.number_format = "0"
        h_c.border = GRID_BORDER

        i_c = ws[f"I{r}"]
        i_c.value = f'=IF(F{r}="", "", COUNTIFS(Applications!$U$2:$U$500, F{r}, Applications!$Y$2:$Y$500, "Offer"))'
        i_c.font = BODY_FONT
        i_c.alignment = Alignment(horizontal="center", vertical="center")
        i_c.number_format = "0"
        i_c.border = GRID_BORDER

        j_c = ws[f"J{r}"]
        j_c.value = f'=IF(F{r}="", "", IFERROR(H{r}/G{r}, 0))'
        j_c.font = BODY_FONT
        j_c.alignment = Alignment(horizontal="center", vertical="center")
        j_c.number_format = "0.0%"
        j_c.border = GRID_BORDER

    ws.freeze_panes = "A4"


def build_workbook(output_path: Path, blank: bool = False) -> None:
    """Create the complete 9-tab workbook at output_path."""
    wb = openpyxl.Workbook()
    # Remove default sheet after building tabs
    default_ws = wb.active

    today = date.today()
    dropdowns = build_config_lists(wb, blank=blank)
    build_companies(wb, blank=blank)
    build_applications(wb, dropdowns=dropdowns, blank=blank, today=today)
    build_contacts(wb, dropdowns=dropdowns, blank=blank, today=today)
    build_interviews(wb, dropdowns=dropdowns, blank=blank, today=today)
    build_offers(wb, dropdowns=dropdowns, blank=blank, today=today)
    build_activity_log(wb, dropdowns=dropdowns, blank=blank, today=today)
    build_gmail_queue(wb, dropdowns=dropdowns, blank=blank, today=today)
    build_dashboard(wb)

    # Remove initial empty Sheet and ensure exact tab order
    wb.remove(default_ws)
    desired_order = [
        "Dashboard",
        "Companies",
        "Applications",
        "Contacts",
        "Interviews",
        "Offers",
        "Activity_Log",
        "Gmail_Inbox_Queue",
        "Config_Lists",
    ]
    wb._sheets = [wb[name] for name in desired_order]

    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(output_path)


def main() -> None:
    parser = argparse.ArgumentParser(description="Build Job_Search_Tracker_Master.xlsx")
    parser.add_argument(
        "--blank",
        action="store_true",
        help="Generate a clean workbook with no sample data rows.",
    )
    parser.add_argument(
        "--output",
        type=Path,
        default=Path("Job_Search_Tracker_Master.xlsx"),
        help="Output .xlsx path (default: Job_Search_Tracker_Master.xlsx)",
    )
    args = parser.parse_args()
    build_workbook(output_path=args.output, blank=args.blank)
    mode = "blank" if args.blank else "sample data"
    print(f"Generated {args.output} ({mode}) with 9 sheets.")


if __name__ == "__main__":
    main()
