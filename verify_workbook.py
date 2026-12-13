#!/usr/bin/env python3
"""
Verify Job_Search_Tracker_Master.xlsx for schema completeness, formula syntax,
cross-sheet reference validity, Google Sheets compatibility (no Excel-only
dynamic functions), data validation targets, freeze panes, auto-filters,
and live formula evaluation via LibreOffice (if available).

Usage:
    python verify_workbook.py
    python verify_workbook.py --file Job_Search_Tracker_Master.xlsx
    python verify_workbook.py --blank-check
"""

from __future__ import annotations

import argparse
import re
import shutil
import subprocess
import tempfile
from pathlib import Path

import openpyxl
from openpyxl.utils import column_index_from_string


REQUIRED_SHEETS = [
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

DATA_SHEETS = [
    "Companies",
    "Applications",
    "Contacts",
    "Interviews",
    "Offers",
    "Activity_Log",
    "Gmail_Inbox_Queue",
]

REQUIRED_HEADERS: dict[str, list[str]] = {
    "Companies": [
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
    ],
    "Applications": [
        "App_ID",
        "Company_ID",
        "Company_Name",
        "Recruiting_Agency",
        "Attempt_Number",
        "Previous_App_ID",
        "Applied_Role",
        "Current_Role",
        "Seniority_Level",
        "Department_Team",
        "Work_Mode",
        "Location",
        "Company_Timezone",
        "Job_URL",
        "JD_Snapshot_Link_or_Notes",
        "Portal_Platform",
        "Portal_URL",
        "Source_Channel",
        "Referrer_Contact_ID",
        "Referral_Status",
        "Resume_Version_ID",
        "Cover_Letter_Version",
        "Portfolio_Link",
        "Custom_QA_Notes",
        "Stage_Reached",
        "Outcome_Status",
        "Rejection_Or_Withdrawal_Reason",
        "Priority_Score",
        "Listed_Comp_Range",
        "Stated_Salary_Expectation",
        "Date_Added",
        "Date_Applied",
        "First_Response_Date",
        "Last_Activity_Date",
        "Next_FollowUp_Date",
        "On_Hold_Recheck_Date",
        "Eligible_Reapply_Date",
        "Days_To_First_Response",
        "Days_Since_Activity",
        "Auto_Ghost_Flag",
        "Action_Alert",
        "Gmail_Thread_ID",
        "Gmail_Deep_Link",
    ],
    "Contacts": [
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
    ],
    "Interviews": [
        "Interview_ID",
        "App_ID",
        "Company_Name",
        "Current_Role",
        "Round_Number",
        "Round_Type",
        "Round_Status",
        "Scheduled_Date_UTC",
        "Scheduled_Time_UTC",
        "Interviewer_Timezone",
        "Local_DateTime_Display",
        "Duration_Mins",
        "Meeting_Link",
        "Interviewer_Contact_IDs",
        "Assignment_Received_Date",
        "Assignment_Deadline",
        "Hours_Spent",
        "Deliverable_Repo_Link",
        "Prep_Notes",
        "Questions_Asked",
        "What_Went_Well_And_Gaps",
        "Thank_You_Sent",
        "Round_Outcome",
    ],
    "Offers": [
        "Offer_ID",
        "App_ID",
        "Company_Name",
        "Role",
        "Offer_Status",
        "Currency",
        "Base_Salary",
        "Variable_Bonus",
        "Joining_Relocation_Bonus",
        "Total_Equity_Grant",
        "Vesting_Years",
        "Annualized_Equity",
        "Annualized_Guaranteed_Cash",
        "Year1_Total_Comp",
        "Ongoing_Annual_Total_Comp",
        "Benefits_Notes",
        "Initial_Offer",
        "Counter_Offer_Sent",
        "Final_Offer",
        "Offer_Deadline",
        "Days_Until_Deadline",
        "Competing_Active_Apps_Notes",
    ],
    "Activity_Log": [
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
    ],
    "Gmail_Inbox_Queue": [
        "Queue_ID",
        "Review_Status",
        "Gmail_Message_ID",
        "Gmail_Thread_ID",
        "Received_Timestamp_UTC",
        "Direction",
        "Sender_Display",
        "Sender_Email",
        "Subject",
        "Matched_App_ID",
        "Match_Method",
        "Detected_Event_Type",
        "Confidence_Score",
        "Proposed_Stage",
        "Proposed_Outcome",
        "Extracted_Company",
        "Extracted_Role",
        "Action_Required",
        "Deadline_Or_Event_UTC",
        "Meeting_Link",
        "AI_Summary",
        "Gmail_Deep_Link",
    ],
}

ALLOWED_FUNCTIONS = {
    "INDEX",
    "MATCH",
    "COUNTIF",
    "COUNTIFS",
    "SUMIF",
    "SUMIFS",
    "AVERAGEIFS",
    "IF",
    "IFS",
    "AND",
    "OR",
    "IFERROR",
    "TODAY",
    "ISBLANK",
    "LEFT",
    "LEN",
    "SUM",
}

FORBIDDEN_PATTERNS = [
    (re.compile(r"\bXLOOKUP\b", re.IGNORECASE), "XLOOKUP (Excel-only)"),
    (re.compile(r"\bLET\b", re.IGNORECASE), "LET (dynamic Excel)"),
    (re.compile(r"\bLAMBDA\b", re.IGNORECASE), "LAMBDA (dynamic Excel)"),
    (re.compile(r"\bFILTER\b", re.IGNORECASE), "FILTER (Excel dynamic array mismatch)"),
    (re.compile(r"\bUNIQUE\b", re.IGNORECASE), "UNIQUE"),
    (re.compile(r"\bSORT\b", re.IGNORECASE), "SORT"),
    (re.compile(r"_xlfn\.", re.IGNORECASE), "_xlfn. Excel prefix"),
    (re.compile(r"\bTable\d+\[", re.IGNORECASE), "Structured table reference"),
]

SHEET_REF_RE = re.compile(
    r"(?:'([^']+)'|([A-Za-z_][A-Za-z0-9_]*))!\$?([A-Z]{1,3})\$?(\d+)(?::\$?([A-Z]{1,3})\$?(\d+))?"
)


def strip_string_literals(formula: str) -> str:
    """Remove double-quoted string literals so syntax/function checks ignore prose."""
    return re.sub(r'"[^"]*"', '""', formula)


def check_formula_syntax(formula: str) -> list[str]:
    """Validate parentheses, quotes, allowed functions, and forbidden patterns."""
    issues: list[str] = []
    if not formula.startswith("="):
        issues.append("Formula does not start with '='")
        return issues

    # Check balanced quotes
    if formula.count('"') % 2 != 0:
        issues.append(f"Unbalanced double quotes in formula: {formula}")
        return issues

    stripped = strip_string_literals(formula)

    # Check balanced parentheses
    depth = 0
    for ch in stripped:
        if ch == "(":
            depth += 1
        elif ch == ")":
            depth -= 1
            if depth < 0:
                issues.append(f"Unexpected ')' in formula: {formula}")
                break
    if depth != 0:
        issues.append(f"Unbalanced parentheses in formula: {formula}")

    # Forbidden patterns
    for pattern, desc in FORBIDDEN_PATTERNS:
        if pattern.search(stripped):
            issues.append(f"Forbidden {desc} found in formula: {formula}")

    # Check all function calls are in ALLOWED_FUNCTIONS
    for fn_match in re.finditer(r"\b([A-Za-z_][A-Za-z0-9_.]*)\s*\(", stripped):
        fn_name = fn_match.group(1).upper()
        if fn_name not in ALLOWED_FUNCTIONS:
            issues.append(f"Disallowed function '{fn_name}' in formula: {formula}")

    return issues


def check_cross_sheet_refs(
    formula: str,
    sheet_names: set[str],
    sheet_bounds: dict[str, tuple[int, int]],
) -> list[str]:
    """Verify every cross-sheet reference points to a valid sheet and plausible range."""
    issues: list[str] = []
    stripped = strip_string_literals(formula)
    for m in SHEET_REF_RE.finditer(stripped):
        target_sheet = m.group(1) or m.group(2)
        c1 = m.group(3)
        r1 = int(m.group(4))
        c2 = m.group(5)
        r2 = int(m.group(6)) if m.group(6) else None

        if target_sheet not in sheet_names:
            issues.append(f"Unknown sheet reference '{target_sheet}' in formula: {formula}")
            continue

        max_row, max_col = sheet_bounds[target_sheet]
        c1_idx = column_index_from_string(c1)
        if c1_idx > max_col or r1 < 1 or r1 > max(max_row, 500):
            issues.append(
                f"Out-of-bounds cell '{target_sheet}!{c1}{r1}' in formula: {formula}"
            )
        if c2 and r2:
            c2_idx = column_index_from_string(c2)
            if c2_idx > max_col or r2 < 1 or r2 > max(max_row, 500):
                issues.append(
                    f"Out-of-bounds range end '{target_sheet}!{c2}{r2}' in formula: {formula}"
                )
    return issues


def verify_workbook(xlsx_path: Path, verify_samples: bool = True) -> list[str]:
    """Run all static and dynamic checks on xlsx_path; return list of error strings."""
    errors: list[str] = []
    if not xlsx_path.exists():
        return [f"File does not exist: {xlsx_path}"]

    wb = openpyxl.load_workbook(xlsx_path, data_only=False)
    sheet_names = set(wb.sheetnames)

    # 1. Check all 9 sheets exist
    for name in REQUIRED_SHEETS:
        if name not in sheet_names:
            errors.append(f"Missing required sheet: {name}")
    if errors:
        return errors

    sheet_bounds = {name: (wb[name].max_row, wb[name].max_column) for name in wb.sheetnames}

    # 2. Check headers, freeze panes, and auto-filters
    for sheet_name, expected_headers in REQUIRED_HEADERS.items():
        ws = wb[sheet_name]
        actual_headers = [ws.cell(row=1, column=i).value for i in range(1, len(expected_headers) + 1)]
        if actual_headers != expected_headers:
            errors.append(
                f"[{sheet_name}] Header mismatch.\n  Expected: {expected_headers}\n  Actual:   {actual_headers}"
            )
        if ws.freeze_panes != "A2":
            errors.append(f"[{sheet_name}] freeze_panes expected 'A2', got {ws.freeze_panes!r}")
        if not ws.auto_filter or not ws.auto_filter.ref:
            errors.append(f"[{sheet_name}] Auto-filter is missing")

    # Dashboard & Config_Lists freeze panes
    if wb["Dashboard"].freeze_panes is None:
        errors.append("[Dashboard] freeze_panes is missing")
    if wb["Config_Lists"].freeze_panes != "A2":
        errors.append("[Config_Lists] freeze_panes expected 'A2'")

    # 3. Validate all formulas across all sheets
    formula_count = 0
    for sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        for row in ws.iter_rows():
            for cell in row:
                val = cell.value
                if isinstance(val, str) and val.startswith("="):
                    formula_count += 1
                    for issue in check_formula_syntax(val):
                        errors.append(f"[{sheet_name}!{cell.coordinate}] {issue}")
                    for issue in check_cross_sheet_refs(val, sheet_names, sheet_bounds):
                        errors.append(f"[{sheet_name}!{cell.coordinate}] {issue}")

    # 4. Validate pre-populated formula columns down to row 500
    prepop_checks: dict[str, list[int]] = {
        "Companies": [14, 15],
        "Applications": [3, 37, 38, 39, 40, 41],
        "Contacts": [4],
        "Interviews": [3, 4],
        "Offers": [3, 4, 12, 13, 14, 15, 21],
    }
    for sheet_name, cols in prepop_checks.items():
        ws = wb[sheet_name]
        for c in cols:
            for r in (2, 250, 500):
                val = ws.cell(row=r, column=c).value
                if not (isinstance(val, str) and val.startswith(f'=IF(A{r}=""')):
                    errors.append(
                        f"[{sheet_name}] Row {r} col {c} missing IF(A{r}=\"\", ...) pre-populated formula: {val!r}"
                    )

    # 5. Validate DataValidations target existing sheets/ranges
    expected_dv_sheets = {"Applications", "Contacts", "Interviews", "Offers", "Activity_Log", "Gmail_Inbox_Queue"}
    for sheet_name in expected_dv_sheets:
        ws = wb[sheet_name]
        if not ws.data_validations.dataValidation:
            errors.append(f"[{sheet_name}] No data validations found")
        for dv in ws.data_validations.dataValidation:
            if dv.type == "list" and dv.formula1:
                f1 = dv.formula1
                if f1.startswith("="):
                    for issue in check_cross_sheet_refs(f1, sheet_names, sheet_bounds):
                        errors.append(f"[{sheet_name} DataValidation {dv.sqref}] {issue}")

    # 6. Evaluate formulas with LibreOffice headless (if installed) to verify zero runtime formula errors
    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    if soffice:
        with tempfile.TemporaryDirectory() as tmpdir:
            tmp_xlsx = Path(tmpdir) / "eval.xlsx"
            cmd = [
                soffice,
                "--headless",
                "--convert-to",
                "xlsx",
                "--outdir",
                tmpdir,
                str(xlsx_path),
            ]
            res = subprocess.run(cmd, capture_output=True, text=True, check=False)
            converted = Path(tmpdir) / xlsx_path.name
            if res.returncode != 0 or not converted.exists():
                errors.append(f"LibreOffice formula evaluation failed: {res.stderr.strip()}")
            else:
                shutil.move(converted, tmp_xlsx)
                wb_eval = openpyxl.load_workbook(tmp_xlsx, data_only=True)
                err_tokens = {"#REF!", "#NAME?", "#VALUE!", "#N/A", "#DIV/0!", "#NUM!", "#NULL!", "Err:"}
                for sname in wb_eval.sheetnames:
                    ws_eval = wb_eval[sname]
                    for row in ws_eval.iter_rows():
                        for cell in row:
                            v = cell.value
                            if isinstance(v, str) and any(tok in v for tok in err_tokens):
                                errors.append(f"[Evaluated {sname}!{cell.coordinate}] Formula error value: {v!r}")

                if verify_samples:
                    dash = wb_eval["Dashboard"]
                    total_apps = dash["A6"].value
                    active_apps = dash["B6"].value
                    ghosted_cnt = dash["H6"].value
                    pending_q = dash["I6"].value
                    if total_apps != 4:
                        errors.append(f"[Sample Check] Dashboard!A6 Total Applications expected 4, got {total_apps!r}")
                    if active_apps != 3:
                        errors.append(f"[Sample Check] Dashboard!B6 Active Pipeline expected 3, got {active_apps!r}")
                    if ghosted_cnt != 1:
                        errors.append(f"[Sample Check] Dashboard!H6 Auto-Ghosted Count expected 1, got {ghosted_cnt!r}")
                    if pending_q != 1:
                        errors.append(f"[Sample Check] Dashboard!I6 Pending Gmail Queue expected 1, got {pending_q!r}")

                    apps_ws = wb_eval["Applications"]
                    if apps_ws["C2"].value != "Stripe":
                        errors.append(f"[Sample Check] Applications!C2 expected 'Stripe', got {apps_ws['C2'].value!r}")
                    if apps_ws["AK2"].value in (None, ""):
                        errors.append("[Sample Check] Applications!AK2 Eligible_Reapply_Date should not be blank for Rejected APP-001")
                    if apps_ws["AN4"].value != "LIKELY GHOSTED":
                        errors.append(f"[Sample Check] Applications!AN4 expected 'LIKELY GHOSTED', got {apps_ws['AN4'].value!r}")
                    if apps_ws["AO4"].value != "REVIEW GHOSTING":
                        errors.append(f"[Sample Check] Applications!AO4 expected 'REVIEW GHOSTING', got {apps_ws['AO4'].value!r}")

                    offers_ws = wb_eval["Offers"]
                    if offers_ws["N2"].value != 300000:
                        errors.append(f"[Sample Check] Offers!N2 Year1_Total_Comp expected 300000, got {offers_ws['N2'].value!r}")
                    if offers_ws["O2"].value != 275000:
                        errors.append(f"[Sample Check] Offers!O2 Ongoing_Annual_Total_Comp expected 275000, got {offers_ws['O2'].value!r}")

                    print(
                        f"Evaluated KPIs -> Total Apps: {total_apps}, Active: {active_apps}, "
                        f"Response Rate: {dash['C6'].value:.1%}, Interview Rate: {dash['D6'].value:.1%}, "
                        f"Offer Rate: {dash['F6'].value:.1%}, Avg Days: {dash['G6'].value:.1f}, "
                        f"Auto-Ghosted: {ghosted_cnt}, Pending Queue: {pending_q}"
                    )

    print(f"Checked {len(wb.sheetnames)} sheets and {formula_count} formulas in {xlsx_path}.")
    return errors


def main() -> None:
    parser = argparse.ArgumentParser(description="Verify Job_Search_Tracker_Master.xlsx")
    parser.add_argument(
        "--file",
        type=Path,
        default=Path("Job_Search_Tracker_Master.xlsx"),
        help="Path to workbook to verify",
    )
    parser.add_argument(
        "--no-sample-check",
        action="store_true",
        help="Skip sample data KPI value assertions (use for --blank workbooks)",
    )
    args = parser.parse_args()

    errors = verify_workbook(args.file, verify_samples=not args.no_sample_check)
    if errors:
        print(f"\nFAILED with {len(errors)} error(s):")
        for err in errors[:50]:
            print(f" - {err}")
        if len(errors) > 50:
            print(f" ... and {len(errors) - 50} more.")
        raise SystemExit(1)

    print("ALL CHECKS PASSED: Zero schema, formula, cross-sheet, or evaluation errors.")


if __name__ == "__main__":
    main()
