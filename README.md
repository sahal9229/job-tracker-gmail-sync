# Job Search Tracker & Gmail Sync Engine

A relational, 9-tab Google Sheets job search command center with immutable edit auditing and a 15-minute human-in-the-loop Gmail sync bridge powered by Google Apps Script.

![Google Sheets](https://img.shields.io/badge/Google%20Sheets-Native-34A853?style=flat-square)
![Apps Script](https://img.shields.io/badge/Apps%20Script-V8%20Runtime-4285F4?style=flat-square)
![Python](https://img.shields.io/badge/Python%203-openpyxl-3776AB?style=flat-square)
![AI](https://img.shields.io/badge/Gemini%20API-Rule%20Fallback-8E75B2?style=flat-square)
![Hosting](https://img.shields.io/badge/Hosting%20Cost-%240%20Serverless-0F172A?style=flat-square)

---

## Table of Contents

- [Overview & Key Capabilities](#overview--key-capabilities)
- [How It Works: Build-Time vs. Run-Time](#how-it-works-build-time-vs-run-time)
- [Repository Structure](#repository-structure)
- [Workbook Architecture (9 Tabs) & Edge Cases Handled](#workbook-architecture-9-tabs--edge-cases-handled)
- [Complete Step-by-Step Setup Guide](#complete-step-by-step-setup-guide)
- [Daily Workflow](#daily-workflow)
- [Troubleshooting & Recovery Guide](#troubleshooting--recovery-guide)

---

## Overview & Key Capabilities

Most job search spreadsheets break as soon as you apply to multiple roles at the same company, pivot roles mid-loop, get ghosted, or try to track recruiter emails automatically. This system separates **companies**, **applications**, **contacts**, **interview rounds**, **offers**, and **email triage** into a normalized 9-tab Google Sheet backed by an embedded `Code.gs` Apps Script engine.

| Specification | Value |
| :--- | :--- |
| **Workbook Tabs** | 9 tabs (`Dashboard`, `Companies`, `Applications`, `Contacts`, `Interviews`, `Offers`, `Activity_Log`, `Gmail_Inbox_Queue`, `Config_Lists`) |
| **Verified Formulas** | 9,089 Google-Sheets-safe formulas (`INDEX`, `MATCH`, `COUNTIF`, `COUNTIFS`, `AVERAGEIFS`, `IF`, `AND`, `IFERROR`, `TODAY`, `SUM`) |
| **Pre-Filled Row Ceiling** | Rows `2..500` pre-populated on data tabs (wrapped in `IF(A2="", "", ...)` so blank rows stay clean) |
| **Background Email Polling** | Every 15 minutes via `setupFifteenMinuteTrigger` (`syncJobEmailsToQueue`) |
| **Email Intelligence** | Gemini API structured JSON extraction (`GEMINI_API_KEY`) with automatic built-in rule-based fallback (`classifyEmailRuleBased_`) |
| **Audit & Safety** | Immutable `Activity_Log` via `onEdit` + human-in-the-loop `Gmail_Inbox_Queue` (`Pending Review` → `Approved` → `Auto-Logged`) |
| **Cloud Hosting & Auth** | \$0 serverless execution on Google's infrastructure; native container-bound Apps Script OAuth (no 7-day external test-mode token expiry) |

---

## How It Works: Build-Time vs. Run-Time

```mermaid
flowchart LR
    subgraph BuildTime["Build-Time (Local, One-Time)"]
        B1["build_job_tracker.py<br/>(openpyxl generator)"] --> B2["Job_Search_Tracker_Master.xlsx<br/>(9 tabs, 9,089 formulas)"]
        B2 --> B3["verify_workbook.py<br/>(syntax + LibreOffice eval)"]
        B3 -. "Optional CLI" .-> B4["upload_to_sheets.py<br/>(Drive API convert)"]
    end

    subgraph RunTime["Run-Time (Google Cloud, 24/7)"]
        R1["Native Google Sheet<br/>(Dashboard + 8 Data/Config Tabs)"]
        R2["apps_script/Code.gs<br/>(onOpen, onEdit, 15-Min Trigger)"]
        R3["Gmail Inbox & Sent<br/>(JobSearch label, ATS & Company Domains)"]
        R4["Gemini API<br/>(JSON Extractor + Rule Fallback)"]

        R1 -- "Manual edit on Applications" --> R2
        R2 -- "Appends Auto_onEdit row" --> R1
        R3 -- "syncJobEmailsToQueue (15m)" --> R2
        R2 -- "Cleaned text + .ics signal" --> R4
        R4 -- "Structured event JSON" --> R2
        R2 -- "Inbound -> Gmail_Inbox_Queue<br/>Outbound -> Activity_Log" --> R1
        R1 -- "applyApprovedQueueUpdates" --> R2
    end

    B2 -- "Upload & Save as Google Sheets" --> R1
    B4 -- "Auto-convert to Google Sheet" --> R1
```

> [!NOTE]
> **Why do Python files and `.venv/` exist in this repository?**
> - **Build-Time (Local, One-Time):** `build_job_tracker.py` and `verify_workbook.py` exist strictly to programmatically generate the `.xlsx` template with 9,089 verified formulas, dropdown validations, and conditional formatting—eliminating manual formula-dragging errors.
> - **Run-Time (Cloud, 24/7):** Once you upload and convert the workbook into a **native Google Sheet** and attach `apps_script/Code.gs`, **Python is no longer needed**. All dashboard metrics, `onEdit` audit logging, and 15-minute Gmail syncs run 100% on Google's servers even when your computer is turned off.

---

## Repository Structure

| File / Folder | Purpose | Required for Daily Tracking? |
| :--- | :--- | :--- |
| `build_job_tracker.py` | Generates `Job_Search_Tracker_Master.xlsx` (4 sample rows by default, or clean copy with `--blank`) | **No** (one-time build tool) |
| `verify_workbook.py` | Validates tab names, headers, formula syntax, cross-sheet refs, data validations, and LibreOffice evaluation | **No** (one-time build check) |
| `Job_Search_Tracker_Master.xlsx` | Generated workbook ready to upload and convert to Google Sheets | **No** (delete/archive after converting to native Google Sheet) |
| `apps_script/Code.gs` | Companion Apps Script (`onOpen`, `onEdit`, `syncJobEmailsToQueue`, `applyApprovedQueueUpdates`, `setupFifteenMinuteTrigger`) | **Yes** (paste into **Extensions → Apps Script** inside your Google Sheet) |
| `upload_to_sheets.py` | Optional CLI uploader using `google-api-python-client` to upload and auto-convert `.xlsx` to Google Sheets | **No** (optional alternative to manual Drive upload) |
| `.venv/` | Local Python virtual environment containing `openpyxl` and Google Drive API client packages | **No** (local build environment only) |
| `README.md` | Setup, architecture, daily workflow, and troubleshooting documentation | Reference only |

---

## Workbook Architecture (9 Tabs) & Edge Cases Handled

### 9-Tab Summary

| Tab | Role | Key Computed / Automated Behavior |
| :--- | :--- | :--- |
| **`Dashboard`** | Executive overview & daily action queue (read-only) | KPIs, Stage Conversion Funnel, Source Channel ROI, Resume A/B Test table, Daily `"NEEDS ACTION"` queue (`ACTION` / `CLEAR`) |
| **`Companies`** | Parent company directory (1-to-many with `Applications`) | Stores `Primary_Domain` for Gmail matching, `Reapply_Cooldown_Months`, and live `Total_Applications` / `Active_Applications` counts |
| **`Applications`** | Core pipeline (1 row per role attempt) | Lookup `Company_Name` (`"Confidential / TBD"` fallback), `Eligible_Reapply_Date`, `Days_To_First_Response`, `Days_Since_Activity`, `Auto_Ghost_Flag`, `Action_Alert` |
| **`Contacts`** | Recruiters, hiring managers, referrers, agency partners | Auto-resolves `Company_Name` from `Company_ID`; `Email` used by Gmail entity resolution |
| **`Interviews`** | Multi-round schedule, panels, timezones, and take-homes | Auto-resolves `Company_Name` & `Current_Role` from `App_ID`; preserves rescheduled slots via separate rows |
| **`Offers`** | Compensation breakdown & offer deadlines | Computes `Annualized_Equity`, `Annualized_Guaranteed_Cash`, `Year1_Total_Comp`, `Ongoing_Annual_Total_Comp`, `Days_Until_Deadline` |
| **`Activity_Log`** | Append-only immutable audit trail | Populated automatically by `onEdit` (`Auto_onEdit`) and `Code.gs` (`Gmail_Bridge`), plus `Manual` notes |
| **`Gmail_Inbox_Queue`** | Human-in-the-loop email staging queue | Stages parsed inbound emails as `Pending Review` with `Matched_App_ID` dropdown, `Match_Method`, AI summary, and Gmail deep link |
| **`Config_Lists`** | Single source of truth for dropdowns & sync rules | Enum lists (`A:W`), settings (`Y:Z`), `ATS_Domains_Allowlist` (`AB`), `Noise_Blocklist_Keywords` (`AC`), `Resume_Versions` (`AE:AH`) |

<details>
<summary><strong>Expand Full Column Schema Across All Data Tabs</strong></summary>

- **`Companies` (`A:O`, 15 cols):** `Company_ID`, `Company_Name`, `Primary_Domain`, `Website`, `Industry`, `Company_Stage_Size`, `HQ_Location`, `Target_Office`, `Tech_Stack`, `Reapply_Cooldown_Months`, `Culture_Green_Red_Flags`, `Glassdoor_Blind_Notes`, `Recent_News_Funding`, `Total_Applications`, `Active_Applications`
- **`Applications` (`A:AQ`, 43 cols):** `App_ID`, `Company_ID`, `Company_Name`, `Recruiting_Agency`, `Attempt_Number`, `Previous_App_ID`, `Applied_Role`, `Current_Role`, `Seniority_Level`, `Department_Team`, `Work_Mode`, `Location`, `Company_Timezone`, `Job_URL`, `JD_Snapshot_Link_or_Notes`, `Portal_Platform`, `Portal_URL`, `Source_Channel`, `Referrer_Contact_ID`, `Referral_Status`, `Resume_Version_ID`, `Cover_Letter_Version`, `Portfolio_Link`, `Custom_QA_Notes`, `Stage_Reached`, `Outcome_Status`, `Rejection_Or_Withdrawal_Reason`, `Priority_Score`, `Listed_Comp_Range`, `Stated_Salary_Expectation`, `Date_Added`, `Date_Applied`, `First_Response_Date`, `Last_Activity_Date`, `Next_FollowUp_Date`, `On_Hold_Recheck_Date`, `Eligible_Reapply_Date`, `Days_To_First_Response`, `Days_Since_Activity`, `Auto_Ghost_Flag`, `Action_Alert`, `Gmail_Thread_ID`, `Gmail_Deep_Link`
- **`Contacts` (`A:M`, 13 cols):** `Contact_ID`, `Full_Name`, `Company_ID`, `Company_Name`, `Role_Type`, `Job_Title`, `Email`, `LinkedIn_URL`, `Phone`, `Warmth_Level`, `Last_Outreach_Date`, `Next_FollowUp_Date`, `Outreach_Notes`
- **`Interviews` (`A:W`, 23 cols):** `Interview_ID`, `App_ID`, `Company_Name`, `Current_Role`, `Round_Number`, `Round_Type`, `Round_Status`, `Scheduled_Date_UTC`, `Scheduled_Time_UTC`, `Interviewer_Timezone`, `Local_DateTime_Display`, `Duration_Mins`, `Meeting_Link`, `Interviewer_Contact_IDs`, `Assignment_Received_Date`, `Assignment_Deadline`, `Hours_Spent`, `Deliverable_Repo_Link`, `Prep_Notes`, `Questions_Asked`, `What_Went_Well_And_Gaps`, `Thank_You_Sent`, `Round_Outcome`
- **`Offers` (`A:V`, 22 cols):** `Offer_ID`, `App_ID`, `Company_Name`, `Role`, `Offer_Status`, `Currency`, `Base_Salary`, `Variable_Bonus`, `Joining_Relocation_Bonus`, `Total_Equity_Grant`, `Vesting_Years`, `Annualized_Equity`, `Annualized_Guaranteed_Cash`, `Year1_Total_Comp`, `Ongoing_Annual_Total_Comp`, `Benefits_Notes`, `Initial_Offer`, `Counter_Offer_Sent`, `Final_Offer`, `Offer_Deadline`, `Days_Until_Deadline`, `Competing_Active_Apps_Notes`
- **`Activity_Log` (`A:K`, 11 cols):** `Log_ID`, `Timestamp_UTC`, `App_ID`, `Company_Name`, `Event_Type`, `Old_Value`, `New_Value`, `Source`, `Gmail_Message_ID`, `Gmail_Deep_Link`, `Notes`
- **`Gmail_Inbox_Queue` (`A:V`, 22 cols):** `Queue_ID`, `Review_Status`, `Gmail_Message_ID`, `Gmail_Thread_ID`, `Received_Timestamp_UTC`, `Direction`, `Sender_Display`, `Sender_Email`, `Subject`, `Matched_App_ID`, `Match_Method`, `Detected_Event_Type`, `Confidence_Score`, `Proposed_Stage`, `Proposed_Outcome`, `Extracted_Company`, `Extracted_Role`, `Action_Required`, `Deadline_Or_Event_UTC`, `Meeting_Link`, `AI_Summary`, `Gmail_Deep_Link`
- **`Config_Lists` Settings & Lists:**
  - `Setting_Key` / `Setting_Value` (`Y:Z`): `Ghosting_Threshold_Days = 21`, `Default_Cooldown_Months = 6`, `Gmail_Sync_Label = "JobSearch"`, `Gmail_Lookback_Days = 7`
  - `ATS_Domains_Allowlist` (`AB`): `greenhouse.io`, `lever.co`, `myworkday.com`, `ashbyhq.com`, `smartrecruiters.com`, `icims.com`, `hackerrank.com`, `codility.com`
  - `Noise_Blocklist_Keywords` (`AC`): `jobs for you`, `new jobs matching`, `job alert`, `daily digest`, `recommended jobs`, `unsubscribe`
  - `Resume_Versions` (`AE:AH`): `Resume_Version_ID`, `Target_Role_Family`, `File_Link`, `Key_Changes_Notes`

</details>

### Real-World Edge Cases Handled by Design

- **Multiple Roles at the Same Company + `Ambiguous_Multi_Role` Guard:** `resolveApplicationMatch_` matches by `Gmail_Thread_ID` → `Contacts!Email` → `Companies!Primary_Domain`. If a company has **2+ `Active` applications** and `disambiguateRole_` cannot uniquely pick one role from the title/subject, `Code.gs` sets `Match_Method = "Ambiguous_Multi_Role"` and leaves `Matched_App_ID` blank for human selection—**never auto-rejecting multiple roles**.
- **Re-Applications After Cooldown:** Tracks `Attempt_Number` and `Previous_App_ID` on `Applications`. When `Outcome_Status = "Rejected"`, `Eligible_Reapply_Date` automatically adds `Companies!Reapply_Cooldown_Months * 30` days (falling back to `Config_Lists!Default_Cooldown_Months`) to `Last_Activity_Date`.
- **Mid-Process Role Pivots:** Keeps `Applied_Role` immutable while tracking `Current_Role` separately. Editing `Current_Role` triggers `onEdit` to log a `ROLE_PIVOT` entry in `Activity_Log`, and `Interviews` / `Offers` display `Current_Role`.
- **Separated `Stage_Reached` vs. `Outcome_Status`:** Funnel KPIs and conversion tables compute exclusively from `Stage_Reached` (`Lead`, `Applied`, `Screening`, `OA/Assessment`, `Technical`, `Hiring Manager`, `Final`, `Offer`), preserving true stage conversion rates even after an application becomes `Rejected` or `Withdrawn`.
- **Auto-Ghosting Detection & `On Hold` Rechecks:** Active applications with `Days_Since_Activity >= Config_Lists!Ghosting_Threshold_Days` (`21` by default) trigger `Auto_Ghost_Flag = "LIKELY GHOSTED"`. `Action_Alert` evaluates priority alerts in order: `"OVERDUE FOLLOW-UP"` → `"RECHECK ON-HOLD"` → `"REVIEW GHOSTING"` → `"OK"`.
- **Expired/404 JDs, Agencies & Confidential Roles:** `JD_Snapshot_Link_or_Notes` archives requirements before links expire; `Recruiting_Agency` separates staffing partners from the hiring company; blank `Company_ID` gracefully renders `"Confidential / TBD"`.
- **Non-Destructive Interview Reschedules, Panels, Timezones & Take-Homes:** `Interviews` tracks `Scheduled_Date_UTC`, `Scheduled_Time_UTC`, `Interviewer_Timezone`, `Local_DateTime_Display`, `Interviewer_Contact_IDs`, and take-home deliverables (`Assignment_Received_Date`, `Assignment_Deadline`, `Hours_Spent`, `Deliverable_Repo_Link`). Rescheduled slots stay intact with `Round_Status = "Rescheduled"` while the new slot is added as a new `Scheduled` row.
- **Normalized Offer Compensation:** `Offers` calculates `Annualized_Equity`, `Annualized_Guaranteed_Cash`, `Year1_Total_Comp`, `Ongoing_Annual_Total_Comp`, and `Days_Until_Deadline` (highlighting `<= 7` days in red).
- **Email Hygiene & Idempotency:** `syncJobEmailsToQueue` deduplicates via a `Set` of `Gmail_Message_ID`s loaded from both `Gmail_Inbox_Queue` and `Activity_Log`, drops marketing/digest noise (`List-Unsubscribe` + `Noise_Blocklist_Keywords`), converts HTML-only ATS emails (`htmlToPlainText_`), strips quoted reply chains (`stripQuotedReplies_`), detects `.ics` / calendar subjects (`detectCalendarInvite_`), and auto-logs matched `Outbound` replies directly to `Activity_Log`.

---

## Complete Step-by-Step Setup Guide

### Step 1: Generate & Verify the Workbook Locally

Run from the workspace root using the provided `.venv`:

```bash
# Option A: Build with 4 realistic sample applications to inspect Dashboard KPIs & edge cases
.venv/bin/python build_job_tracker.py
.venv/bin/python verify_workbook.py

# Option B: Build a clean blank copy (no sample rows) for your real job search
.venv/bin/python build_job_tracker.py --blank --output Job_Search_Tracker_Blank.xlsx
.venv/bin/python verify_workbook.py --file Job_Search_Tracker_Blank.xlsx --no-sample-check
```

**Checkpoint:** `verify_workbook.py` prints `Checked 9 sheets and 9089 formulas` followed by `ALL CHECKS PASSED: Zero schema, formula, cross-sheet, or evaluation errors.`

---

### Step 2: Upload & Convert to a Native Google Sheet

**Recommended Path (Manual Drive Upload):**
1. Open [Google Drive](https://drive.google.com/) and drag-and-drop `Job_Search_Tracker_Master.xlsx` (or `Job_Search_Tracker_Blank.xlsx`).
2. Double-click the uploaded `.xlsx` file to open it in preview/Office-compatibility mode.
3. Click **File → Save as Google Sheets** (a new browser tab opens with the converted native Google Sheet).
4. **Delete the original `.xlsx` file in Google Drive** immediately so you never accidentally edit the unconverted file.
5. In the converted Google Sheet, open **File → Settings**, verify your **Locale** and **Time zone**, and click **Save settings** so `TODAY()` and date alerts stay aligned with your local day.

> [!WARNING]
> Do **not** skip **File → Save as Google Sheets**. Apps Script triggers (`onOpen`, `onEdit`, 15-minute sync) and live Google Sheets features will not work reliably on a raw `.xlsx` file in Drive.

<details>
<summary><strong>Optional CLI Alternative: <code>upload_to_sheets.py</code></strong></summary>

If you prefer uploading via the Google Drive API (`credentials.json` OAuth Desktop client or `--service-account` / `GOOGLE_APPLICATION_CREDENTIALS`):

```bash
.venv/bin/python upload_to_sheets.py --file Job_Search_Tracker_Blank.xlsx --name "Job Search Tracker"
```

Optional flags: `--folder-id <DRIVE_FOLDER_ID>`, `--credentials <path>`, `--token <path>`, `--service-account <path>`. The script uploads with `mimeType="application/vnd.google-apps.spreadsheet"` and prints the converted Sheet URL.

</details>

**Checkpoint:** The document icon in your browser tab is the green Google Sheets icon (with **no `.XLSX` badge** next to the title), and **Extensions → Apps Script** is visible in the menu bar.

---

### Step 3: Create the Gmail Label & Optional ATS Filter

1. In Gmail, create a label named **`JobSearch`** (exact spelling and casing to match `Config_Lists!Gmail_Sync_Label`).
2. *(Optional)* Create a Gmail filter (**Settings → Filters and Blocked Addresses → Create a new filter**) using the **Has the words** field below, and set the action to **Apply the label: `JobSearch`**:

<details>
<summary><strong>Ready-to-Paste Gmail ATS Filter Query</strong></summary>

```text
from:(greenhouse.io OR lever.co OR myworkday.com OR ashbyhq.com OR smartrecruiters.com OR icims.com OR hackerrank.com OR codility.com)
```

*(Tip: `Code.gs` already searches `ATS_Domains_Allowlist`, `Companies!Primary_Domain`, `Contacts!Email`, tracked threads, and `label:"JobSearch"` automatically—applying the `JobSearch` label is especially helpful for recruiter outreach from personal or third-party domains.)*

</details>

**Checkpoint:** The `JobSearch` label appears in your Gmail left sidebar.

---

### Step 4: Install `apps_script/Code.gs`

1. In your native Google Sheet, click **Extensions → Apps Script**.
2. In the editor (`Code.gs`), select all and delete the default `function myFunction() {}` placeholder.
3. Paste the entire contents of [`apps_script/Code.gs`](apps_script/Code.gs).
4. Rename the Apps Script project (top left, e.g., `Job Tracker Engine`) and press **`Ctrl+S`** (or **`Cmd+S`**) to save.

> [!IMPORTANT]
> **Multi-Account Browser Bug (`"Sorry, unable to open the file at this time."`)**
> If you are signed into multiple Google accounts in Chrome (e.g., personal + work) and clicking **Extensions → Apps Script** throws `"Sorry, unable to open the file at this time."`, open an **Incognito Window**, sign in **only** to the Google account that owns the spreadsheet, open the Sheet, and complete Steps 4–7 there.

**Checkpoint:** The Apps Script editor saves cleanly with no red syntax errors and lists functions including `onOpen`, `onEdit`, `syncJobEmailsToQueue`, `applyApprovedQueueUpdates`, and `setupFifteenMinuteTrigger`.

---

### Step 5: Configure Gemini API Key *(Optional)*

1. In the Apps Script editor, click **Project Settings** (gear icon on the left).
2. Scroll to **Script Properties → Add script property**:
   - **Property:** `GEMINI_API_KEY` | **Value:** your Google AI Studio Gemini API key
   - *(Optional)* **Property:** `GEMINI_MODEL` | **Value:** `gemini-2.5-flash` (default if omitted)
3. Click **Save script properties**.

> [!TIP]
> Skipping `GEMINI_API_KEY` is completely supported. When no key is configured (or if an API call fails), `extractEmailIntelligence_` automatically falls back to `classifyEmailRuleBased_` using keyword heuristics and `.ics` calendar detection.

**Checkpoint:** `GEMINI_API_KEY` appears under **Script Properties** (if configured).

---

### Step 6: Authorize & Activate the 15-Minute Background Sync

1. Return to your Google Sheet browser tab and **reload the page**. Wait **5–10 seconds** for `onOpen` to add the **`Job Tracker`** menu at the top right of the menu bar.
2. Click **Job Tracker → Sync Gmail Now**.
3. Complete the one-time Google authorization prompt:
   - Click **OK / Continue** → choose your Google account → click **Advanced → Go to [Project Name] (unsafe) → Allow**.
4. **Click `Job Tracker → Sync Gmail Now` a second time.**
5. Click **Job Tracker → Setup 15-Min Gmail Trigger**.

> [!IMPORTANT]
> **Two-Click Authorization Rule:** In Google Sheets, the **first** click on **Job Tracker → Sync Gmail Now** only triggers the OAuth consent dialog and aborts before running the function. You **must** click **Job Tracker → Sync Gmail Now** a **second time** after clicking **Allow** for the actual sync to execute.

**Checkpoint:** A toast notification in the bottom-right reads `"15-minute Gmail sync trigger installed for syncJobEmailsToQueue."`, and in Apps Script → **Triggers** (clock icon) you see a time-driven trigger running every 15 minutes.

---

### Step 7: Run the 3-Point Live Smoke Test

1. **Test `onEdit` Audit Logging:** On `Applications`, change `Stage_Reached` on a test row (or one of the sample rows, e.g., `APP-003` from `Screening` to `Technical`). Open `Activity_Log` and verify a new row with `Source = "Auto_onEdit"` and `Event_Type = "STAGE_CHANGE"` was appended automatically, and `Last_Activity_Date` updated.
2. **Test Gmail Ingestion:** Apply your `JobSearch` label to one recent job-related email (within the past 7 days, matching `Gmail_Lookback_Days = 7`), click **Job Tracker → Sync Gmail Now**, and verify the message appears in `Gmail_Inbox_Queue` with `Review_Status = "Pending Review"`.
3. **Test 1-Click Approval:** On that new `Gmail_Inbox_Queue` row, confirm or select a valid `Matched_App_ID`, set `Review_Status` to **`Approved`**, and click **Job Tracker → Apply Approved Queue Updates**. Confirm `Review_Status` switches to **`Auto-Logged`**, `Applications` updates, and a `Gmail_Bridge` entry appears in `Activity_Log`.
4. **Personalize & Finish:** Populate your real resume versions in `Config_Lists!AE:AH` (`Resume_Versions`), adjust `Ghosting_Threshold_Days` or `Gmail_Lookback_Days` in `Config_Lists!Y:Z` if desired, and if you used an Incognito window for setup, close it and return to your normal Chrome profile.

---

## Daily Workflow

### Adding a New Application (< 60 Seconds)
1. If it is a new company, add a row in `Companies` (`Company_ID`, `Company_Name`, `Primary_Domain`—e.g. `stripe.com`—and `Reapply_Cooldown_Months`).
2. In `Applications`, fill the **minimum required fields**: `App_ID` (e.g., `APP-005`), `Company_ID`, `Applied_Role`, `Current_Role`, `Source_Channel`, `Resume_Version_ID`, `Stage_Reached` (`Applied`), `Outcome_Status` (`Active`), `Date_Applied`, and `Last_Activity_Date`.
3. Optional fields to capture while the posting is still live: `JD_Snapshot_Link_or_Notes` (paste key requirements in case the link 404s later), `Portal_Platform`, `Recruiting_Agency`, `Referrer_Contact_ID`, and `Next_FollowUp_Date`.

### 2-Minute Daily Inbox Triage
1. Open `Gmail_Inbox_Queue` and filter/scan rows where `Review_Status = "Pending Review"`.
2. For any row marked `Match_Method = "Ambiguous_Multi_Role"` or `"Unmatched"`, inspect `Subject`, `AI_Summary`, and the clickable `Gmail_Deep_Link`, then choose the correct `Matched_App_ID` from the dropdown.
3. Adjust `Proposed_Stage` or `Proposed_Outcome` if needed, then set `Review_Status` to **`Approved`** (or **`Dismissed`** for irrelevant emails).
4. Click **Job Tracker → Apply Approved Queue Updates**. All `Approved` rows update `Applications`, append to `Activity_Log`, and lock as `Auto-Logged`.

### Weekly Pipeline Review
1. Check `Dashboard` **Daily "Needs Action" Queue** (`F8:I15`) for any row showing **`ACTION`**: overdue follow-ups, `LIKELY GHOSTED` apps (`>= 21` days inactive), `On Hold` rechecks, upcoming interviews (7d), and expiring offers (7d).
2. Inspect the **Conversion Funnel** (`A8:D17`) to spot where applications drop off (`Applied → Screening` vs. `Technical → Final`), and compare **Source Channel ROI** and **Resume A/B Test Performance** to double down on top-converting channels and resume versions.

---

## Troubleshooting & Recovery Guide

### 1. `"Sorry, unable to open the file at this time."` when opening **Extensions → Apps Script**
- **Cause:** Chrome multi-account session conflict. Google Drive/Apps Script URLs embed an account index (`authuser=0`, `authuser=1`), which mismatches when multiple Google accounts are signed in simultaneously.
- **Fix:**
  1. Open an **Incognito / Private** browser window.
  2. Sign in **only** with the Google account that owns the spreadsheet.
  3. Open the Google Sheet, run **Extensions → Apps Script**, paste `Code.gs`, authorize the script, and set up the trigger.
  4. Once authorized, close the Incognito window—normal Sheet usage and the 15-minute background trigger will work seamlessly in your regular browser.

### 2. **Extensions → Apps Script** is missing or formulas don't behave as expected
- **Cause:** You are viewing the raw `.xlsx` file in Drive instead of a converted native Google Sheet.
- **Fix:**
  1. In the open file, click **File → Save as Google Sheets**.
  2. Wait for the converted native Google Sheet to open in a new tab (no `.XLSX` badge next to the title).
  3. Return to Google Drive and delete the original `.xlsx` copy so you don't reopen it by mistake.

### 3. The **`Job Tracker`** custom menu does not appear after reloading
- **Cause:** `onOpen()` can take 5–10 seconds after page load, `Code.gs` wasn't saved, or `onOpen()` encountered a syntax error when pasting.
- **Fix:**
  1. Reload the Google Sheet and wait 10 seconds before checking the menu bar (to the right of **Help**).
  2. Open **Extensions → Apps Script**, verify `function onOpen()` exists in `Code.gs`, and click the **Save** icon.
  3. In the Apps Script toolbar, select `onOpen` from the function dropdown and click **Run** to confirm no errors appear in the **Execution log** (note: `SpreadsheetApp.getUi()` only renders inside an open Sheet, so reload the Sheet tab afterward).

### 4. Clicking **Job Tracker → Sync Gmail Now** prompted for permissions, then nothing happened
- **Cause:** Google Apps Script aborts the initial invocation when presenting the OAuth authorization dialog; granting permissions does not retroactively execute that click.
- **Fix:**
  1. After clicking **Allow**, click **Job Tracker → Sync Gmail Now** a **second time**.
  2. Look for the bottom-right toast notification confirming how many emails were queued or auto-logged.

### 5. `syncJobEmailsToQueue` finishes with `0 queued` even though matching emails exist
- **Cause:** One of four common filters excluded the email:
  1. The email is older than `Config_Lists!Gmail_Lookback_Days` (default `7` days).
  2. The `Gmail_Message_ID` already exists in `Gmail_Inbox_Queue` or `Activity_Log` (idempotency guard prevents reprocessing).
  3. `isMarketingNoise_` flagged it because it carried `List-Unsubscribe` + `Precedence: bulk/list` headers or matched `Config_Lists!Noise_Blocklist_Keywords` (and wasn't on a tracked `Gmail_Thread_ID`).
  4. The Gmail label name didn't match `Config_Lists!Gmail_Sync_Label` (`JobSearch`) and the sender wasn't in `ATS_Domains_Allowlist`, `Companies!Primary_Domain`, or `Contacts!Email`.
- **Fix:**
  1. Temporarily increase `Config_Lists!Gmail_Lookback_Days` (e.g., to `14` or `30`) if backfilling older threads.
  2. Ensure the Gmail label is spelled `JobSearch` (matching `Config_Lists!Z4`) or add the company's `Primary_Domain` to `Companies`.
  3. Open **Extensions → Apps Script → Executions** to inspect `Logger.log` output (`Threads=..., Queued=..., AutoLogged=...`).

### 6. Gemini API errors or `GEMINI_API_KEY` issues
- **Cause:** Invalid/expired `GEMINI_API_KEY`, rate limit (`HTTP 429`), or unsupported model name in `GEMINI_MODEL`.
- **Fix:**
  1. `Code.gs` catches Gemini errors (`Logger.log("Gemini API fallback triggered: " + err)`) and automatically falls back to `classifyEmailRuleBased_`, so sync continues without crashing.
  2. To restore AI extraction, check **Project Settings → Script Properties** in Apps Script, verify `GEMINI_API_KEY` has no leading/trailing spaces, and ensure `GEMINI_MODEL` is either unset (defaults to `gemini-2.5-flash`) or set to a valid Gemini model ID.

### 7. **Apply Approved Queue Updates** skips a row marked `Approved`
- **Cause:** `applyApprovedQueueUpdates()` requires `Matched_App_ID` to match an existing `App_ID` on `Applications` (`skippedMissingApp`). Rows flagged `Ambiguous_Multi_Role` or `Unmatched` intentionally leave `Matched_App_ID` blank.
- **Fix:**
  1. Look at the toast message (`Skipped N row(s) missing a valid Matched_App_ID.`).
  2. In `Gmail_Inbox_Queue`, select the valid `App_ID` in the `Matched_App_ID` column (or add the new application to `Applications` first if it's a brand-new `Unmatched` lead).
  3. Leave `Review_Status` as `Approved` and run **Job Tracker → Apply Approved Queue Updates** again.

### 8. `onEdit` did not log a change to `Activity_Log`
- **Cause:**
  1. The edited column wasn't one of the three watched columns (`Stage_Reached`, `Outcome_Status`, `Current_Role`) on `Applications`.
  2. `App_ID` (Column `A`) on that row was blank when the edit occurred.
  3. The change was made programmatically by a script/import rather than an interactive user edit (Google Apps Script `onEdit` only fires on user UI edits; `applyApprovedQueueUpdates` writes directly to `Activity_Log` itself).
- **Fix:**
  1. Always enter `App_ID` in Column `A` before setting `Stage_Reached` or `Outcome_Status`.
  2. For edits to other fields (notes, dates), `Activity_Log` is intentionally kept clean; add a `Manual` / `FOLLOW_UP` or `NOTE` row if you want a custom log entry.

### 9. `Auto_Ghost_Flag` or `TODAY()` action alerts look a day off
- **Cause:** The Google Sheet's spreadsheet time zone (**File → Settings → Time zone**) differs from your local time zone, or `Last_Activity_Date` was entered as text instead of a date value.
- **Fix:**
  1. Check **File → Settings → Time zone** and save your local time zone.
  2. Double-click the `Last_Activity_Date` cell—if a mini calendar date-picker pops up, it is a valid date; if not, re-enter it in `YYYY-MM-DD` format.

### 10. Re-running **Setup 15-Min Gmail Trigger** or checking background runs
- **Cause:** Uncertainty about duplicate triggers or whether background runs are succeeding.
- **Fix:**
  1. Running **Job Tracker → Setup 15-Min Gmail Trigger** automatically deletes any existing `syncJobEmailsToQueue` triggers before creating a fresh 15-minute trigger, so duplicates never accumulate.
  2. View run history anytime under **Extensions → Apps Script → Executions** (list icon) and active triggers under **Triggers** (clock icon).
