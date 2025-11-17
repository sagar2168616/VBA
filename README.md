✅ VBA Portfolio Project: Rule-Based Data Validation & QC Automation System

📌 Project Title: End-to-End Data Quality Control Automation System using Advanced VBA

📌 Overview

Built a full automation suite inside a single Excel workbook by structuring multiple VBA modules, each designed to execute a specific QC rule, data validation requirement, or automatic reporting task.
The goal was to eliminate human-error during data entry and drastically reduce QC time.

📌 Core Responsibilities

Designed a modular VBA architecture containing separate macros for each QC rule.

Automated 15+ validation rules, including text checks, URL verification, mandatory fields, duplicates, and formatting rules.

Integrated error-logging and auto-reporting mechanisms directly into Excel.

🚀 Major VBA Components Built

🧠 1️⃣ VBA Rule Engine – Automated Data Validation System

Created a rules-based validation toolkit using individual VBA modules.
Rules included:

✔ Field-Level Validation

Cells that must not contain numbers

Cells where periods are required

Cells where periods are NOT allowed

Cells limited to PDF hyperlink formats only

Fields that must NOT spill over into adjacent cells

Fields that must contain one value only

Mandatory fields cannot be empty

Duplicate value detection per SKU or Product ID

✔ URL Validation

Only HTTPS links allowed

Only “.pdf” extensions permitted in document link fields

Blocks broken URLs

Warns if spacing, extra characters, or invalid patterns exist

✔ Field Format Enforcement

Auto-trim whitespace

Remove illegal characters

Standardize YES/NO, TRUE/FALSE, or lists

Auto-correct lower-case or upper-case where required

🧠 2️⃣ Automated Error Logging + Helper Column

Created a dedicated column (e.g., "Error_Notes") that:

Logs every error found by the macro

Uses simple messages like "Missing Value", "Duplicate Found", "Invalid PDF", "Numbers Not Allowed"

Helps non-technical users instantly identify and correct mistakes

Ensures row-by-row transparency

📊 3️⃣ Automated Reporting – QC Summary Dashboard

Designed a VBA-driven reporting system that automatically calculates:

✔ Data Completeness Metrics

Count of filled cells per required field

Count of missing values

Count of incorrect formats

✔ Data Quality KPIs

% Fill Rate

% Missing Data

Error rate per column

Accuracy score per file

✔ Product-Level QC Extraction

Fetch which SKUs contain blank fields

Fetch which SKUs contain invalid attributes

Summary table generated automatically

✔ Report Export

Results written into a new sheet or dedicated “QC_Report” tab

Timestamp added when the report is generated

💼 Real Business Impact

⏳ Reduced QC turnaround time by 70%
(Daily 2–3 hours of manual validation reduced to < 20 minutes)

🧹 90% reduction in "execution level" errors
before the QC phase even began

📈 Improved overall product accuracy by 40%
due to early error detection & standardization

👥 Enabled non-technical teams to run QC with simple buttons
instead of large checklists or manual filtering

🔧 Technical Stack Used

Excel VBA

Dynamic column matching via Application.Match

Error handling using On Error Resume Next and IsError()

String functions (InStr, Split, Replace, Len, Trim)

Looping structures (For, For Each, Do While)

UserForms & error popups

Report automation, conditional formatting, and dictionary objects
