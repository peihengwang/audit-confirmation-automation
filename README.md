# Automated Audit Confirmation Letter Generator

An Excel VBA portfolio project inspired by practical audit workflows. It converts structured financial data into individual, print-ready audit confirmation letters, reducing repetitive manual preparation.

## Features

- Read counterparty information and financial amounts from an Excel worksheet.
- Validate required fields, dates, and numeric amounts.
- Generate one confirmation workbook per populated input row using a reusable template.
- Automatically name output files and configure A4 printing.
- Save independent, macro-free `.xlsx` letters without overwriting existing files.

## Input data

The Dashboard contains the audited entity, audit firm, balance date, letter date, reply contact and currency. Each counterparty row contains four year-end balances (accounts receivable, advances from customers, accounts payable and advances to suppliers) and two annual transaction amounts (sales revenue and purchases). Enter zero for non-applicable amounts.

## Project files

| File or directory | Purpose |
| --- | --- |
| `AuditConfirmation.xlsm` | Runnable workbook, created once using the manual setup below; add it to the repository after testing. |
| `AuditConfirmation_Template.xlsx` | Macro-free source workbook with example inputs and letter template. |
| `src/ConfirmationGenerator.bas` | VBA source code for review and reuse. |
| `UserGuide.txt` | Setup and operating instructions. |
| `screenshots/` | Dashboard and template previews. |
| `sample_output/` | Destination for verified demonstration letters; initially contains instructions only. |

## Quick start (Windows desktop Excel)

If `AuditConfirmation.xlsm` has already been built, open it, enable macros only if you trust the file, enter the data, click **Generate Letters**, and select an empty output folder. Review the resulting letters before printing.

### Manual setup (first-time build)

1. Open `AuditConfirmation_Template.xlsx` and save a copy as `AuditConfirmation.xlsm` (Excel Macro-Enabled Workbook).
2. Press Alt+F11. In the VBA Editor, select File > Import File and import `src/ConfirmationGenerator.bas` into the new workbook.
3. Return to Dashboard. Select Developer > Insert > Button (Form Control), draw a button, and assign the `GenerateLetters` macro. Rename the button **Generate Letters**.
4. Save the workbook. Run it with the four fictional sample rows and an empty output folder.
5. Verify the output and add the saved `.xlsm` and selected sample letters to the repository.

## Implementation

The source uses one VBA module with worksheet ranges, loops, conditional checks, template copying, file naming, SaveAs and PageSetup. No external libraries or statistical models are required.

## Screenshots

### Data entry dashboard

![Dashboard](screenshots/Dashboard.png)

### Confirmation letter template

![Template](screenshots/Template.png)

## Verification

Four supplied example rows are expected to generate four output workbooks. Verify recipients, all six amounts, dates and print previews. Test an invalid amount and an existing output filename. Desktop Excel runtime testing is still required; no measured performance improvement is claimed.

## Scope and privacy

All example data are fictional. The current design assumes a calendar fiscal year ending December 31, a single currency and one row per counterparty. Combine duplicate counterparties manually before running. This is an educational prototype, not a validated audit form or an automated dispatch system. An auditor must approve the template and control the sending and receipt of confirmations. Do not publish actual client data.
