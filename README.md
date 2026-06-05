# Template BOT Automation

Public, sanitized version of a PyQt5 desktop automation used to prepare Excel templates from operational exports.

## What This App Does

- Opens a PyQt5 interface with login.
- Lets the user select an Excel export or use the `Entrada` folder.
- Supports multiple process flows from the UI.
- Copies filtered records into template workbooks.
- Fills reference-number columns used by existing Excel formulas.
- Saves the processed result in `Saida`.

Included process examples:

- Active Cases Fintech MX
- Broken Promise MX
- Active Cases Santander
- PTP Overview MX with Google Sheets upload

## Privacy Notice

This repository does not include real spreadsheets, company templates, production outputs, private logos, user data, real password hashes, executable builds, Google service-account credentials, spreadsheet IDs, or customer information.

## Requirements

- Windows
- Python 3.10+
- PyQt5
- openpyxl
- google-api-python-client
- google-auth
- Microsoft Excel installed

Install dependencies if needed:

```powershell
python -m pip install -r requirements.txt
```

## Setup

1. Place your workbook templates in the project root using the names expected by `Codigos/automatizar_template_bot.py`.

2. Make sure each template contains the expected sheets used by its PowerShell worker script.

3. For Google Sheets upload, create:

```text
Codigos\data\google_service_account.json
```

Do not commit this file. Set the spreadsheet id in your environment:

```powershell
$env:GOOGLE_SHEETS_SPREADSHEET_ID="your_spreadsheet_id_here"
```

4. Run:

```powershell
python .\Codigos\interface_active_cases.py
```

Or double-click:

```text
ABRIR SISTEMA - ACTIVE CASES BOT.cmd
```

## Demo Login

```text
User: admin
Password: ChangeMe123!
```

Change this before using the application in any real environment.

## Test Commands

```powershell
python .\Codigos\interface_active_cases.py --login-test
python .\Codigos\interface_active_cases.py --smoke-test
python .\Codigos\interface_active_cases.py --preview login
python .\Codigos\interface_active_cases.py --preview operations
```
