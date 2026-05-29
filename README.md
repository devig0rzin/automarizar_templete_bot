# Active Cases BOT Automation

Public, sanitized version of a PyQt5 desktop automation used to prepare an Excel template from an Active Cases export.

## What This App Does

- Opens a PyQt5 interface with login.
- Lets the user select an Excel export or use the `Entrada` folder.
- Filters records where `Department = BOT`.
- Copies the filtered records into a template workbook.
- Fills the reference-number column used by the template formulas.
- Saves the processed result in `Saida`.

## Privacy Notice

This repository does not include real spreadsheets, company templates, production outputs, private logos, user data, password hashes, or customer information.

## Requirements

- Windows
- Python 3.10+
- PyQt5
- Microsoft Excel installed

Install PyQt5 if needed:

```powershell
python -m pip install PyQt5
```

## Setup

1. Place your workbook template in the project root as:

```text
Template - Active Cases.xlsx
```

2. Make sure the template contains the expected base sheet used by the automation.

3. Run:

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
