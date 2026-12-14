# RDA Intercompañías

**Intercompany Reconciliation Automation: from SAP screens to an Excel reconciliation package.** A Windows desktop app that downloads vendor and customer data from SAP, cross-references it, and builds one reconciliation workbook per company code.

![Python](https://img.shields.io/badge/Python-3-3776AB?logo=python&logoColor=white)
![Windows](https://img.shields.io/badge/Windows-desktop-0078D6?logo=windows&logoColor=white)
![SAP GUI Scripting](https://img.shields.io/badge/SAP%20GUI-Scripting-0FAAFF?logo=sap&logoColor=white)
![pandas](https://img.shields.io/badge/pandas-150458?logo=pandas&logoColor=white)
![PyInstaller](https://img.shields.io/badge/packaged%20with-PyInstaller-informational)
![GUI](RDA_Intercompanias/src/assets/screenshot_GUI_intercompany1.png)
![GUI](RDA_Intercompanias/src/assets/screenshot_GUI_intercompany2.png)

## Why it exists

Intercompany reconciliation meant running the same SAP reports company by company, copying document numbers from one transaction into the next, and stitching the exports together in Excel before any analysis could start. This tool automates that chain, so the team spends its time resolving differences instead of gathering data.

> **MANUAL PROCESS: 3 weeks → AUTOMATED: ~1.5 hrs (ALL LEGAL ENTITIES)**

## At a glance

| | |
|---|---|
| **Input** | 5 SAP extracts per company code, plus reference catalogs |
| **Output** | One Excel workbook per company code, with 8 tabs and vendor and customer matrices |
| **Users** | Non-technical finance staff; 15+ Tax team members trained |
| **Scale** | Multiple company codes per run; assessed for expansion to the CARICAM region |
| **Runs as** | Desktop GUI, packaged as a Windows executable (no Python install needed) |
| **Codebase** | ~3k lines of Python, Model-View-Controller |
| **Timeline** | December 2025 to May 2026 |

## Highlights

- 🖱️ **Two clicks.** One downloads from SAP, one consolidates. No scripting knowledge required.
- 🔗 **Chained extractions, zero copy-paste.** Document numbers from the vendor and customer reports are deduplicated and fed straight into the G/L line item query.
- 🧱 **Built for high volumes.** Large companies use a chunked mode: G/L downloads are split into configurable document blocks and stacked automatically, with a SAP session reset between the vendor and customer sides to ease memory pressure.
- ⚙️ **Configurable without touching code.** Company codes, date range, account ranges, folders, block sizes and per-company account lists are all set in the GUI. Account lists can be saved for the next session.
- 🔀 **Two consolidation modes.** *Manual* keeps only the accounts defined for each company; *Automatic* keeps every account found.
- 🛡️ **Handles SAP's quirks.** "No items selected" messages and subsidiary pop-ups are dealt with automatically, and a company with no vendor or customer activity still gets a clearly labeled "no movements" matrix.
- 🔒 **Data stays local.** The app works through the user's own SAP session, so existing SAP permissions apply. No credentials are stored, and files are written to local folders.

## How it works

```mermaid
flowchart LR
    subgraph V["Vendor side"]
        direction TB
        A["Vendor line items<br/>FBL1N"] --> C["G/L line items<br/>FBL3N"]
        B["Vendor master<br/>custom Z-report"]
    end
    subgraph K["Customer side"]
        direction TB
        D["Customer line items<br/>FBL5N"] --> E["G/L line items<br/>FBL3N"]
    end
    V --> K --> P["pandas<br/>merge and pivot"] --> X["📊 Excel workbook<br/>per company code"]
```

| Workbook tab | What it holds |
|---|---|
| `FBL1N` / `FBL5N` | Vendor and customer line items, enriched with names |
| `Cat Proveedores` / `Cat Clientes` | Vendor and customer catalogs |
| `FBL3N Proveedores` / `FBL3N Clientes` | G/L detail with counterparty and reference texts, plus blank review columns |
| `Matriz Proveedores` / `Matriz Clientes` | Counterparty × G/L account totals, with rows reserved for the trial balance tie-out |

## Architecture

```mermaid
flowchart TB
    M["main.py<br/>entry point"] --> V["View<br/>interfaz_GUI.py"]
    M --> C["Controller<br/>controller.py"]
    C <--> V
    C --> S["Model: extraction<br/>DescargaSAP.py"]
    C --> T["Model: transformation<br/>Consolidacion_V2.py"]
```

```text
src/
├── main.py               # Entry point: wires the view to the controller
├── interfaz_GUI.py       # View: tkinter GUI and saved settings
├── controller.py         # Controller: download flows, chunking, consolidation runs
├── DescargaSAP.py        # Model: SAP GUI scripting, one function per report
├── Consolidacion_V2.py   # Model: cleaning, merging, pivots, Excel export
└── build_exe.py          # PyInstaller build script
```

Design choices worth noting:

- **Separation of concerns.** The GUI never touches SAP or pandas, so it can be previewed on any Windows PC, without SAP.
- **Text-first ingestion.** Exports are read as text to protect document and account numbers; only amounts are converted to numbers, keeping their sign.
- **Antivirus-friendly packaging.** A `--onedir` build avoids the false positives that single-file executables can trigger.

## Getting started

**Requirements:** Windows, SAP GUI with scripting enabled and an active session, the SAP report layouts the scripts expect (Spanish logon), Microsoft Excel, and Python 3.

```bash
pip install pandas openpyxl pywin32 pyperclip
python main.py             # Run the app
python interfaz_GUI.py     # GUI preview, no SAP needed
python build_exe.py        # Build → dist\Intercompanias\Intercompanias.exe
```

## Roadmap

- Report download failures separately from "no data".
- Add an automated test suite.
- Make column mapping independent of SAP language and layout, to support regional rollout.

## Notes

- **Anonymization.** Company codes, G/L account numbers, and SAP layout-variant names are omitted or replaced with illustrative placeholders. Some in-code identifiers, sheet names, and status messages remain in Spanish, reflecting the tool's original operating environment.
- **Scope.** This is an internal finance-automation tool published as a portfolio piece to demonstrate SAP automation, data engineering, and audit-oriented design. It is not a general-purpose product.

## Author

**Jesús ("Chucho")**, automating repetitive finance work so teams can focus on analysis.

Requirements, stakeholder testing, training, and delivery by the author.
