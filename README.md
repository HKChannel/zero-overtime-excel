# Zero-Overtime Excel: Practical VBA & Cross-Office Automation

Companion Excel workbooks, plain-text VBA source modules (`.bas`/`.frm`), and compiled `.xlam` Add-in for **Volume 2** of *The Practical Excel Workplace Series*.

## Direct Download

Download the complete companion bundle in one ZIP archive:

**[Download Vol2_Northstar_VBA_Pack.zip (Latest Release)](https://github.com/HKChannel/zero-overtime-excel/releases/latest/download/Vol2_Northstar_VBA_Pack.zip)**

---

## Windows 11 Unblock & Folder Setup (Read First)

On Windows 11, files extracted from an internet `.zip` download carry a **Mark-of-the-Web** tag that causes Excel to show a red `SECURITY RISK` banner and block macros.

1. Right-click **`Vol2_Northstar_VBA_Pack.zip`** -> **Properties**.
2. Check **Unblock** at the bottom of the **General** tab -> click **Apply** -> **OK**.
3. Extract the archive to a dedicated local folder outside `Downloads`, such as:
   - Windows: `Documents\Excel_Practice\Vol2\`
   - macOS: `~/Documents/Excel_Practice/Vol2/`
4. Duplicate `starter/` into `starter_backup/` before starting Chapter 1 so you can restore untouched workbooks at any time.

---

## Package Contents & Verified Checkpoints (`seed=2026`)

| Folder / File | Chapters | Purpose & Verified Checkpoints |
| :--- | :---: | :--- |
| `starter/V2_01_VBA_Playground.xlsm` | 1–4 | Sandbox tabs (`Macro_Test`, `Data_Types_Lab`, `Object_Drill`, `Form_Controls` item #5 = `"Oat Bar Case"`, `AutoFit_Messy`; `18` overdue rows flagged) |
| `starter/V2_02_Monthly_Branch_Exports/` | 5–6 | `12` monthly branch `.xlsx` workbooks totaling `1,080` rows (`90`/file; `270` Northeast rows; `$827,215.00` revenue, `$296,701.71` GP, `35.9%` GM) |
| `starter/V2_03_Report_Automation_Kit/` | 7 | `Northstar_Monthly_Report_Template.docx` + `V2_Word_PDF_Generator.xlsm` (`0` unreplaced tags, `2` Word tables, `1` inline chart) |
| `starter/V2_04_Custom_UDF_And_API.xlsm` + `starter/product_images/` | 8 | `Product_Catalog` linked to `24` SKU PNG cards (`ITM-101.png`..`ITM-124.png`) + `AI_Prompt_Sheet` (`B2 = YOUR_API_KEY_HERE`, offline `useMock:=TRUE`) |
| `solution/V2_05_Completed_Solutions.xlsm` | 1–8 | Finished reference modules (`mod01_Basics`..`mod06_CustomUDFs`), `frmShtSelect`, and `frmWBSelect` |
| `solution/V2_06_Northstar_Tools.xlam` | 9 | Compiled Excel Add-in (`IsAddin=True`) with `AutoFitWithMargins` (`26.36` Column 1 width on blank sheet), `MergeSelectedSheets`, and `ExportSelectionToPDF` |
| `vba_src/` | 1–9, App. | Plain-text `.bas`, `.frm`, and `.frx` files (`Option Explicit` enabled, max 68 chars wide) |

---

## Windows vs. macOS Platform Notes

- **Cross-Platform (Windows & macOS):** Standard Form Controls (Ch. 2), core VBA variables/loops (Ch. 3–4), `frmShtSelect` (Ch. 5), offline `IMAGELOOKUP` and `AskAI_Extract` mock mode (Ch. 8), and core `.xlam` Add-in utilities (Ch. 9).
- **Windows Desktop Primary:** ActiveX Controls, `FileDialog(msoFileDialogFilePicker)` multi-select (Ch. 6), Late Binding Word automation via `CreateObject("Word.Application")` (Ch. 7), and live `MSXML2.XMLHTTP` REST requests (Ch. 8).

---

## Errata & Feedback

Spotted a menu change in a newer Microsoft 365 update or a workbook discrepancy? Open an issue at:

[https://github.com/HKChannel/zero-overtime-excel/issues](https://github.com/HKChannel/zero-overtime-excel/issues)
