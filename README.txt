========================================================================
The Practical Excel Workplace Series, Volume 2
Zero-Overtime Excel: Practical VBA & Cross-Office Automation
Companion Practice Pack (Vol2_Northstar_VBA_Pack.zip)
========================================================================

1. WINDOWS 11 UNBLOCK & FOLDER SETUP (READ FIRST)
-------------------------------------------------
On Windows 11, .zip downloads carry a Mark-of-the-Web tag that triggers a
red SECURITY RISK macro block in Excel if extracted straight from Downloads.
  1. Right-click Vol2_Northstar_VBA_Pack.zip -> Properties.
  2. Check "Unblock" at the bottom of General -> click Apply -> OK.
  3. Extract to a dedicated local folder, for example:
       Windows: C:\Users\<YourName>\Documents\Excel_Practice\Vol2\
       Mac:     ~/Documents/Excel_Practice/Vol2/
  4. Enable "Trust access to the VBA project object model" only if
     running automated module import scripts (File -> Options ->
     Trust Center -> Trust Center Settings -> Macro Settings).

Before modifying any workbook, duplicate starter\ into starter_backup\ so
you can reset chapters cleanly at any time.

2. COMPANION FILES & VERIFIED CHECKPOINTS
-----------------------------------------
  starter/V2_01_VBA_Playground.xlsm (Chapters 1 through 4)
    - Tabs: Macro_Test, Data_Types_Lab, Object_Drill (2,400 rows),
      Form_Controls (7 shapes; item #5 = "Oat Bar Case"),
      AutoFit_Messy (7 columns at 4.36 width; 18 overdue rows flagged)

  starter/V2_02_Monthly_Branch_Exports/ (Chapters 5 and 6)
    - 12 branch workbooks (2026-01_Northeast.xlsx .. 2026-12_Southeast.xlsx)
    - 1,080 total branch rows (90 per file; 270 Northeast rows)
    - Ground-truth totals: $827,215.00 revenue | $296,701.71 gross profit | 35.9% GM

  starter/V2_03_Report_Automation_Kit/ (Chapter 7)
    - Northstar_Monthly_Report_Template.docx + V2_Word_PDF_Generator.xlsm
    - Headless COM check: 0 unreplaced {{...}} tags, 2 tables, 1 inline chart

  starter/V2_04_Custom_UDF_And_API.xlsm + starter/product_images/ (Chapter 8)
    - Product_Catalog (24 SKU PNG cards ITM-101.png .. ITM-124.png)
    - AI_Prompt_Sheet (B2 = "YOUR_API_KEY_HERE"; useMock:=TRUE offline QA)
    - Headless UDF check: OK|lookup=IMG_OK: ITM-101.png|imgs=24|ai=Keywords: freight delay, Boston branch, expedited reorder

  solution/V2_05_Completed_Solutions.xlsm (Chapters 1 through 8 Answers)
    - Completed modules mod01_Basics .. mod06_CustomUDFs + frmShtSelect & frmWBSelect

  solution/V2_06_Northstar_Tools.xlam (Chapter 9 Add-In)
    - Compiled team Add-in (IsAddin=True) with AutoFitWithMargins
      (Column 1 auto-fitted to 26.36 on blank sheets),
      MergeSelectedSheets (modAddInEntry), and ExportSelectionToPDF

  vba_src/ (Plain-Text Reference Modules, <= 68 Chars Wide)
    - Exported .bas and .frm/.frx files matching every printed code block

3. WINDOWS VS. MACOS PLATFORM NOTES
-----------------------------------
- ActiveX Controls, FileDialog(msoFileDialogFilePicker) multi-select
  (Ch. 6), Late Binding Word automation (Ch. 7), and MSXML2.XMLHTTP
  live REST calls (Ch. 8) run on Windows Desktop Excel primary.
- Standard Form Controls (Ch. 2), core VBA/loops (Ch. 3-4), frmShtSelect
  (Ch. 5), offline IMAGELOOKUP/mock API UDFs (Ch. 8), and core .xlam
  Add-in utilities (Ch. 9) work across both Windows and macOS Excel.

4. OFFICIAL GITHUB REPOSITORY & ERRATA
--------------------------------------
- Companion Repository : https://github.com/HKChannel/zero-overtime-excel
- Latest ZIP Download  : https://github.com/HKChannel/zero-overtime-excel/releases/latest/download/Vol2_Northstar_VBA_Pack.zip
- Errata & Issues      : https://github.com/HKChannel/zero-overtime-excel/issues
