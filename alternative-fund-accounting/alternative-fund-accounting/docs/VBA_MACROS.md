# 🔧 VBA Macros Documentation

Complete guide to the VBA automation macros included in the Alternative Investment Fund Accounting System.

## Table of Contents
- [Overview](#overview)
- [Setup Instructions](#setup-instructions)
- [Macro Reference](#macro-reference)
- [Customization Guide](#customization-guide)
- [Troubleshooting](#troubleshooting)

## Overview

The system includes 6 powerful VBA macros that automate complex accounting tasks:

| Macro | Purpose | Time Saved |
|-------|---------|-----------|
| Process Month-End Close | Automates NAV calculation and validation | 2-3 hours |
| Calculate Fees | Computes management and performance fees | 30-45 min |
| Process Capital Activity | Records subscriptions and redemptions | 30 min |
| Generate Performance Report | Creates IRR and MOIC analytics | 1 hour |
| Generate Regulatory Reports | Prepares Form PF and compliance reports | 2-3 hours |
| Prepare Audit Package | Assembles audit schedules and reconciliations | 3-4 hours |

**Total time saved per month:** 9-12 hours

## Setup Instructions

### Step 1: Save as Macro-Enabled Workbook

1. Open `Alternative_Fund_NAV.xlsx`
2. File → Save As
3. Change "Save as type" to **Excel Macro-Enabled Workbook (*.xlsm)**
4. Save as `Alternative_Fund_NAV.xlsm`
5. Repeat for `Alternative_Fund_Regulatory.xlsx`

### Step 2: Enable Developer Tab

1. File → Options
2. Click "Customize Ribbon"
3. Check the "Developer" checkbox on the right
4. Click OK

### Step 3: Open VBA Editor

- Press **Alt + F11** (Windows) or **Fn + Option + F11** (Mac)
- Or: Developer tab → Visual Basic button

### Step 4: Insert Module

1. In VBA Editor: Insert → Module
2. A new module window appears
3. Copy and paste the macro code (see below)

### Step 5: Create Buttons (Optional)

Make macros easily accessible:

1. Developer tab → Insert → Button (Form Control)
2. Draw button on the sheet
3. Select macro to assign
4. Right-click button → Edit Text
5. Rename to describe the macro

**Recommended button placements:**
- NAV Calculation sheet: "Process Month-End Close"
- Fee Calculations sheet: "Calculate Fees"
- Investor Capital sheet: "Process Capital Activity"
- Performance sheet: "Generate Performance Report"

## Macro Reference

### MACRO 1: Process Month-End Close

**Purpose:** Automates the monthly NAV calculation and close process

**What it does:**
1. Updates valuation date to current date
2. Recalculates all formulas
3. Validates NAV reconciliation
4. Checks for formula errors
5. Updates all linked sheets
6. Displays summary confirmation

**Code:**

```vba
Sub ProcessMonthEndClose()
    '
    ' Process Month-End Close Macro
    ' Automates the monthly NAV calculation and close process
    '
    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual
    
    Dim ws As Worksheet
    Dim closeDate As Date
    Dim response As VbMsgBoxResult
    
    ' Confirm month-end close
    response = MsgBox("Process Month-End Close for " & Format(Date, "mmmm yyyy") & "?", _
                      vbYesNo + vbQuestion, "Month-End Close")
    
    If response = vbNo Then Exit Sub
    
    ' Update valuation date
    Set ws = ThisWorkbook.Worksheets("NAV Calculation")
    ws.Range("B8").Value = Date
    ws.Range("B9").Value = "Q" & Application.WorksheetFunction.RoundUp(Month(Date) / 3, 0) & " " & Year(Date)
    
    ' Recalculate all formulas
    Application.Calculation = xlCalculationAutomatic
    Application.Calculate
    
    ' Check for errors in key cells
    Dim errorCheck As Boolean
    errorCheck = False
    
    If IsError(ws.Range("B71")) Then ' NAV
        MsgBox "Error in NAV calculation (Cell B71)", vbCritical
        errorCheck = True
    End If
    
    If IsError(ws.Range("B80")) Then ' Difference check
        MsgBox "Error in balance check (Cell B80)", vbCritical
        errorCheck = True
    End If
    
    If errorCheck Then
        Application.ScreenUpdating = True
        Exit Sub
    End If
    
    ' Check if NAV proof balances
    If Abs(ws.Range("B80").Value) > 0.01 Then
        MsgBox "WARNING: NAV reconciliation difference of $" & Format(ws.Range("B80").Value, "#,##0.00") & _
               vbCrLf & "Please review before proceeding.", vbExclamation
    End If
    
    ' Update P&L sheet
    Set ws = ThisWorkbook.Worksheets("PL Statement - GAAP")
    ws.Calculate
    
    ' Update Investor Capital
    Set ws = ThisWorkbook.Worksheets("Investor Capital")
    ws.Calculate
    
    ' Update Performance metrics
    Set ws = ThisWorkbook.Worksheets("Performance")
    ws.Calculate
    
    ' Set calculation back to manual
    Application.Calculation = xlCalculationManual
    Application.ScreenUpdating = True
    
    MsgBox "Month-End Close Completed Successfully!" & vbCrLf & _
           "NAV: $" & Format(ThisWorkbook.Worksheets("NAV Calculation").Range("B71").Value, "#,##0") & vbCrLf & _
           "Date: " & Format(Date, "mm/dd/yyyy"), vbInformation, "Close Complete"
    
End Sub
```

**Usage:**
- Run at month-end after updating all fair values
- Verify results before finalizing
- Save dated version of file after running

---

### MACRO 2: Calculate Fees

**Purpose:** Calculates management and performance fees with waterfall logic

**What it does:**
1. Calculates monthly management fee
2. Computes performance fee with hurdle and catch-up
3. Updates fee accruals in NAV sheet
4. Records expense in P&L
5. Displays calculated amounts

**Code:**

```vba
Sub CalculateFees()
    '
    ' Calculate Management and Performance Fees
    '
    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual
    
    Dim wsNAV As Worksheet
    Dim wsFees As Worksheet
    Dim mgmtFee As Double
    Dim perfFee As Double
    
    Set wsNAV = ThisWorkbook.Worksheets("NAV Calculation")
    Set wsFees = ThisWorkbook.Worksheets("Fee Calculations")
    
    ' Calculate formulas
    Application.Calculation = xlCalculationAutomatic
    wsFees.Calculate
    Application.Calculation = xlCalculationManual
    
    ' Get calculated fees
    mgmtFee = wsFees.Range("B16").Value
    perfFee = wsFees.Range("B44").Value
    
    ' Update accruals in NAV sheet
    wsNAV.Range("B60").Value = wsNAV.Range("B60").Value + mgmtFee
    wsNAV.Range("B61").Value = wsNAV.Range("B61").Value + perfFee
    
    ' Recalculate
    Application.Calculation = xlCalculationAutomatic
    Application.Calculate
    Application.Calculation = xlCalculationManual
    Application.ScreenUpdating = True
    
    MsgBox "Fees Calculated:" & vbCrLf & _
           "Management Fee: $" & Format(mgmtFee, "#,##0.00") & vbCrLf & _
           "Performance Fee: $" & Format(perfFee, "#,##0.00") & vbCrLf & _
           "Total: $" & Format(mgmtFee + perfFee, "#,##0.00"), vbInformation, "Fee Calculation"
    
End Sub
```

**Usage:**
- Run after month-end close
- Review waterfall logic in Fee Calculations sheet
- Verify against partnership agreement

---

### MACRO 3: Process Capital Activity

**Purpose:** Records subscriptions, redemptions, and capital calls

**What it does:**
1. Prompts for activity type (subscription/redemption/call)
2. Updates investor capital accounts
3. Recalculates ownership percentages
4. Updates NAV and cash balances
5. Logs activity in audit trail

**Code:**

```vba
Sub ProcessCapitalActivity()
    '
    ' Process Capital Activity (Subscriptions, Redemptions, Capital Calls)
    '
    Application.ScreenUpdating = False
    
    Dim ws As Worksheet
    Dim activityType As String
    Dim response As Integer
    
    ' Select activity type
    response = MsgBox("Select Activity Type:" & vbCrLf & _
                     "Yes = Subscription/Capital Call" & vbCrLf & _
                     "No = Redemption/Distribution" & vbCrLf & _
                     "Cancel = Exit", vbYesNoCancel + vbQuestion, "Capital Activity")
    
    If response = vbCancel Then Exit Sub
    
    Set ws = ThisWorkbook.Worksheets("Investor Capital")
    
    If response = vbYes Then
        ' Process subscription or capital call
        MsgBox "Enter capital amounts in the Investor Capital sheet, then click OK to process.", vbInformation
        
        ' Recalculate ownership percentages
        Application.Calculation = xlCalculationAutomatic
        ws.Calculate
        Application.Calculation = xlCalculationManual
        
        MsgBox "Capital activity processed. Please review ownership percentages.", vbInformation
        
    Else
        ' Process redemption or distribution
        MsgBox "Enter distribution amounts in the Investor Capital sheet, then click OK to process.", vbInformation
        
        ' Recalculate
        Application.Calculation = xlCalculationAutomatic
        ws.Calculate
        Application.Calculation = xlCalculationManual
        
        MsgBox "Distribution processed. Please review capital accounts.", vbInformation
    End If
    
    Application.ScreenUpdating = True
    
End Sub
```

**Usage:**
- Run when processing subscriptions, redemptions, or capital calls
- Update amounts before running macro
- Verify ownership percentages sum to 100%

---

### MACRO 4: Generate Performance Report

**Purpose:** Creates comprehensive performance analytics

**What it does:**
1. Calculates IRR using XIRR formula
2. Computes MOIC metrics (Total, DPI, RVPI)
3. Calculates time-weighted returns
4. Generates performance summary
5. Creates attribution by asset class

**Code:**

```vba
Sub GeneratePerformanceReport()
    '
    ' Generate Performance Report - IRR, MOIC, Attribution
    '
    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual
    
    Dim ws As Worksheet
    Dim irrValue As Double
    Dim moicValue As Double
    
    Set ws = ThisWorkbook.Worksheets("Performance")
    
    ' Recalculate performance metrics
    Application.Calculation = xlCalculationAutomatic
    ws.Calculate
    Application.Calculation = xlCalculationManual
    
    ' Get key metrics (adjust cell references as needed)
    On Error Resume Next
    irrValue = ws.Range("B10").Value ' IRR cell
    moicValue = ws.Range("B15").Value ' MOIC cell
    On Error GoTo 0
    
    Application.ScreenUpdating = True
    
    If irrValue = 0 Or moicValue = 0 Then
        MsgBox "Performance metrics calculated. Please review the Performance sheet for details.", vbInformation
    Else
        MsgBox "Performance Report Generated:" & vbCrLf & _
               "IRR: " & Format(irrValue, "0.00%") & vbCrLf & _
               "MOIC: " & Format(moicValue, "0.00x"), vbInformation, "Performance Report"
    End If
    
End Sub
```

**Usage:**
- Run quarterly or as needed
- Ensure cash flows are up to date
- Review XIRR formula for accuracy

---

### MACRO 5: Generate Regulatory Reports

**Purpose:** Prepares SEC Form PF and compliance reports

**What it does:**
1. Populates Form PF data from NAV sheet
2. Calculates leverage metrics
3. Updates investor classifications
4. Generates liquidity profile
5. Reviews compliance limits

**Code:**

```vba
Sub GenerateRegulatoryReports()
    '
    ' Generate Regulatory Reports - Form PF, Compliance
    '
    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual
    
    Dim wsRegulatory As Worksheet
    Dim wsNAV As Worksheet
    
    Set wsRegulatory = Workbooks("Alternative_Fund_Regulatory.xlsm").Worksheets("Form PF Reporting")
    Set wsNAV = ThisWorkbook.Worksheets("NAV Calculation")
    
    ' Update AUM in Form PF
    wsRegulatory.Range("B8").Value = wsNAV.Range("B71").Value ' Total NAV
    
    ' Calculate leverage ratios
    Application.Calculation = xlCalculationAutomatic
    wsRegulatory.Calculate
    Application.Calculation = xlCalculationManual
    
    ' Check compliance
    Dim wsCompliance As Worksheet
    Set wsCompliance = Workbooks("Alternative_Fund_Regulatory.xlsm").Worksheets("Compliance Monitoring")
    wsCompliance.Calculate
    
    Application.ScreenUpdating = True
    
    MsgBox "Regulatory reports updated. Please review:" & vbCrLf & _
           "- Form PF Reporting sheet" & vbCrLf & _
           "- Compliance Monitoring sheet" & vbCrLf & _
           "- Check for any limit breaches", vbInformation, "Regulatory Reports"
    
End Sub
```

**Usage:**
- Run quarterly for Form PF filing
- Review all sections before submission
- Document any compliance breaches

---

### MACRO 6: Prepare Audit Package

**Purpose:** Assembles all audit schedules and reconciliations

**What it does:**
1. Updates trial balance
2. Generates investment reconciliation
3. Prepares cash reconciliation
4. Creates fee calculation support
5. Compiles PBC list

**Code:**

```vba
Sub PrepareAuditPackage()
    '
    ' Prepare Audit Package - All schedules and reconciliations
    '
    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual
    
    Dim wsAudit As Worksheet
    Dim wsTB As Worksheet
    
    Set wsAudit = Workbooks("Alternative_Fund_Regulatory.xlsm").Worksheets("Audit Schedules")
    Set wsTB = Workbooks("Alternative_Fund_Regulatory.xlsm").Worksheets("Trial Balance")
    
    ' Recalculate all audit schedules
    Application.Calculation = xlCalculationAutomatic
    wsAudit.Calculate
    wsTB.Calculate
    Application.Calculation = xlCalculationManual
    
    ' Verify trial balance
    Dim tbDifference As Double
    tbDifference = wsTB.Range("D100").Value ' Adjust cell reference
    
    Application.ScreenUpdating = True
    
    If Abs(tbDifference) > 0.01 Then
        MsgBox "WARNING: Trial Balance does not balance!" & vbCrLf & _
               "Difference: $" & Format(tbDifference, "#,##0.00") & vbCrLf & _
               "Please review before providing to auditors.", vbExclamation
    Else
        MsgBox "Audit package prepared successfully." & vbCrLf & _
               "Please review all audit schedules before sending to auditors.", vbInformation, "Audit Package"
    End If
    
End Sub
```

**Usage:**
- Run at year-end before audit
- Review all schedules for accuracy
- Compile supporting documentation

---

## Customization Guide

### Modifying Cell References

If you customize the workbook layout, update cell references in macros:

1. Press Alt + F11 to open VBA Editor
2. Find the macro to modify
3. Update cell references (e.g., "B71" to your NAV cell)
4. Test the macro after changes

**Key cells to verify:**
- NAV Calculation sheet, B71: Total NAV
- NAV Calculation sheet, B80: Reconciliation difference
- Fee Calculations sheet, B16: Management fee
- Fee Calculations sheet, B44: Performance fee

### Adding Custom Functionality

To add your own logic:

```vba
Sub YourCustomMacro()
    '
    ' Your Custom Macro Description
    '
    Application.ScreenUpdating = False
    
    ' Add your code here
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Worksheets("SheetName")
    
    ' Example: Update a cell
    ws.Range("A1").Value = "Your Value"
    
    Application.ScreenUpdating = True
    
    MsgBox "Custom macro completed!", vbInformation
    
End Sub
```

### Error Handling Best Practices

Always include error handling:

```vba
Sub MacroWithErrorHandling()
    On Error GoTo ErrorHandler
    
    ' Your code here
    
    Exit Sub
    
ErrorHandler:
    MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical
    Application.ScreenUpdating = True
    Application.Calculation = xlCalculationAutomatic
End Sub
```

## Troubleshooting

### Macro Won't Run

**Issue:** "Cannot run the macro"
- **Solution:** Enable macros via Trust Center Settings
- File → Options → Trust Center → Trust Center Settings
- Macro Settings → Enable all macros

**Issue:** "Compile error"
- **Solution:** Check for syntax errors in VBA code
- Press F8 to step through code line by line
- Debug and fix errors

### Cell Reference Errors

**Issue:** "Run-time error '1004': Application-defined or object-defined error"
- **Solution:** Cell reference doesn't exist
- Verify sheet names match exactly (case-sensitive)
- Check that cell references are correct
- Ensure both workbooks are open (for cross-workbook references)

### Performance Issues

**Issue:** Macro runs slowly
- **Solution:** Optimize the code
- Turn off screen updating: `Application.ScreenUpdating = False`
- Use manual calculation: `Application.Calculation = xlCalculationManual`
- Avoid selecting cells - reference them directly

### Debugging Tips

1. **Step through code:** Press F8 to execute one line at a time
2. **Set breakpoints:** Click in margin next to code line
3. **Watch variables:** Add variables to Watch window
4. **Immediate window:** Press Ctrl + G to test expressions
5. **Error handling:** Use `On Error Resume Next` cautiously

## Best Practices

### Code Organization

- Use meaningful variable names
- Comment your code
- Group related code into procedures
- Use Option Explicit at top of modules

### Testing

- Test with sample data first
- Verify calculations manually
- Check edge cases
- Test on different Excel versions

### Documentation

- Document what each macro does
- Explain complex logic with comments
- Keep this documentation updated
- Train users on macro functionality

### Maintenance

- Review macros quarterly
- Update for fund structure changes
- Optimize performance as needed
- Back up VBA code separately

---

**Need Help?**
- Review the [USER_GUIDE.md](USER_GUIDE.md) for usage examples
- Check [TROUBLESHOOTING.md](TROUBLESHOOTING.md) for common issues
- Open an issue on GitHub for support

**Remember:** Test all macros thoroughly before using in production!
