# 🔧 Setup Guide

Complete installation and configuration guide for the Alternative Investment Fund Accounting System.

## Table of Contents
- [System Requirements](#system-requirements)
- [Installation Steps](#installation-steps)
- [Initial Configuration](#initial-configuration)
- [Enabling Macros](#enabling-macros)
- [Customization](#customization)
- [Validation](#validation)

## System Requirements

### Software Requirements
- **Microsoft Excel 2016 or later** (Office 365 recommended)
- **Operating System:** Windows 10+ (recommended) or macOS with full Excel functionality
- **VBA Support:** Required for automation macros
- **Minimum RAM:** 4GB (8GB recommended for large portfolios)

### Knowledge Requirements
- Basic Excel proficiency
- Understanding of fund accounting principles
- Familiarity with NAV calculations
- Knowledge of your fund's fee structure

## Installation Steps

### 1. Download the Repository

**Option A: Git Clone**
```bash
git clone https://github.com/yourusername/alternative-fund-accounting.git
cd alternative-fund-accounting
```

**Option B: Download ZIP**
1. Go to the GitHub repository
2. Click "Code" → "Download ZIP"
3. Extract to your desired location
4. Navigate to the `data/` folder

### 2. Open the Workbooks

1. Navigate to `data/` folder
2. Open `Alternative_Fund_NAV.xlsx` first
3. Then open `Alternative_Fund_Regulatory.xlsx`
4. Keep both workbooks open for linked formulas to work

### 3. Enable Macros

When you open each workbook:

**Method 1: Message Bar**
1. You'll see a yellow security warning at the top
2. Click **"Enable Content"**

**Method 2: Trust Center Settings**
1. Go to File → Options
2. Select Trust Center
3. Click "Trust Center Settings"
4. Go to "Macro Settings"
5. Select "Enable all macros" (for development)
   - Or "Disable all macros with notification" (for production)
6. Check "Trust access to the VBA project object model"
7. Click OK

## Initial Configuration

### Step 1: Fund Information

Open `Alternative_Fund_NAV.xlsx` → NAV Calculation sheet

Update these cells:
- **B6:** Fund name (e.g., "ABC Capital Fund LP")
- **B7:** Fund type (e.g., "Private Equity Fund")
- **B8:** Current valuation date
- **B9:** Reporting quarter

### Step 2: Fee Structure

Open `Alternative_Fund_NAV.xlsx` → Fee Calculations sheet

Configure fees:
- **B7:** Management fee rate (e.g., 2.0% = enter as 0.02)
- **B8:** Management fee basis (Committed Capital or NAV)
- **B21:** Performance fee rate (e.g., 20% = enter as 0.20)
- **B22:** Hurdle rate (e.g., 8% = enter as 0.08)
- **B23:** Catch-up percentage (typically 100%)

### Step 3: Investor Setup

Open `Alternative_Fund_NAV.xlsx` → Investor Capital sheet

For each investor:
1. Enter investor name in column A
2. Enter committed capital in column B
3. Enter called capital to date in column C
4. Enter ownership percentage in column D
5. Formulas will auto-calculate allocations

**Example:**
```
Investor A: $10,000,000 commitment, $7,000,000 called, 40% ownership
Investor B: $7,500,000 commitment, $5,250,000 called, 30% ownership
Investor C: $7,500,000 commitment, $5,250,000 called, 30% ownership
```

### Step 4: Asset Classes

Open `Alternative_Fund_NAV.xlsx` → NAV Calculation sheet

Customize asset classes (rows 14-40):
1. Keep or modify existing categories
2. Add new rows as needed
3. Update total formulas to include new rows
4. Ensure all assets are categorized

**Asset sections:**
- Illiquid Investments (rows 14-23)
- Liquid Investments (rows 26-30)
- Derivatives (rows 33-35)
- Cash & Equivalents (rows 38-40)

### Step 5: Compliance Limits

Open `Alternative_Fund_Regulatory.xlsx` → Compliance Monitoring sheet

Set your fund's limits:
- **Single investment limit** (typically 15-25% of NAV)
- **Sector concentration limits** (if applicable)
- **Maximum illiquid percentage** (typically 75-90%)
- **Maximum derivatives exposure** (typically 50-100% of NAV)
- **Credit facility covenants** (from your credit agreement)

## Enabling Macros

### Save as Macro-Enabled Workbooks

**Critical Step:** Save workbooks with VBA support

1. File → Save As
2. Change file type to "Excel Macro-Enabled Workbook (*.xlsm)"
3. Save both workbooks:
   - `Alternative_Fund_NAV.xlsm`
   - `Alternative_Fund_Regulatory.xlsm`

### Add Macro Code

For each workbook:

1. Press **Alt + F11** to open VBA Editor
2. Click Insert → Module
3. Copy the macro code from [VBA_MACROS.md](VBA_MACROS.md)
4. Paste into the module window
5. Close VBA Editor (or click the X)

### Create Macro Buttons (Optional)

Make macros easily accessible:

1. Go to Developer tab (enable it via File → Options → Customize Ribbon)
2. Click "Insert" → Button (Form Control)
3. Draw button on sheet
4. Assign macro from the list
5. Right-click button → Edit Text to rename

**Recommended buttons:**
- "Process Month-End Close" on NAV Calculation sheet
- "Calculate Fees" on Fee Calculations sheet
- "Process Capital Activity" on Investor Capital sheet

## Customization

### Colors and Formatting

The system uses color coding:
- **Blue text:** Manual inputs (user enters data)
- **Black text:** Calculated values (formulas)
- **Green text:** Cross-sheet references
- **Red text:** Error checks or variances

Maintain this scheme when customizing.

### Adding Investors

To add investors:
1. Insert new row in Investor Capital sheet
2. Copy formulas from row above
3. Update investor name and details
4. Adjust ownership percentages to sum to 100%

### Adding Asset Types

To add new asset types:
1. Insert rows in NAV Calculation sheet
2. Copy formula structure from similar assets
3. Update subtotal and total formulas
4. Add to Form PF classification if needed

### Modifying Waterfall

For custom performance fee waterfalls:
1. Open Fee Calculations sheet
2. Review cells B25-B44
3. Modify logic to match your fund documents
4. Test with various scenarios

## Validation

### Pre-Launch Checklist

Before using in production:

- [ ] All fund information correct
- [ ] Fee rates match partnership agreement
- [ ] Investor capital accounts accurate
- [ ] Compliance limits match offering documents
- [ ] All formulas calculating correctly
- [ ] NAV reconciliation balances (B80 = $0)
- [ ] Trial balance balances (debits = credits)
- [ ] Macros run without errors
- [ ] Test month-end close process
- [ ] Review with accountant
- [ ] Obtain auditor approval

### Testing Procedures

**Test NAV Calculation:**
1. Enter sample asset values
2. Check that unrealized gains calculate: Fair Value - Cost
3. Verify NAV = Assets - Liabilities
4. Ensure reconciliation difference (B80) equals zero

**Test Fee Calculations:**
1. Run "Calculate Fees" macro
2. Verify management fee: Rate × Basis / 12
3. Check performance fee waterfall logic
4. Confirm fees accrue correctly in NAV sheet

**Test Capital Activity:**
1. Enter test subscription
2. Run "Process Capital Activity" macro
3. Verify ownership percentages recalculate
4. Check capital accounts update correctly

**Test Performance Metrics:**
1. Enter sample cash flows
2. Verify IRR calculation (XIRR formula)
3. Check MOIC: (Distributions + NAV) / Called Capital
4. Confirm DPI and RVPI calculate correctly

### Common Setup Issues

**Issue: Macros won't run**
- Solution: Enable macros via Trust Center Settings
- Ensure workbooks saved as .xlsm format

**Issue: #REF! errors**
- Solution: Check sheet names match exactly
- Verify both workbooks are open
- Update broken cross-sheet references

**Issue: Circular reference warnings**
- Solution: This is expected in some calculations
- Enable iterative calculations: File → Options → Formulas
- Set maximum iterations to 100

**Issue: Formulas not calculating**
- Solution: Press Ctrl + Alt + F9 to force recalculation
- Check calculation mode: Formulas tab → Calculation Options

## Next Steps

After setup:
1. Read the [USER_GUIDE.md](USER_GUIDE.md) for daily operations
2. Review [SYSTEM_DOCUMENTATION.md](SYSTEM_DOCUMENTATION.md) for technical details
3. Test the system with historical data
4. Run parallel process with existing system
5. Obtain sign-off from stakeholders

## Support

If you encounter issues during setup:
1. Check this guide's troubleshooting section
2. Review the [documentation](SYSTEM_DOCUMENTATION.md)
3. Open an issue on GitHub
4. Consult with your accountant or auditor

---

**Remember:** Always have qualified accountants and auditors review your setup before going live!
