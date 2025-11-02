# Quick Reference Guide

One-page cheat sheet for the Alternative Investment Fund Accounting System.

## 📊 Daily Checklist (15-30 min)

```
□ Update market prices (NAV Calculation, column C)
□ Review cash balances
□ Check NAV reconciliation (B80 = $0)
□ Monitor compliance limits
□ Review for unusual items
```

## 📅 Monthly Close (5-7 days)

### Day 1-2: Preparation
```
□ Reconcile all positions with administrator
□ Update fair values for month-end
□ Confirm cash balances with bank statements
□ Accrue expenses
```

### Day 3: Run Close
```
□ Click "Process Month-End Close" button
□ Verify NAV reconciliation balances
□ Review P&L for reasonableness
```

### Day 4: Fees & Capital
```
□ Click "Calculate Fees" button
□ Process any capital activity
□ Update investor capital accounts
```

### Day 5: Review
```
□ Generate performance report
□ Quality control checks
□ Prepare management summary
```

### Day 6-7: Reporting
```
□ Create investor statements
□ Send investor packages
□ File for records
```

## 🔧 VBA Macros

| Button | When to Use | Location |
|--------|-------------|----------|
| Process Month-End Close | After updating values | NAV Calculation |
| Calculate Fees | After month-end close | Fee Calculations |
| Process Capital Activity | Subs/redemptions | Investor Capital |
| Generate Performance Report | Quarterly | Performance |
| Generate Regulatory Reports | Quarterly | Form PF Reporting |
| Prepare Audit Package | Year-end | Trial Balance |

## 📝 Key Formulas

### NAV Calculation
```excel
NAV = Total Assets - Total Liabilities (B71)
NAV per Unit = NAV / Units Outstanding (B72)
Reconciliation Check = NAV - (Prior NAV + Activity) should = $0 (B80)
```

### Fees
```excel
Management Fee = Committed Capital × 2% / 12
Performance Fee = (Profit - Hurdle) × 20% (with catch-up)
```

### Performance
```excel
IRR = XIRR(Cash Flows, Dates)
MOIC = (Distributions + NAV) / Called Capital
DPI = Distributions / Called Capital
RVPI = Current NAV / Called Capital
```

## 🎯 Cell Reference Quick Find

| Metric | Sheet | Cell |
|--------|-------|------|
| Total NAV | NAV Calculation | B71 |
| NAV per Unit | NAV Calculation | B72 |
| Reconciliation Check | NAV Calculation | B80 |
| Net Income | P&L Statement | B54 |
| Management Fee | Fee Calculations | B16 |
| Performance Fee | Fee Calculations | B44 |
| Fund IRR | Performance | B10 |
| Fund MOIC | Performance | B15 |

## ⚠️ Common Issues

### NAV Won't Balance
```
1. Check cell B80 for difference
2. Verify all assets recorded
3. Confirm all liabilities included
4. Review recent manual entries
```

### Fees Don't Calculate
```
1. Verify committed capital entered
2. Check Fee Calculations sheet references
3. Re-run "Calculate Fees" macro
4. Review waterfall logic
```

### IRR Shows Error
```
1. Check cash flow section in Performance sheet
2. Verify dates in chronological order
3. Ensure at least one positive and one negative flow
4. Add ending NAV as final positive value
```

### Macro Won't Run
```
1. Enable macros (File → Options → Trust Center)
2. Save as .xlsm format
3. Check VBA Editor (Alt + F11) for errors
```

## 🔍 Quality Control

### Every Month
```
□ NAV reconciliation = $0
□ P&L ties to balance sheet changes
□ Investor accounts foot to 100%
□ Fees calculated correctly
□ All reconciliations complete
```

### Every Quarter
```
□ Form PF complete
□ Performance metrics verified
□ Compliance review done
□ No limit breaches (or documented)
```

### Every Year
```
□ Trial balance balanced
□ All audit schedules prepared
□ PBC list items ready
□ Financial statements drafted
```

## 📱 Keyboard Shortcuts

| Action | Shortcut |
|--------|----------|
| Open VBA Editor | Alt + F11 |
| Run Macro | Alt + F8 |
| Recalculate | F9 or Ctrl + Alt + F9 |
| Edit Cell | F2 |
| Trace Precedents | Alt + M, P |
| Trace Dependents | Alt + M, D |
| Show Formulas | Ctrl + ` |

## 📊 Color Coding

| Color | Meaning |
|-------|---------|
| 🔵 Blue | Manual inputs (enter data here) |
| ⚫ Black | Calculated values (formulas) |
| 🟢 Green | Cross-sheet references |
| 🔴 Red | Errors or variances |

## 📞 Emergency Contacts

**Formula Issues:**
- Check [USER_GUIDE.md](docs/USER_GUIDE.md#troubleshooting)
- Review [SYSTEM_DOCUMENTATION.md](docs/SYSTEM_DOCUMENTATION.md)

**VBA Issues:**
- See [VBA_MACROS.md](docs/VBA_MACROS.md#troubleshooting)
- Debug with Alt + F11, F8 to step through

**Support:**
- GitHub Issues: [Report a bug](https://github.com/yourusername/alternative-fund-accounting/issues)
- Documentation: [Full docs](docs/)

## 🚀 Quick Start

### New User (First Time)
```
1. Read SETUP_GUIDE.md
2. Enable macros
3. Customize fund information
4. Test with sample data
5. Review with accountant
```

### Returning User (After Break)
```
1. Review last month's file
2. Update market data
3. Check for any changes needed
4. Run month-end close process
5. Follow USER_GUIDE.md workflow
```

## 📋 File Naming Convention

```
Production: Alternative_Fund_NAV_2024_10_31.xlsm
Backup: Alternative_Fund_NAV_2024_10_31_backup.xlsm
Draft: Alternative_Fund_NAV_2024_10_31_draft.xlsm
```

## 🔐 Security Reminders

```
□ Password protect files
□ Encrypt when emailing
□ Backup daily
□ Restrict access
□ Audit trail maintained
```

---

**Print this page and keep it handy!**

For detailed instructions, see the [full documentation](docs/).
