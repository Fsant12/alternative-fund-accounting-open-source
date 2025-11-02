# 📖 User Guide

Complete operational guide for daily, monthly, quarterly, and annual fund accounting procedures.

## Table of Contents
- [Daily Operations](#daily-operations)
- [Monthly Close Process](#monthly-close-process)
- [Quarterly Reporting](#quarterly-reporting)
- [Annual Audit](#annual-audit)
- [Capital Activity](#capital-activity)
- [Troubleshooting](#troubleshooting)

## Daily Operations

### Morning Routine (15-30 minutes)

#### 1. Update Market Prices

Open `Alternative_Fund_NAV.xlsx` → NAV Calculation sheet

**For liquid securities:**
- Update fair values in column C (rows 26-30)
- Sources: Bloomberg, portfolio accounting system, administrator
- Double-check market data for accuracy

**Quick method:**
- If you have market data in CSV, copy-paste values
- Use Excel's Data → From Text to import prices
- Match securities by CUSIP or ticker

#### 2. Review Cash Position

Check cash balances (rows 38-40):
- Bank accounts reconciled to online banking
- Update any intraday movements
- Flag any unexpected transactions

#### 3. Monitor NAV

Review key metrics:
- **Cell B71:** Current NAV - should be reasonable vs. prior day
- **Cell B72:** NAV per unit - check for large movements
- **Cell B80:** Difference - should always equal $0.00

**Red flags:**
- NAV change >5% without explanation
- NAV per unit variance >2%
- Reconciliation difference ≠ $0

#### 4. Quick Checks

Run these daily validations:
```
□ All formulas calculating (no #REF! or #VALUE! errors)
□ Cash balance matches bank
□ No compliance breaches (check Compliance Monitoring sheet)
□ Email alerts for limit violations
```

### Trade Settlement (As Needed)

When trades settle:

1. **Update NAV Calculation sheet:**
   - Add new position or update existing
   - Record cost basis in column B
   - Enter fair value in column C
   - System auto-calculates unrealized gain/loss

2. **Record transaction in P&L:**
   - Realized gains go to P&L sheet (rows 9-14)
   - Unrealized changes auto-update from NAV sheet

3. **Update cash:**
   - Reduce cash for purchases
   - Increase cash for sales
   - Record any fees or commissions

### Daily Monitoring

**What to watch:**
- Large position movements (>10%)
- New compliance limit approaches
- Unusual cash flows
- Derivative margin calls
- Covenant cushion reduction

## Monthly Close Process

### Timeline: 5-7 business days after month-end

### Day 1: Preparation (2-3 hours)

#### 1. Gather Data

Collect required information:
```
□ Bank statements (all accounts)
□ Brokerage statements
□ Private investment valuations
□ Expense invoices
□ Interest/dividend notices
□ Capital call/distribution notices
```

#### 2. Reconcile Positions

Open `Alternative_Fund_NAV.xlsx` → NAV Calculation sheet

**For each asset:**
- Confirm position matches administrator
- Update quantity if discrepancies found
- Research any breaks

**Reconciliation format:**
```
Asset X:
  Fund books:        1,000 shares @ $50.00 = $50,000
  Administrator:     1,000 shares @ $50.00 = $50,000
  Variance:          $0 ✓
```

#### 3. Update Fair Values

**Liquid investments (rows 26-30):**
- Use month-end closing prices
- Source: Administrator, Bloomberg, official pricing service

**Illiquid investments (rows 14-23):**
- Use quarterly valuations (interpolate for interim months)
- Document valuation source and date
- Update fair value in column C

**Example:**
```
Real Estate Property A:
  Q1 valuation: $10,000,000 (3/31)
  Q2 valuation: $10,500,000 (6/30)
  April value:  $10,167,000 (interpolated)
```

### Day 2: Run Month-End Close (1-2 hours)

#### 1. Pre-Close Checklist

Verify before running automation:
```
□ All positions reconciled
□ Fair values updated
□ Cash balances confirmed
□ Trade settlements recorded
□ Expense accruals reviewed
□ Cross-sheet links working
```

#### 2. Execute Month-End Close

**Run the macro:**
1. Open NAV Calculation sheet
2. Click "Process Month-End Close" button (or Alt + F8 → select macro)
3. Confirm the month-end date
4. Review the results

**What the macro does:**
- Updates valuation date (cell B8)
- Recalculates all formulas
- Checks for errors in key cells
- Validates NAV reconciliation
- Updates all linked sheets
- Displays summary results

#### 3. Review Outputs

**Check these key areas:**

**NAV Calculation sheet:**
- Cell B71: Total NAV - reasonable?
- Cell B80: Difference = $0.00?
- Row 73: NAV per unit - expected?
- Rows 75-76: Leverage ratios - within limits?

**P&L Statement sheet:**
- Total income/expenses reasonable
- Realized vs. unrealized breakdown makes sense
- Period-over-period trends logical

**Common issues:**
- Difference ≠ $0: Check for missing liabilities or manual entry errors
- NAV spike: Review large unrealized gains, verify fair values
- NAV drop: Check for unrecorded distributions or expenses

### Day 3: Fee Calculations (1 hour)

#### 1. Calculate Management Fee

**Run the macro:**
1. Go to Fee Calculations sheet
2. Click "Calculate Fees" button
3. Review calculations

**Manual verification:**
```
Management Fee = Committed Capital × Annual Rate / 12
Example: $25,000,000 × 2.0% / 12 = $41,667 per month
```

#### 2. Calculate Performance Fee

**Waterfall logic:**
1. Calculate LP total value: Called Capital + Current NAV
2. Calculate hurdle: Called Capital × (1 + Hurdle Rate)
3. Profit above hurdle: LP Value - Hurdle
4. GP catch-up: Min(Profit × Catch-up%, Profit × Carry / (100-Carry))
5. Remaining profit × Carry rate

**Review cells B25-B44** for detailed waterfall

#### 3. Accrue Fees

The macro automatically:
- Updates fee accruals in NAV Calculation sheet
- Records fee expense in P&L Statement
- Updates GP allocation in Investor Capital sheet

### Day 4: Investor Capital Accounts (1-2 hours)

#### 1. Allocate Income

Open Investor Capital sheet:
- Net income auto-allocates by ownership %
- Verify allocation percentages sum to 100%
- Check capital account movements

#### 2. Process Capital Activity (If Any)

**If subscriptions occurred:**
1. Enter new capital call amount
2. Update ownership percentages
3. Run "Process Capital Activity" macro
4. Recalculate allocations

**If distributions occurred:**
1. Enter distribution amounts by investor
2. Update ownership if based on distribution
3. Record in capital activity section
4. Run macro to process

#### 3. Calculate MOIC Metrics

Auto-calculated in columns G-I:
- **MOIC** = (Distributions + Current NAV) / Called Capital
- **DPI** = Distributions / Called Capital  
- **RVPI** = Current NAV / Called Capital

### Day 5: Performance & Review (1-2 hours)

#### 1. Update Performance Sheet

Run "Generate Performance Report" macro:
- IRR calculation updates (XIRR formula)
- MOIC metrics refresh
- Time-weighted return calculates

#### 2. Quality Control Review

**Critical checks:**
```
□ NAV reconciliation balances
□ P&L ties to balance sheet changes
□ Investor capital accounts foot
□ Fees calculated correctly
□ Performance metrics reasonable
□ All reconciliations complete
```

#### 3. Management Review

Prepare summary for management:
- NAV: $XX,XXX,XXX (±X.X% vs prior month)
- Net income: $XXX,XXX
- IRR: X.X%
- Key events/drivers this month
- Any compliance issues or concerns

### Day 6-7: Investor Reporting (2-3 hours)

#### 1. Generate Statements

Create investor capital statements:
- Beginning capital balance
- Income allocation
- Capital calls/distributions
- Ending capital balance
- MOIC and ownership percentage

#### 2. Prepare Packages

Investor packages typically include:
- Capital account statement
- Monthly NAV summary
- Performance metrics (if quarterly)
- Manager commentary (from investment team)

#### 3. Review and Send

- Get manager approval on statements
- Send via secure portal or encrypted email
- File copies for audit trail

## Quarterly Reporting

### Additional Quarterly Tasks (3-5 hours)

#### 1. Form PF Preparation

Open `Alternative_Fund_Regulatory.xlsx` → Form PF Reporting sheet

**Complete each section:**
- **Section 1a:** Fund identification, AUM
- **Section 1b:** Leverage metrics (auto-calculated)
- **Section 1c:** Investor breakdown by type
- **Section 2:** Liquidity profile

Run "Generate Regulatory Reports" macro to populate

#### 2. Performance Reporting

**Create comprehensive performance report:**
- Since-inception IRR and MOIC
- Annual returns
- Quarterly attribution by asset class
- Benchmark comparisons
- Top/bottom performers

Use "Generate Performance Report" macro

#### 3. Compliance Review

Open Compliance Monitoring sheet:
- Review all limits (investment, leverage, concentration)
- Document any breaches with explanations
- Prepare board report on compliance status
- Update limit monitoring if needed

#### 4. Board Package

Typical quarterly board materials:
- Financial statements (BS, P&L, Changes in Net Assets)
- Performance dashboard
- Portfolio summary
- Compliance report
- Pipeline/market update (from investment team)

## Annual Audit

### Audit Preparation (5-10 hours)

#### 1. Run Audit Package Macro

Execute "Prepare Audit Package" macro:
- Generates all audit schedules
- Prepares reconciliations
- Compiles supporting documentation

#### 2. Trial Balance

Open `Alternative_Fund_Regulatory.xlsx` → Trial Balance sheet

**Verification:**
- Total debits = Total credits
- All accounts properly classified
- Reconcile to NAV Calculation sheet
- Review unusual balances

#### 3. Audit Schedules

Complete all schedules in Audit Schedules sheet:

**Schedule A - Investment Reconciliation:**
- Fund books vs. Administrator
- Investigate and document all variances
- Get administrator confirmation

**Schedule B - Cash Reconciliation:**
- Book balance vs. Bank balance
- Outstanding checks/deposits
- Bank confirmation letters

**Schedule C - Fee Calculations:**
- Document management fee calculation
- Support performance fee waterfall
- Provide partnership agreement excerpts

#### 4. PBC (Provided By Client) List

Prepare documents for auditors:
```
□ Bank statements (all months)
□ Brokerage statements
□ Investment valuations
□ Partnership agreement
□ Offering documents
□ Board minutes
□ Capital call/distribution notices
□ Fee calculation support
□ Significant contracts
□ Legal confirmations
```

#### 5. Audit Fieldwork

During audit:
- Respond promptly to information requests
- Explain methodology and calculations
- Provide additional support as needed
- Document all audit adjustments
- Review draft financial statements

## Capital Activity

### Processing Subscriptions

#### New Investor Onboarding

1. **Add to Investor Capital sheet:**
   - Insert new row
   - Enter investor name
   - Enter committed capital
   - Initial called capital (if applicable)
   - Calculate ownership percentage

2. **Update ownership:**
   - Recalculate all ownership percentages
   - Ensure sum = 100%
   - Adjust prior investors' percentages

3. **Run macro:**
   - Execute "Process Capital Activity"
   - Verify allocations recalculate
   - Update capital accounts

### Processing Redemptions

#### Full Redemption

1. **Calculate redemption value:**
   - Current capital account balance
   - Any accrued income
   - Less any fees or penalties

2. **Record distribution:**
   - Update Investor Capital sheet
   - Reduce ownership percentage
   - Run "Process Capital Activity" macro

3. **Adjust allocations:**
   - Remove investor row or mark inactive
   - Redistribute ownership to remaining investors

#### Partial Redemption

1. **Calculate partial value:**
   - Percentage to redeem × Capital account
   - Reduce commitment and ownership proportionally

2. **Process:**
   - Update commitment amount
   - Adjust ownership percentage
   - Record distribution
   - Run macro

### Capital Calls

#### Process Flow

1. **Determine call amount:**
   - Investment needs
   - Operating expenses
   - Per partnership agreement terms

2. **Calculate pro-rata:**
   - Each investor's commitment × Call percentage
   - Record in Investor Capital sheet
   - Update called capital column

3. **Issue notices:**
   - 10-30 days advance notice (per agreement)
   - Clear payment instructions
   - Use tracking system

4. **Record receipts:**
   - Update cash when received
   - Mark investor as funded
   - Follow up on late payments

## Troubleshooting

### Common Issues

#### NAV Won't Balance (B80 ≠ $0)

**Diagnosis:**
- Check that all assets have corresponding entries
- Verify liabilities are recorded
- Look for manual entry errors
- Review partnership equity

**Solution:**
1. Trace formula in B80
2. Check if Assets - Liabilities = Equity
3. Review recent manual entries
4. Compare to prior month

#### Fees Don't Calculate

**Diagnosis:**
- Check macro is enabled
- Verify cell references in Fee Calculations sheet
- Ensure committed capital is entered

**Solution:**
1. Manually verify formula in B16 (management fee)
2. Check B44 (performance fee)
3. Review waterfall logic in B25-B43
4. Re-run "Calculate Fees" macro

#### IRR Shows Error

**Diagnosis:**
- XIRR formula needs valid cash flows
- Dates must be in chronological order
- At least one positive and one negative cash flow

**Solution:**
1. Check Performance sheet cash flow section
2. Verify dates are sequential
3. Ensure format: calls (negative), distributions (positive)
4. Add ending NAV as final positive cash flow

#### Macros Won't Run

**Diagnosis:**
- Macros not enabled
- Workbook not saved as .xlsm
- VBA code errors

**Solution:**
1. File → Options → Trust Center → Enable macros
2. Save As → .xlsm format
3. Alt + F11 → Check for VBA errors
4. Debug code step-by-step (F8 key)

### Getting Help

If you encounter issues:

1. **Check documentation:**
   - Review this User Guide
   - See [SYSTEM_DOCUMENTATION.md](SYSTEM_DOCUMENTATION.md)
   - Check [SETUP_GUIDE.md](SETUP_GUIDE.md)

2. **Formula troubleshooting:**
   - Click on error cell
   - Press F2 to edit formula
   - Trace precedents (Formulas → Trace Precedents)
   - Check referenced cells

3. **Contact support:**
   - Open GitHub issue with details
   - Describe: what you did, what happened, what you expected
   - Include screenshots if helpful

4. **Consult professionals:**
   - Your accountant for methodology questions
   - Your auditor for reporting questions
   - IT support for Excel/VBA issues

## Best Practices

### Daily
- Update market data in morning
- Review NAV for large movements
- Monitor compliance limits
- Maintain detailed logs of unusual items

### Monthly
- Complete close within 7 business days
- Document all significant items
- Save dated versions: "NAV_2024_10_31.xlsm"
- Review with investment team

### Quarterly
- Comprehensive compliance review
- Detailed performance analysis
- Board reporting package
- Investor communication

### Annual
- Full audit preparation
- Comprehensive testing
- Process improvement review
- System enhancement evaluation

---

**Remember:** Always maintain proper audit trails, document significant judgments, and review outputs for reasonableness!
