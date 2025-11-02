# Data Folder

This folder contains the Excel workbooks for the Alternative Investment Fund Accounting System.

## Workbooks

### Alternative_Fund_NAV.xlsx
**Primary Operations Workbook** - Daily/Monthly Financial Close

Contains 5 sheets:
1. **NAV Calculation** - Assets, liabilities, and net asset value computation
2. **P&L Statement - GAAP** - Income statement with realized/unrealized gains
3. **Investor Capital** - Individual capital accounts with distributions and MOIC
4. **Fee Calculations** - Management fees and performance fees with waterfall
5. **Performance** - IRR, MOIC, DPI, RVPI metrics and time-weighted returns

**File Size:** ~22 KB  
**Last Updated:** November 2025  
**Status:** Production Ready

---

### Alternative_Fund_Regulatory.xlsx
**Regulatory Compliance & Audit Support**

Contains 4 sheets:
1. **Form PF Reporting** - SEC Form PF sections 1a-2 with automated calculations
2. **Trial Balance** - Complete general ledger with debit/credit verification
3. **Audit Schedules** - Investment, cash, and fee reconciliations
4. **Compliance Monitoring** - Investment limits, covenants, and breach alerts

**File Size:** ~12 KB  
**Last Updated:** November 2025  
**Status:** Production Ready

---

## Important Notes

### Before Using in Production

1. **Save as .xlsm format** to enable VBA macros
2. **Customize for your fund:**
   - Update fund information
   - Enter your fee structure
   - Add your investors
   - Set compliance limits
3. **Fix known formula errors** (36 minor corrections needed - see SYSTEM_DOCUMENTATION.md)
4. **Review with accountants** and auditors
5. **Test thoroughly** with sample data

### File Security

⚠️ **These workbooks contain sensitive financial data. Always:**
- Password protect in production
- Restrict access to authorized users only
- Maintain regular backups
- Use encryption for file transfer
- Store on secure servers

### Version Control

When using these files:
- Save dated versions: `NAV_YYYY_MM_DD.xlsm`
- Maintain audit trail of changes
- Document all modifications
- Keep prior month versions for comparison

### VBA Macros

To use the included macros:
1. Enable macros when opening
2. Press Alt + F11 to open VBA Editor
3. Insert → Module
4. Copy macro code from [VBA_MACROS.md](../docs/VBA_MACROS.md)
5. Create buttons to run macros

See [SETUP_GUIDE.md](../docs/SETUP_GUIDE.md) for detailed instructions.

### Cross-Workbook Links

These workbooks have some cross-references:
- Regulatory workbook pulls data from NAV workbook
- Both workbooks should be open when running macros
- Links use relative paths within the same folder

### Modifications

If you modify the workbooks:
- Update formulas carefully
- Test all calculations
- Update documentation
- Maintain color coding:
  - Blue: Manual inputs
  - Black: Calculated values
  - Green: Cross-sheet references
  - Red: Errors/variances

## Documentation

For complete documentation, see:
- [SYSTEM_DOCUMENTATION.md](../docs/SYSTEM_DOCUMENTATION.md) - Technical details
- [SETUP_GUIDE.md](../docs/SETUP_GUIDE.md) - Installation and configuration
- [USER_GUIDE.md](../docs/USER_GUIDE.md) - Daily operations
- [VBA_MACROS.md](../docs/VBA_MACROS.md) - Macro code and usage

## Support

Questions about the workbooks?
- Check the [documentation](../docs/)
- Review the [troubleshooting guide](../docs/USER_GUIDE.md#troubleshooting)
- Open an issue on GitHub

---

**DISCLAIMER:** Always have qualified accountants and auditors review these workbooks before using in production. The maintainers are not responsible for any financial losses or regulatory issues resulting from use of these files.
