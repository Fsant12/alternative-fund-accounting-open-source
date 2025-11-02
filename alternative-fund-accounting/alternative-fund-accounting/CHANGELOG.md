# Changelog

All notable changes to the Alternative Investment Fund Accounting System will be documented in this file.

The format is based on [Keep a Changelog](https://keepachangelog.com/en/1.0.0/),
and this project adheres to [Semantic Versioning](https://semver.org/spec/v2.0.0.html).

## [Unreleased]

### To Do
- Fix 36 minor formula reference errors documented in SYSTEM_DOCUMENTATION.md
- Add Python scripts for data import/export
- Create web interface for investor portal
- Add multi-currency support
- Implement automated email notifications
- Create mobile-friendly investor statements

## [1.0.0] - 2025-11-02

### Added - Initial Release

#### Core Workbooks
- **Alternative_Fund_NAV.xlsx** - Primary operations workbook
  - NAV Calculation sheet with assets, liabilities, and reconciliation
  - P&L Statement (GAAP) with realized/unrealized gains
  - Investor Capital accounts with MOIC tracking
  - Fee Calculations with management and performance fees
  - Performance metrics (IRR, DPI, RVPI)

- **Alternative_Fund_Regulatory.xlsx** - Regulatory and audit support
  - Form PF Reporting (Sections 1a-2)
  - Trial Balance with debit/credit verification
  - Audit Schedules (investment, cash, fee reconciliations)
  - Compliance Monitoring with limit tracking

#### VBA Macros
- Process Month-End Close - Automates NAV calculation
- Calculate Fees - Management and performance fees
- Process Capital Activity - Subscriptions/redemptions
- Generate Performance Report - IRR and MOIC analytics
- Generate Regulatory Reports - Form PF preparation
- Prepare Audit Package - Audit schedule compilation

#### Documentation
- README.md with comprehensive project overview
- SETUP_GUIDE.md with installation instructions
- USER_GUIDE.md with operational procedures
- SYSTEM_DOCUMENTATION.md with technical details
- VBA_MACROS.md with macro code and customization
- CONTRIBUTING.md with contribution guidelines

#### Additional Files
- .gitignore for Excel temporary files
- LICENSE (MIT) with disclaimer
- CHANGELOG.md (this file)

### Features
- 260+ interconnected formulas
- GAAP-compliant financial statements
- Complete audit trail
- Automated month-end close process
- Performance fee waterfall with hurdle
- Compliance limit monitoring
- Multi-investor capital tracking

### Known Issues
- 36 minor formula reference errors requiring correction
- Details documented in SYSTEM_DOCUMENTATION.md
- All errors are simple cell reference fixes
- Core functionality not affected

## Version History

### Version Numbering
- **Major (X.0.0)**: Breaking changes, major new features
- **Minor (1.X.0)**: New features, significant enhancements
- **Patch (1.0.X)**: Bug fixes, minor improvements

### Future Versions

#### [1.1.0] - Planned
- Fix all known formula errors
- Add data validation rules
- Enhance error checking
- Improve macro performance
- Add user input validation

#### [1.2.0] - Planned
- Python integration scripts
- Automated data import from administrator
- Email notification system
- Enhanced reporting templates

#### [2.0.0] - Future
- Multi-currency support
- Multi-fund consolidation
- Web-based investor portal
- API integrations
- Advanced analytics dashboard

## Contributing

We welcome contributions! See [CONTRIBUTING.md](CONTRIBUTING.md) for guidelines.

## Support

- 📖 [Documentation](docs/)
- 🐛 [Report Issues](https://github.com/yourusername/alternative-fund-accounting/issues)
- 💬 [Discussions](https://github.com/yourusername/alternative-fund-accounting/discussions)

---

**Note:** Dates are in YYYY-MM-DD format (ISO 8601)
