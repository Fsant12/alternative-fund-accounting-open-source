# Contributing to Alternative Investment Fund Accounting System

Thank you for your interest in contributing! This document provides guidelines for contributing to this project.

## Table of Contents
- [Code of Conduct](#code-of-conduct)
- [How to Contribute](#how-to-contribute)
- [Development Guidelines](#development-guidelines)
- [Submitting Changes](#submitting-changes)
- [Reporting Issues](#reporting-issues)

## Code of Conduct

### Our Pledge

We are committed to providing a welcoming and inclusive experience for everyone. We expect all contributors to:
- Be respectful and professional
- Accept constructive criticism gracefully
- Focus on what is best for the community
- Show empathy towards other community members

## How to Contribute

### Types of Contributions

We welcome various types of contributions:

#### 🐛 Bug Fixes
- Fix formula errors
- Correct VBA macro issues
- Resolve calculation discrepancies
- Fix documentation errors

#### ✨ New Features
- Additional asset class support
- New regulatory reports
- Enhanced analytics
- Performance improvements

#### 📖 Documentation
- Improve existing documentation
- Add examples and tutorials
- Translate documentation
- Create video guides

#### 🧪 Testing
- Test with different fund structures
- Validate calculations
- Test on different Excel versions
- Report bugs and edge cases

## Development Guidelines

### Before You Start

1. **Check existing issues** - Someone may already be working on it
2. **Open an issue** - Discuss major changes before implementing
3. **Read documentation** - Understand the system architecture
4. **Set up development environment** - Follow SETUP_GUIDE.md

### Excel Workbook Guidelines

#### Formula Standards
- Use named ranges where appropriate
- Comment complex formulas
- Avoid volatile functions (TODAY, NOW, RAND) where possible
- Maintain color coding scheme:
  - Blue: Manual inputs
  - Black: Calculated values
  - Green: Cross-sheet references
  - Red: Errors or variances

#### VBA Code Standards
```vba
' Always include:
' - Descriptive comments
' - Error handling
' - Variable declarations (Option Explicit)
' - Meaningful variable names

Sub ExampleMacro()
    '
    ' ExampleMacro - Brief description of what it does
    ' Author: Your Name
    ' Date: YYYY-MM-DD
    '
    On Error GoTo ErrorHandler
    
    Dim ws As Worksheet
    Dim result As Double
    
    ' Your code here
    
    Exit Sub
    
ErrorHandler:
    MsgBox "Error: " & Err.Description, vbCritical
End Sub
```

#### Testing Checklist
Before submitting changes:
- [ ] All formulas calculate correctly
- [ ] No #REF!, #VALUE!, or #NAME? errors
- [ ] NAV reconciliation balances
- [ ] Macros run without errors
- [ ] Documentation updated
- [ ] Tested on Excel 2016 and later
- [ ] Cross-sheet links work correctly
- [ ] Validation rules intact

### Documentation Standards

#### Markdown Style
- Use clear, concise language
- Include code examples where relevant
- Add screenshots for complex procedures
- Keep line length reasonable (~80-100 characters)
- Use proper heading hierarchy

#### Documentation Structure
```markdown
# Main Heading (H1)

Brief introduction paragraph.

## Section Heading (H2)

Content here.

### Subsection Heading (H3)

More specific content.

#### Details (H4)

Detailed information.
```

## Submitting Changes

### Step-by-Step Process

1. **Fork the repository**
   ```bash
   # Click "Fork" on GitHub
   git clone https://github.com/YOUR-USERNAME/alternative-fund-accounting.git
   cd alternative-fund-accounting
   ```

2. **Create a branch**
   ```bash
   git checkout -b feature/your-feature-name
   # or
   git checkout -b fix/your-bug-fix
   ```

3. **Make your changes**
   - Follow the development guidelines
   - Test thoroughly
   - Update documentation

4. **Commit your changes**
   ```bash
   git add .
   git commit -m "Brief description of changes"
   ```

   **Commit message format:**
   ```
   Type: Brief description (50 chars or less)

   More detailed explanation if needed. Wrap at 72 characters.
   Explain what and why, not how.

   - Bullet points okay
   - Reference issues: Fixes #123
   ```

   **Types:**
   - `feat`: New feature
   - `fix`: Bug fix
   - `docs`: Documentation changes
   - `style`: Formatting changes
   - `refactor`: Code restructuring
   - `test`: Adding tests
   - `chore`: Maintenance tasks

5. **Push to your fork**
   ```bash
   git push origin feature/your-feature-name
   ```

6. **Create Pull Request**
   - Go to original repository on GitHub
   - Click "New Pull Request"
   - Select your fork and branch
   - Fill out the PR template

### Pull Request Guidelines

#### PR Title Format
```
[Type] Brief description (50 chars or less)
```

Examples:
- `[Feature] Add real estate valuation module`
- `[Fix] Correct IRR calculation for negative cash flows`
- `[Docs] Improve setup guide with screenshots`

#### PR Description Template
```markdown
## Description
Brief description of what this PR does.

## Type of Change
- [ ] Bug fix
- [ ] New feature
- [ ] Documentation update
- [ ] Performance improvement
- [ ] Code refactoring

## Changes Made
- Change 1
- Change 2
- Change 3

## Testing
- [ ] Tested on Excel 2016
- [ ] Tested on Excel 365
- [ ] All formulas calculate correctly
- [ ] Macros run without errors
- [ ] Documentation updated

## Screenshots (if applicable)
Add screenshots to help explain your changes.

## Related Issues
Fixes #123
Related to #456

## Checklist
- [ ] Code follows project style guidelines
- [ ] Self-review completed
- [ ] Comments added for complex code
- [ ] Documentation updated
- [ ] No new warnings or errors
- [ ] Tested with sample data
```

## Reporting Issues

### Bug Reports

Use this template for bug reports:

```markdown
**Describe the bug**
A clear description of what the bug is.

**To Reproduce**
Steps to reproduce:
1. Go to '...'
2. Click on '....'
3. Enter value '....'
4. See error

**Expected behavior**
What you expected to happen.

**Screenshots**
If applicable, add screenshots.

**Environment:**
 - Excel Version: [e.g. Excel 2019, Office 365]
 - Operating System: [e.g. Windows 10, macOS]
 - Workbook: [e.g. Alternative_Fund_NAV.xlsx]
 - Sheet: [e.g. NAV Calculation]

**Additional context**
Any other relevant information.
```

### Feature Requests

Use this template for feature requests:

```markdown
**Is your feature request related to a problem?**
A clear description of the problem.

**Describe the solution you'd like**
What you want to happen.

**Describe alternatives you've considered**
Alternative solutions or features.

**Additional context**
Any other relevant information, mockups, or examples.

**Use Case**
How would this feature be used?
```

## Code Review Process

### What to Expect

1. **Initial Review** - Within 1-2 weeks
2. **Feedback** - Reviewer may request changes
3. **Iteration** - Make requested changes
4. **Approval** - At least one maintainer approval required
5. **Merge** - Merged into main branch

### Review Criteria

Reviewers will check:
- Code quality and style
- Correctness of calculations
- Documentation completeness
- Test coverage
- Breaking changes noted
- Performance impact
- Security implications

## Development Setup

### Required Tools
- Microsoft Excel 2016 or later
- Git for version control
- Text editor (VSCode, Sublime, etc.)
- GitHub account

### Recommended Tools
- Excel Formula Beautifier
- VBA Code Formatter
- Markdown Preview Enhanced
- Git GUI client (SourceTree, GitHub Desktop)

## Recognition

Contributors will be:
- Added to CONTRIBUTORS.md
- Mentioned in release notes
- Credited in documentation

## Questions?

- 📖 Check [documentation](docs/)
- 💬 Open a [discussion](https://github.com/yourusername/alternative-fund-accounting/discussions)
- 📧 Contact maintainers

## License

By contributing, you agree that your contributions will be licensed under the same MIT License that covers the project.

---

Thank you for contributing to the Alternative Investment Fund Accounting System! 🎉
