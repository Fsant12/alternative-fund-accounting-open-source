# 🚀 GitHub Setup Guide

Complete guide to pushing this Alternative Investment Fund Accounting System to GitHub.

## Table of Contents
- [Prerequisites](#prerequisites)
- [Quick Start](#quick-start)
- [Detailed Setup](#detailed-setup)
- [Repository Settings](#repository-settings)
- [Best Practices](#best-practices)

## Prerequisites

### Required
- ✅ Git installed on your computer ([Download Git](https://git-scm.com/downloads))
- ✅ GitHub account ([Sign up](https://github.com/signup))
- ✅ Basic command line knowledge

### Verify Git Installation
```bash
git --version
# Should output: git version 2.x.x or higher
```

## Quick Start

### Option 1: Command Line (Recommended)

```bash
# 1. Navigate to your project folder
cd /path/to/alternative-fund-accounting

# 2. Initialize git repository
git init

# 3. Add all files
git add .

# 4. Create first commit
git commit -m "Initial commit: Alternative Fund Accounting System v1.0"

# 5. Create repository on GitHub (via web interface), then:
git remote add origin https://github.com/YOUR-USERNAME/alternative-fund-accounting.git

# 6. Push to GitHub
git branch -M main
git push -u origin main
```

### Option 2: GitHub Desktop (Easier for Beginners)

1. Download [GitHub Desktop](https://desktop.github.com/)
2. File → Add Local Repository → Select folder
3. Create repository on GitHub.com
4. Publish repository from GitHub Desktop

## Detailed Setup

### Step 1: Create GitHub Repository

#### Via Web Interface

1. Go to [GitHub.com](https://github.com)
2. Click the **+** icon in top right → **New repository**
3. Fill in repository details:

```
Repository name: alternative-fund-accounting
Description: GAAP-compliant Excel-based accounting system for alternative investment funds
Visibility: Public (or Private if you prefer)

❌ DO NOT initialize with README, .gitignore, or license
   (we already have these files)
```

4. Click **Create repository**
5. **Save the repository URL** shown on the next page

#### Via GitHub CLI (Optional)

If you have [GitHub CLI](https://cli.github.com/) installed:

```bash
gh repo create alternative-fund-accounting --public --description "GAAP-compliant Excel-based accounting system for alternative investment funds"
```

### Step 2: Initialize Local Repository

Open terminal/command prompt and navigate to your project:

```bash
# Windows
cd C:\path\to\alternative-fund-accounting

# Mac/Linux
cd /path/to/alternative-fund-accounting

# Initialize git repository
git init
```

### Step 3: Configure Git (First Time Only)

Set your identity:

```bash
git config --global user.name "Your Name"
git config --global user.email "your.email@example.com"
```

Verify configuration:
```bash
git config --list
```

### Step 4: Stage Files

Add all files to staging area:

```bash
# Add everything
git add .

# Or add specific files/folders
git add README.md
git add docs/
git add data/
```

Check what will be committed:
```bash
git status
```

You should see:
```
On branch main
Changes to be committed:
  new file: .gitignore
  new file: CHANGELOG.md
  new file: CONTRIBUTING.md
  new file: LICENSE
  new file: README.md
  new file: data/Alternative_Fund_NAV.xlsx
  new file: data/Alternative_Fund_Regulatory.xlsx
  new file: docs/SETUP_GUIDE.md
  new file: docs/SYSTEM_DOCUMENTATION.md
  new file: docs/USER_GUIDE.md
  new file: docs/VBA_MACROS.md
```

### Step 5: Create Initial Commit

```bash
git commit -m "Initial commit: Alternative Fund Accounting System v1.0

- Add comprehensive Excel workbooks for NAV and regulatory reporting
- Include 6 VBA macros for automation
- Add complete documentation suite
- GAAP-compliant with audit support
- 260+ interconnected formulas"
```

### Step 6: Connect to GitHub

Link your local repository to GitHub:

```bash
git remote add origin https://github.com/YOUR-USERNAME/alternative-fund-accounting.git

# Verify remote URL
git remote -v
```

### Step 7: Push to GitHub

```bash
# Create main branch and push
git branch -M main
git push -u origin main
```

You may be prompted for authentication:
- **Personal Access Token** (recommended)
- Username and password (deprecated)

### Step 8: Verify on GitHub

1. Go to `https://github.com/YOUR-USERNAME/alternative-fund-accounting`
2. You should see all files
3. README.md displays automatically on the repository page

## Repository Settings

### Configure Repository

After pushing, configure your repository settings:

#### 1. About Section

Click ⚙️ gear icon next to "About" on main repository page:

```
Description: GAAP-compliant Excel-based accounting system for alternative investment funds
Website: (optional - your documentation site)
Topics: excel, finance, accounting, private-equity, hedge-funds, vba, gaap, nav-calculation
✅ Include in the home page
```

#### 2. Enable Features

Go to Settings → General:

```
Features:
✅ Wikis (for additional documentation)
✅ Issues (for bug tracking)
✅ Projects (for roadmap)
✅ Discussions (for community)
```

#### 3. Branch Protection (Recommended)

Settings → Branches → Add rule:

```
Branch name pattern: main

Protect matching branches:
✅ Require pull request reviews before merging
✅ Require status checks to pass before merging
✅ Require conversation resolution before merging
✅ Include administrators
```

#### 4. Security

Settings → Security → Code security and analysis:

```
✅ Dependency graph
✅ Dependabot alerts
✅ Dependabot security updates
```

### Create Topics/Tags

Add topics to help others discover your repository:

```
excel, vba, finance, accounting, investment-funds, 
private-equity, hedge-funds, nav-calculation, gaap, 
regulatory-reporting, sec-form-pf, audit, irr, moic
```

### Add Repository Labels

Settings → Labels → New label:

Suggested labels:
- `bug` - Something isn't working
- `enhancement` - New feature request
- `documentation` - Documentation improvements
- `formula-error` - Excel formula issues
- `vba-macro` - VBA macro related
- `help-wanted` - Extra attention needed
- `good-first-issue` - Good for newcomers

## Best Practices

### Commit Messages

Use clear, descriptive commit messages:

**Format:**
```
Type: Brief description (50 chars or less)

More detailed explanation if needed (wrap at 72 chars).
Can be multiple paragraphs.

- Bullet points are okay
- Reference issues: Fixes #123, Relates to #456
```

**Types:**
- `feat:` New feature
- `fix:` Bug fix
- `docs:` Documentation changes
- `style:` Formatting, no code change
- `refactor:` Code refactoring
- `test:` Adding tests
- `chore:` Maintenance

**Examples:**
```bash
git commit -m "feat: Add multi-currency support to NAV calculation"

git commit -m "fix: Correct IRR formula for negative cash flows

The XIRR function was failing when cash flows started with 
distributions before any capital calls. Updated to handle 
this edge case.

Fixes #42"

git commit -m "docs: Update setup guide with Mac instructions"
```

### Branching Strategy

Use branches for development:

```bash
# Create feature branch
git checkout -b feature/new-asset-class

# Make changes, commit
git add .
git commit -m "feat: Add cryptocurrency asset class"

# Push feature branch
git push -u origin feature/new-asset-class

# Create Pull Request on GitHub
# After approval, merge to main
```

### .gitignore Best Practices

The included `.gitignore` handles most cases, but customize if needed:

```bash
# Add custom ignore patterns
echo "my-private-data/" >> .gitignore
git add .gitignore
git commit -m "chore: Ignore private data folder"
```

### File Size Limits

GitHub has file size limits:
- **Recommended max:** 50 MB per file
- **Hard limit:** 100 MB per file

If you have large Excel files:
```bash
# Check file sizes
ls -lh data/*.xlsx

# If too large, consider:
# 1. Using Git LFS (Large File Storage)
# 2. Linking to external storage
# 3. Compressing files
```

### Regular Commits

Commit regularly with meaningful messages:

```bash
# After fixing formula errors
git add .
git commit -m "fix: Correct 36 formula reference errors"
git push

# After updating documentation
git add docs/
git commit -m "docs: Add troubleshooting section to user guide"
git push
```

## Common Commands

### Checking Status
```bash
git status              # See changed files
git diff                # See changes in detail
git log                 # View commit history
git log --oneline       # Compact commit history
```

### Making Changes
```bash
git add file.txt        # Stage specific file
git add .               # Stage all changes
git commit -m "message" # Commit staged changes
git push                # Push to GitHub
```

### Undoing Changes
```bash
git restore file.txt    # Discard changes to file
git reset HEAD~1        # Undo last commit (keep changes)
git reset --hard HEAD~1 # Undo last commit (discard changes)
```

### Working with Branches
```bash
git branch              # List branches
git branch new-branch   # Create branch
git checkout branch     # Switch to branch
git merge branch        # Merge branch into current
git branch -d branch    # Delete branch
```

### Syncing with Remote
```bash
git fetch               # Download changes
git pull                # Download and merge changes
git push                # Upload commits
```

## Troubleshooting

### Authentication Issues

**Problem:** "remote: Support for password authentication was removed"

**Solution:** Use Personal Access Token (PAT)

1. GitHub.com → Settings → Developer settings → Personal access tokens → Tokens (classic)
2. Generate new token with `repo` scope
3. Copy token (save it somewhere safe!)
4. Use token as password when pushing:
   ```bash
   Username: your-username
   Password: ghp_your_token_here
   ```

Or configure credential helper:
```bash
# Store credentials
git config --global credential.helper store
# Next push will save credentials
```

### Large Files Error

**Problem:** "error: file too large"

**Solution:** Use Git LFS
```bash
# Install Git LFS
git lfs install

# Track Excel files
git lfs track "*.xlsx"
git lfs track "*.xlsm"

# Add .gitattributes
git add .gitattributes
git commit -m "chore: Configure Git LFS for Excel files"
```

### Merge Conflicts

If you get merge conflicts:

```bash
# 1. Open conflicted files
# 2. Look for conflict markers:
<<<<<<< HEAD
your changes
=======
other changes
>>>>>>> branch-name

# 3. Edit to resolve
# 4. Stage resolved files
git add resolved-file.txt

# 5. Complete merge
git commit -m "merge: Resolve conflicts in formula updates"
```

### Push Rejected

**Problem:** "Updates were rejected because the remote contains work..."

**Solution:**
```bash
# Pull latest changes first
git pull origin main

# Resolve any conflicts
# Then push
git push origin main
```

## Additional Resources

### Learning Git
- [Git Documentation](https://git-scm.com/doc)
- [GitHub Guides](https://guides.github.com/)
- [Interactive Git Tutorial](https://learngitbranching.js.org/)
- [Git Cheat Sheet](https://training.github.com/downloads/github-git-cheat-sheet.pdf)

### GitHub Features
- [GitHub Issues](https://guides.github.com/features/issues/)
- [Pull Requests](https://docs.github.com/en/pull-requests)
- [GitHub Actions](https://docs.github.com/en/actions)
- [GitHub Pages](https://pages.github.com/) (for hosting documentation)

### Community
- [GitHub Community Forum](https://github.community/)
- [Stack Overflow](https://stackoverflow.com/questions/tagged/git)

## Next Steps

After pushing to GitHub:

1. ✅ Add a detailed README (already done!)
2. ✅ Create comprehensive documentation (done!)
3. ⬜ Set up GitHub Pages for documentation website
4. ⬜ Create first release/tag (v1.0.0)
5. ⬜ Enable GitHub Discussions for community
6. ⬜ Add contributing guidelines (done!)
7. ⬜ Create issue templates
8. ⬜ Set up GitHub Actions for testing
9. ⬜ Add code of conduct
10. ⬜ Create project roadmap

## Creating Your First Release

After everything is pushed:

```bash
# Tag the release
git tag -a v1.0.0 -m "Release version 1.0.0 - Initial public release"
git push origin v1.0.0
```

Then on GitHub:
1. Go to Releases → Draft a new release
2. Choose tag: v1.0.0
3. Title: "v1.0.0 - Initial Release"
4. Description: Copy from CHANGELOG.md
5. Attach compiled files if needed
6. Click "Publish release"

---

**Congratulations! Your project is now on GitHub! 🎉**

For questions, check the [GitHub documentation](https://docs.github.com/) or open an issue on your repository.
