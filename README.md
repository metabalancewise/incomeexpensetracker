# BalanceWise Books Income & Expense Tracker

> Professional automated bookkeeping for solopreneurs and small businesses, powered by Google Sheets and Apps Script.

[![License](https://img.shields.io/badge/license-Proprietary-red.svg)](LICENSE)
[![Version](https://img.shields.io/badge/version-1.0.0-blue.svg)](https://github.com/metabalancewise/incomeexpensetracker)

## 📋 Table of Contents

- [Overview](#overview)
- [Features](#features)
- [Requirements](#requirements)
- [Installation](#installation)
- [Quick Start](#quick-start)
- [Usage Guide](#usage-guide)
- [Architecture](#architecture)
- [Development](#development)
- [Troubleshooting](#troubleshooting)
- [FAQ](#faq)
- [Support](#support)
- [License](#license)

## 🎯 Overview

BalanceWise Books Income & Expense Tracker is a comprehensive financial tracking solution built entirely on Google Sheets and Apps Script. It provides solopreneurs and small business owners with a powerful yet simple way to track income, manage expenses, monitor budgets, and generate professional financial reports—all without leaving Google Sheets.

### Why BalanceWise Books?

- **Zero Setup Complexity** - Works entirely in Google Sheets, no external services required
- **Complete Data Privacy** - All data stays in your Google Drive, never leaves Google's infrastructure
- **Professional Features** - Budget tracking, tax summaries, profit & loss statements, and more
- **Automated Calculations** - Real-time dashboard updates and automatic monthly/yearly summaries
- **User-Friendly** - Clean, modern UI with intuitive dialogs and helpful documentation

## ✨ Features

### Core Functionality

- **📥 Multi-Modal Transaction Entry**
  - Quick Entry - Fast single transaction entry
  - Bulk Entry - Multiple transactions on the same date
  - CSV Import - Import transactions from external sources (banks, payment processors)

- **📊 Real-Time Dashboard**
  - Key metrics: Total Income, Total Expenses, Net Profit
  - Budget vs Actual comparison
  - Top 10 expense categories
  - Customizable date range filtering

- **📈 Professional Reports**
  - Profit & Loss Statement
  - Category Breakdown (by income source or expense category)
  - Detailed Transaction Report
  - Tax Summary with deductibility calculations

- **💰 Budget Management**
  - Set monthly budgets by category
  - Track budget vs actual spending
  - Income goal setting
  - Automatic sync with category changes

- **📅 Time-Based Summaries**
  - Monthly summary with transaction counts
  - Year-end summary
  - Archive old years for performance

- **🏷️ Category Management**
  - Customizable income sources and expense categories
  - Tax deductibility percentage per category
  - Auto-tracking of sources and vendors

- **ℹ️ Comprehensive Help**
  - Built-in user guide
  - Setup wizard
  - FAQ and troubleshooting

## 📋 Requirements

- **Google Account** - Free Google account with access to Google Sheets
- **Google Sheets** - Any modern web browser
- **Apps Script** - Included with Google Sheets (no setup needed)
- **No Installation** - Runs entirely in your browser
- **No External Services** - No third-party signups or API keys required

### Browser Compatibility

- ✅ Google Chrome (recommended)
- ✅ Mozilla Firefox
- ✅ Microsoft Edge
- ✅ Safari
- ✅ Mobile browsers (iOS Safari, Chrome Mobile)

## 🚀 Installation

### Method 1: Make a Copy (Easiest)

1. Open the template spreadsheet (link provided upon purchase)
2. Click **File** → **Make a copy**
3. Name your copy and choose a location in your Google Drive
4. Click **Make a copy**
5. The tracker will automatically initialize when you open it
6. Follow the on-screen setup wizard

### Method 2: Manual Setup (For Developers)

1. **Create a new Google Sheet**
   ```
   Go to sheets.google.com
   Click "Blank" to create a new spreadsheet
   ```

2. **Open Apps Script Editor**
   ```
   In your spreadsheet, go to: Extensions → Apps Script
   ```

3. **Add the code files**
   - Copy all `.js` files from this repository
   - Copy all `.html` files from this repository
   - Paste them into the Apps Script editor (create new files as needed)

4. **Configure Apps Script settings**
   - Update `appsscript.json` with your timezone
   - Save all files

5. **Run initialization**
   ```
   In Apps Script: Select "initializeTracker" function
   Click the "Run" button
   Authorize the script when prompted
   ```

6. **Refresh your spreadsheet**
   - Close and reopen your Google Sheet
   - You should see the "💰 Tracker" menu in the menu bar

### Method 3: Deploy with CLASP (Advanced)

If you're familiar with command-line tools:

```bash
# Install CLASP
npm install -g @google/clasp

# Login to Google
clasp login

# Clone this project
git clone https://github.com/metabalancewise/incomeexpensetracker.git
cd incomeexpensetracker

# Create a new Apps Script project
clasp create --type sheets --title "Income & Expense Tracker"

# Push code to Apps Script
clasp push

# Open in browser
clasp open
```

## 🏁 Quick Start

### First-Time Setup

1. **Open your copy** of the tracker
2. **Welcome screen** will appear - click "Begin Setup"
3. **Choose setup options**:
   - Use default categories, or
   - Customize your own categories
4. **Configure business info** (optional):
   - Business name
   - Fiscal year start month
5. Click **Complete Setup**

Your tracker is now ready to use!

### Recording Your First Transaction

1. Click **💰 Tracker** → **⚡ Quick Entry** in the menu
2. Fill in the transaction details:
   - **Type**: Income or Expense
   - **Date**: Transaction date
   - **Source/Vendor**: Who you received from or paid to
   - **Category**: Select from dropdown
   - **Amount**: Dollar amount (e.g., 1500.00)
   - **Notes**: Optional description
3. Click **Save**

✅ Transaction is recorded and dashboard updates automatically!

### Viewing Your Dashboard

1. Click on the **Dashboard** tab at the bottom
2. View your key metrics:
   - Total Income
   - Total Expenses
   - Net Profit
   - Budget vs Actual
   - Top expense categories
3. **Change date range**: Click the date selector at the top

### Generating Reports

1. Click **💰 Tracker** → **📊 Reports** in the menu
2. Choose a report type:
   - **Profit & Loss** - Complete income statement
   - **Category Breakdown** - Spending by category
   - **Transaction Details** - Complete transaction list
   - **Tax Summary** - Deductible expenses summary
3. Select date range
4. Click **Generate**

Report appears in a new sheet tab!

## 📖 Usage Guide

### Transaction Entry Methods

#### Quick Entry
**Best for**: Single transactions
**Access**: Menu → ⚡ Quick Entry

Fill in one transaction at a time. Perfect for daily bookkeeping.

#### Bulk Entry
**Best for**: Multiple transactions on the same date
**Access**: Menu → 📋 Bulk Entry

Enter multiple transactions that occurred on the same date (e.g., multiple sales or expenses from one day).

#### CSV Import
**Best for**: Importing from bank statements or payment processors
**Access**: Menu → 📁 Import Transactions

**Supported formats**:
- Bank statement CSV exports
- PayPal transaction exports
- Stripe payout exports
- Square transaction exports

**Required CSV columns**:
- Date (MM/DD/YYYY or YYYY-MM-DD)
- Amount (numeric, positive for income, negative for expenses)
- Description or Memo (used as source/vendor)

### Budget Management

#### Setting Up Budgets

1. Click **💰 Tracker** → **💳 Budget Settings**
2. **Monthly Budgets**: Enter budget for each expense category
3. **Income Goals**: Set monthly income targets
4. **Presets**: Use suggested budgets or create your own
5. Click **Save Budget**

Budget is now active and will show on your dashboard!

#### Monitoring Budget Performance

- **Dashboard**: Shows Budget vs Actual for current month
- **Green** = Under budget ✅
- **Yellow** = Near budget ⚠️
- **Red** = Over budget ❌

### Category Management

#### Adding Categories

1. Click **💰 Tracker** → **🏷️ Manage Categories**
2. **Income Sources Tab**:
   - Enter new income source name
   - Click **Add Income Source**
3. **Expense Categories Tab**:
   - Enter new expense category
   - Set tax deductibility % (0-100)
   - Click **Add Expense Category**

#### Editing Categories

- Click on a category in the list
- Modify name or deductibility %
- Click **Update**

#### Deleting Categories

⚠️ **Warning**: Deleting a category does NOT delete existing transactions using that category. Existing transactions will retain the old category name.

### Reports

#### Profit & Loss Statement

**Shows**: Complete income statement for date range
- Total Income (broken down by source)
- Total Expenses (broken down by category)
- Net Profit/Loss
- Percentage analysis

**Best for**: Monthly/quarterly/annual financial reviews

#### Category Breakdown

**Shows**: Detailed spending analysis by category
- Amount spent per category
- Percentage of total spending
- Transaction count
- Average transaction amount

**Best for**: Understanding spending patterns

#### Transaction Details

**Shows**: Complete list of all transactions in date range
- Every transaction with all details
- Sortable and filterable in Google Sheets
- Export-ready format

**Best for**: Detailed record-keeping, tax preparation

#### Tax Summary

**Shows**: Deductible expenses by category
- Total deductible amount per category
- Tax deductibility percentage applied
- Total tax deductions for the period
- Estimated tax savings (informational only)

⚠️ **Disclaimer**: Always consult a licensed CPA or tax professional for official tax advice.

### Summaries & Archives

#### Monthly Summary

**Auto-generated** at the end of each month
**Shows**: Transaction counts and totals for the month

**Access**: Monthly Summary tab

#### Year Summary

**Auto-generated** at the end of each year
**Shows**: Annual totals and month-by-month breakdown

**Access**: Year Summary tab

#### Archiving Old Years

As your data grows, archive old years to maintain performance:

1. Click **💰 Tracker** → **📦 Archive**
2. Select year to archive
3. Confirm archiving

Archives are saved as separate spreadsheets in your Drive.

## 🏗️ Architecture

### Technology Stack

- **Platform**: Google Apps Script (JavaScript ES6+)
- **Runtime**: V8 Engine
- **Storage**: Google Sheets (native)
- **UI**: HTML5 + CSS3 + JavaScript
- **APIs**: Google Sheets API (via Apps Script)

### File Structure

```
incomeexpensetracker/
│
├── Core Modules
│   ├── Constants.js              # Centralized configuration & constants
│   ├── Validation.js             # Input validation layer
│   ├── ErrorHandling.js          # Standardized error management
│   ├── Code.js                   # Main entry point, menu, utilities
│   ├── SheetSetup.js             # Sheet creation & formatting
│   └── Dashboard.js              # Dashboard utilities
│
├── Feature Modules
│   ├── quickEntry.js             # Single transaction entry
│   ├── bulkEntry.js              # Multiple transaction entry
│   ├── importTemplate.js         # CSV import functionality
│   ├── categoryManager.js        # Category CRUD operations
│   ├── budgetSettings.js         # Budget management
│   ├── budgetSheet.js            # Budget sheet operations
│   ├── ReportGenerator.js        # All report generation
│   ├── monthlySummary.js         # Monthly summary generation
│   ├── yearSummary.js            # Year summary generation
│   ├── archiveManager.js         # Archive functionality
│   ├── userGuideSheet.js         # Help documentation
│   └── BusinessInfoManagement.js # Business settings
│
├── UI Files (HTML)
│   ├── QuickEntry.html
│   ├── BulkEntry.html
│   ├── ImportTemplate.html
│   ├── CategoryManager.html
│   ├── BudgetSettings.html
│   ├── BusinessSettings.html
│   ├── DashboardDateSelector.html
│   ├── ProfitLossReport.html
│   ├── CategoryBreakdown.html
│   ├── DetailReport.html
│   ├── TaxSummary.html
│   ├── ArchiveYear.html
│   ├── SetupWizard.html
│   └── SetupMenu.html
│
└── Configuration
    ├── appsscript.json           # Apps Script configuration
    ├── .clasp.json               # CLASP deployment config
    └── README.md                 # This file
```

### Data Model

#### Sheets Structure

**Dashboard**: Real-time KPIs and metrics
**Income**: All income transactions
**Expenses**: All expense transactions
**Categories**: Income sources and expense categories with tax info
**Budget**: Monthly budget targets
**Monthly Summary**: Auto-generated monthly totals
**Year Summary**: Auto-generated annual summary
**Welcome**: Onboarding and setup
**Help & FAQ**: User documentation

#### Transaction Schema

| Column | Type | Description |
|--------|------|-------------|
| A - TransactionID | UUID | Unique transaction identifier |
| B - Date | Date | Transaction date (MM/DD/YYYY) |
| C - Month/Year | Text | Month name and year (e.g., "January 2024") |
| D - Source/Vendor | Text | Income source or vendor name |
| E - Category | Text | Transaction category |
| F - Amount | Currency | Transaction amount (always positive) |
| G - Notes | Text | Optional notes/description |

### Key Design Patterns

- **Modular Architecture**: Features separated into focused modules
- **Constants-Based Configuration**: All magic values in Constants.js
- **Centralized Validation**: Single validation layer for all inputs
- **Standardized Error Handling**: Consistent error patterns across codebase
- **Response Objects**: Uniform success/error response structure
- **Sheet Protection**: Critical sheets protected from accidental edits

### Performance Considerations

- **Batch Operations**: Uses SpreadsheetApp.flush() for performance
- **Formula-Based Calculations**: Dashboard uses formulas for real-time updates
- **Data Filtering**: Date-based filtering for large datasets
- **Archive Strategy**: Archive old years to maintain performance

**Scalability Limits**:
- Recommended: Up to 50,000 transactions
- Maximum: ~556,000 transactions (Google Sheets cell limit)

## 🛠️ Development

### Prerequisites

```bash
# Install Node.js and npm
# Install CLASP globally
npm install -g @google/clasp

# Login to Google
clasp login
```

### Local Development Workflow

```bash
# Clone repository
git clone https://github.com/metabalancewise/incomeexpensetracker.git
cd incomeexpensetracker

# Make changes to .js or .html files

# Push changes to Apps Script
clasp push

# Open in browser to test
clasp open
```

### Code Style Guidelines

- **JavaScript**: ES6+ syntax, camelCase for variables/functions
- **Comments**: JSDoc-style comments for all functions
- **Constants**: Use UPPER_SNAKE_CASE for constants
- **Indentation**: 2 spaces
- **Error Handling**: Use ErrorHandling.js patterns
- **Validation**: Use Validation.js for all inputs

### Testing

Currently manual testing required. Planned improvements:
- Unit tests with Apps Script testing framework
- Integration tests
- Automated test suite

### Contributing

Contributions are welcome! Please:

1. Fork the repository
2. Create a feature branch (`git checkout -b feature/amazing-feature`)
3. Commit your changes (`git commit -m 'Add amazing feature'`)
4. Push to the branch (`git push origin feature/amazing-feature`)
5. Open a Pull Request

## 🔧 Troubleshooting

### Common Issues

#### "Script not authorized" error

**Solution**:
1. Go to Extensions → Apps Script
2. Run any function
3. Click "Review Permissions"
4. Choose your Google account
5. Click "Advanced" → "Go to [Project Name] (unsafe)"
6. Click "Allow"

#### Menu doesn't appear

**Solution**:
1. Close and reopen the spreadsheet
2. Wait 10 seconds for menu to load
3. If still missing: Extensions → Apps Script → Run `onOpen`

#### Dashboard not updating

**Solution**:
1. Click 💰 Tracker → 🔄 Refresh Dashboard
2. Check date range is correct
3. Verify transactions exist in Income/Expenses sheets

#### Reports not generating

**Solution**:
1. Check selected date range includes transactions
2. Verify Income or Expenses sheet has data
3. Check browser console for errors (F12)

#### CSV import fails

**Solution**:
1. Ensure CSV has Date and Amount columns
2. Date format: MM/DD/YYYY or YYYY-MM-DD
3. Amount should be positive for income, can be negative for expenses
4. Remove special characters from file

### Performance Issues

If spreadsheet becomes slow:

1. **Archive old years**: 💰 Tracker → 📦 Archive
2. **Delete unused sheets**: Right-click sheet tab → Delete
3. **Clear formatting**: Select cells → Format → Clear formatting
4. **Reduce formula complexity**: Dashboard has some complex formulas

### Getting Help

1. Check the **📖 Help & FAQ** sheet in your tracker
2. Review this README thoroughly
3. Check Google Apps Script documentation
4. Contact support (see Support section)

## ❓ FAQ

**Q: Is my financial data secure?**
A: Yes! All data stays in your Google Drive and never leaves Google's infrastructure. No data is sent to external servers.

**Q: Can multiple people use the same tracker?**
A: Currently designed for single-user use. Multi-user support is on the roadmap.

**Q: Can I export my data?**
A: Yes! Use File → Download in Google Sheets to export to Excel, CSV, or PDF.

**Q: Does this work on mobile?**
A: Yes! Google Sheets mobile app works, though desktop browser provides the best experience.

**Q: Can I customize categories?**
A: Absolutely! Use 💰 Tracker → 🏷️ Manage Categories to add/edit/delete categories.

**Q: What about tax compliance?**
A: The tracker helps track deductible expenses but is not a substitute for professional tax advice. Always consult a CPA or tax professional.

**Q: Can I undo transactions?**
A: Yes! Go to the Income or Expenses sheet, find the transaction row, and delete it. Dashboard will update automatically.

**Q: How do I backup my data?**
A: Google Sheets auto-saves. For additional backups: File → Make a copy, or download to your computer.

**Q: Is there a transaction limit?**
A: Soft limit: 50,000 transactions recommended. Hard limit: ~556,000 (Google Sheets limit).

**Q: Can I use this for multiple businesses?**
A: Yes! Make a copy for each business. Each copy is independent.

## 💬 Support

### Documentation

- **Built-in Help**: 📖 Help & FAQ sheet in your tracker
- **This README**: Comprehensive usage guide
- **Setup Wizard**: First-time setup assistance

### Contact Support

- **Email**: support@balancewisebooks.com
- **Response Time**: Within 24-48 hours
- **Include**: Screenshot of issue, error messages, steps to reproduce

### Community

- **Forum**: [Coming Soon]
- **Facebook Group**: [Coming Soon]
- **YouTube Tutorials**: [Coming Soon]

## 📄 License

Copyright © 2024 BalanceWise Books. All rights reserved.

This software is proprietary and confidential. Unauthorized copying, distribution, modification, or use of this software is strictly prohibited.

**Usage Rights**: Purchase grants a single-user license for one business entity.
**Restrictions**: No redistribution, reverse engineering, or commercial resale permitted.
**Support**: Includes 90 days of email support from date of purchase.

For licensing inquiries: licensing@balancewisebooks.com

---

## 🙏 Acknowledgments

Built with:
- Google Apps Script
- Google Sheets API
- CLASP (Command Line Apps Script Projects)

## 📊 Version History

**v1.0.0** (Current)
- Initial release
- Core transaction tracking
- Budget management
- Report generation
- Dashboard with KPIs
- CSV import
- Category management
- Monthly/yearly summaries
- Archive functionality

---

**Made with ❤️ by BalanceWise Books**
*Simplifying bookkeeping for solopreneurs*
