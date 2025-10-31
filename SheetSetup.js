/**
 * ═══════════════════════════════════════════════════════════════════
 * SHEET SETUP - Creates and formats all sheets
 * ═══════════════════════════════════════════════════════════════════
 */

function setupAllSheets() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  
  logInfo('setupAllSheets', 'Starting sheet setup');
  
  // Create all sheets first - BEFORE touching anything else
  createDashboardSheet(ss);
  SpreadsheetApp.flush();
  
  createIncomeSheet(ss);
  SpreadsheetApp.flush();
  
  createExpensesSheet(ss);
  SpreadsheetApp.flush();
  
  createCategoriesSheet(ss);
  SpreadsheetApp.flush();
  
  createBudgetSheet(ss);
  SpreadsheetApp.flush();

  createMonthlySummarySheet(ss);
  SpreadsheetApp.flush();
  
  createYearSummarySheet(ss);
  SpreadsheetApp.flush();
  
  createUserGuideSheet(ss);  // ✅ NEW: Help & FAQ (permanent reference)
  SpreadsheetApp.flush();
  
  createWelcomeSheet();  // ✅ KEEP: Your onboarding sheet (gets deleted after setup)
  SpreadsheetApp.flush();

  // Refresh summaries with any existing data
  refreshMonthlySummary();
  refreshYearSummary();
  
  logInfo('setupAllSheets', 'All sheets created successfully');

  // NOW set Dashboard as active BEFORE any deletions
  const dashboard = ss.getSheetByName('Dashboard');
  if (dashboard) {
    ss.setActiveSheet(dashboard);
    SpreadsheetApp.flush();
    logDebug('setupAllSheets', 'Dashboard set as active');
  }
  
  // Get fresh list of all sheets
  const allSheets = ss.getSheets();
  logDebug('setupAllSheets', 'Total sheets: ' + allSheets.length);
  
  // Define the sheets we want to keep
  const sheetsToKeep = [
    'Dashboard', 
    'Budget',
    '→ TRANSACTIONS',
    'Categories',
    'Income', 
    'Expenses', 
    '→ SUMMARIES',
    'Monthly Summary', 
    'Year Summary',
    '→ REPORTS',
    '→ ARCHIVES',
    '📖 Help & FAQ',  // ✅ Keep the help/reference sheet
    'License', 
    '🚀 START HERE'  // ✅ Keep the welcome/onboarding sheet
  ];
  
  // Delete unwanted sheets ONE AT A TIME with checks
  allSheets.forEach(function(sheet) {
    const sheetName = sheet.getName();
    
    // Keep archive sheets (they match pattern "YYYY Archive")
    const isArchive = /^\d{4} Archive$/.test(sheetName);
    
    // Keep report sheets (they start with "P&L", "Category", "Detail", or "Tax Summary")
    const isReport = /^(P&L |Category |Detail |Tax Summary )/.test(sheetName);
    
    if (!sheetsToKeep.includes(sheetName) && !isArchive && !isReport) {
      try {
        // Double-check it still exists and isn't active
        const currentSheet = ss.getSheetByName(sheetName);
        if (currentSheet && currentSheet.getName() !== ss.getActiveSheet().getName()) {
          ss.deleteSheet(currentSheet);
          SpreadsheetApp.flush();
          logDebug('setupAllSheets', 'Deleted sheet: ' + sheetName);
        }
      } catch (e) {
        logWarning('setupAllSheets', 'Could not delete sheet ' + sheetName + ': ' + e.message);
      }
    }
  });
  
  // ✅ CREATE SEPARATOR TABS
  createSeparatorTab(ss, '→ TRANSACTIONS', '#f7941d'); // Orange
  createSeparatorTab(ss, '→ SUMMARIES', '#4db8a8'); // Teal
  createSeparatorTab(ss, '→ REPORTS', '#8b5cf6'); // Purple
  createSeparatorTab(ss, '→ ARCHIVES', '#6b7280'); // Gray
  
  // ✅ NOW REORDER AND COLOR CODE TABS
  let position = 1;
  
  // SECTION 1: OVERVIEW (Purple)
  if (dashboard) {
    ss.setActiveSheet(dashboard);
    ss.moveActiveSheet(position);
    dashboard.setTabColor('#8b5cf6');
    position++;
  }
  
  const budget = ss.getSheetByName('Budget');
  if (budget) {
    ss.setActiveSheet(budget);
    ss.moveActiveSheet(position);
    budget.setTabColor('#8b5cf6');
    position++;
  }
  
  // SEPARATOR
  const transactionSep = ss.getSheetByName('→ TRANSACTIONS');
  if (transactionSep) {
    ss.setActiveSheet(transactionSep);
    ss.moveActiveSheet(position);
    position++;
  }
  
  // SECTION 2: TRANSACTIONS (Orange)
  const categories = ss.getSheetByName('Categories');
  if (categories) {
    ss.setActiveSheet(categories);
    ss.moveActiveSheet(position);
    categories.setTabColor('#f7941d');
    position++;
  }
  
  const income = ss.getSheetByName('Income');
  if (income) {
    ss.setActiveSheet(income);
    ss.moveActiveSheet(position);
    income.setTabColor('#f7941d');
    position++;
  }
  
  const expenses = ss.getSheetByName('Expenses');
  if (expenses) {
    ss.setActiveSheet(expenses);
    ss.moveActiveSheet(position);
    expenses.setTabColor('#f7941d');
    position++;
  }
  
  // SEPARATOR
  const summarySep = ss.getSheetByName('→ SUMMARIES');
  if (summarySep) {
    ss.setActiveSheet(summarySep);
    ss.moveActiveSheet(position);
    position++;
  }
  
  // SECTION 3: SUMMARIES (Teal)
  const monthlySummary = ss.getSheetByName('Monthly Summary');
  if (monthlySummary) {
    ss.setActiveSheet(monthlySummary);
    ss.moveActiveSheet(position);
    monthlySummary.setTabColor('#4db8a8');
    position++;
  }
  
  const yearSummary = ss.getSheetByName('Year Summary');
  if (yearSummary) {
    ss.setActiveSheet(yearSummary);
    ss.moveActiveSheet(position);
    yearSummary.setTabColor('#4db8a8');
    position++;
  }
  
  // ✅ SECTION 4: REPORTS (Purple)
  const reportSep = ss.getSheetByName('→ REPORTS');
  if (reportSep) {
    ss.setActiveSheet(reportSep);
    ss.moveActiveSheet(position);
    position++;
  }
  
  // Get all report sheets and organize them
  const reports = ss.getSheets().filter(s => /^(P&L |Category |Detail |Tax Summary )/.test(s.getName()));
  
  // Sort reports by type, then by date (newest first)
  reports.sort((a, b) => {
    const nameA = a.getName();
    const nameB = b.getName();
    
    // Priority order: Tax Summary, P&L, Category, Detail
    const typeOrder = { 'Tax Summary': 1, 'P&L': 2, 'Category': 3, 'Detail': 4 };
    
    const typeA = Object.keys(typeOrder).find(t => nameA.startsWith(t)) || 'Other';
    const typeB = Object.keys(typeOrder).find(t => nameB.startsWith(t)) || 'Other';
    
    if (typeOrder[typeA] !== typeOrder[typeB]) {
      return typeOrder[typeA] - typeOrder[typeB];
    }
    
    // Same type - sort by name (which includes date) descending
    return nameB.localeCompare(nameA);
  });
  
  reports.forEach(report => {
    ss.setActiveSheet(report);
    ss.moveActiveSheet(position);
    report.setTabColor('#a78bfa'); // Light purple for reports
    position++;
  });
  
  // SEPARATOR (only if archives exist)
  const archives = ss.getSheets().filter(s => /^\d{4} Archive$/.test(s.getName()));
  if (archives.length > 0) {
    const archiveSep = ss.getSheetByName('→ ARCHIVES');
    if (archiveSep) {
      ss.setActiveSheet(archiveSep);
      ss.moveActiveSheet(position);
      position++;
    }
    
    // SECTION 5: ARCHIVES (Gray) - sorted by year descending
    archives.sort((a, b) => {
      const yearA = parseInt(a.getName().match(/^(\d{4})/)[1]);
      const yearB = parseInt(b.getName().match(/^(\d{4})/)[1]);
      return yearB - yearA;
    });
    
    archives.forEach(archive => {
      ss.setActiveSheet(archive);
      ss.moveActiveSheet(position);
      archive.setTabColor('#6b7280');
      position++;
    });
  }
  
  // ✅ HELP & FAQ SHEET - Position near the end (green tab)
  const helpSheet = ss.getSheetByName('📖 Help & FAQ');
  if (helpSheet) {
    ss.setActiveSheet(helpSheet);
    ss.moveActiveSheet(ss.getSheets().length);
    helpSheet.setTabColor('#10b981'); // Green
  }
  
  // ✅ WELCOME SHEET (START HERE) - Position at the VERY end (teal tab)
  const welcomeSheet = ss.getSheetByName('🚀 START HERE');
  if (welcomeSheet) {
    ss.setActiveSheet(welcomeSheet);
    ss.moveActiveSheet(ss.getSheets().length);
    welcomeSheet.setTabColor('#4db8a8'); // Teal
  }
  
  // Make Dashboard active at the end
  if (dashboard) {
    ss.setActiveSheet(dashboard);
    SpreadsheetApp.flush();
  }
  
  logInfo('setupAllSheets', 'Setup complete with welcome and help sheets');
  
  SpreadsheetApp.getUi().alert('✅ Setup complete! All sheets have been created and organized.');
}


/**
 * Creates a separator tab for visual organization
 */
function createSeparatorTab(ss, name, color) {
  let sheet = ss.getSheetByName(name);
  
  if (!sheet) {
    sheet = ss.insertSheet(name);
  } else {
    sheet.clear();
  }
  
  // Make it visually clear this is just a separator
  sheet.getRange('A1:Z100')
    .setBackground(color)
    .setFontColor('#ffffff');
  
  sheet.getRange('E10:Q15').merge()
    .setValue(name)
    .setFontSize(48)
    .setFontWeight('bold')
    .setHorizontalAlignment('center')
    .setVerticalAlignment('middle');
  
  sheet.getRange('E17:Q17').merge()
    .setValue('← Use tabs below to navigate')
    .setFontSize(18)
    .setFontStyle('italic')
    .setHorizontalAlignment('center');
  
  // Protect separator (read-only)
  const protection = sheet.protect().setDescription('Separator Tab - Read Only');
  protection.setWarningOnly(true);
  
  sheet.setTabColor(color);
  
  logDebug('createSeparatorTab', 'Created separator: ' + name);
}

/**
 * Creates the Categories sheet with deductibility percentages
 */
function createCategoriesSheet(ss) {
  let sheet = ss.getSheetByName('Categories');
  if (!sheet) {
    sheet = ss.insertSheet('Categories');
  } else {
    sheet.clear();
  }
  
  // Set column widths
  sheet.setColumnWidth(1, 200); // Headers
  sheet.setColumnWidth(2, 200); // Income Sources
  sheet.setColumnWidth(3, 220); // Expense Categories
  sheet.setColumnWidth(4, 100); // Deductibility %
  sheet.setColumnWidth(5, 200); // Income Source Names
  sheet.setColumnWidth(6, 200); // Vendor Names
  
  // Brand colors
  const brandTeal = '#4db8a8';
  const headerGray = '#f3f4f6';
  
  // Main Header
  sheet.getRange('A1:F1').merge()
    .setValue('🏷️ INCOME & EXPENSE CATEGORIES')
    .setBackground(brandTeal)
    .setFontColor('#ffffff')
    .setFontSize(16)
    .setFontWeight('bold')
    .setHorizontalAlignment('center')
    .setVerticalAlignment('middle');
  sheet.setRowHeight(1, 40);
  
  // Column Headers
  sheet.getRange('A2').setValue('REFERENCE').setFontWeight('bold').setBackground(headerGray);
  sheet.getRange('B2').setValue('Income Sources').setFontWeight('bold').setBackground('#e0f2f1').setHorizontalAlignment('center');
  sheet.getRange('C2').setValue('Expense Categories').setFontWeight('bold').setBackground('#ffebee').setHorizontalAlignment('center');
  sheet.getRange('D2').setValue('Tax Deduct %').setFontWeight('bold').setBackground('#fff7ed').setHorizontalAlignment('center');
  sheet.getRange('E2').setValue('Income Source Names').setFontWeight('bold').setBackground(headerGray).setHorizontalAlignment('center');
  sheet.getRange('F2').setValue('Vendor Names').setFontWeight('bold').setBackground(headerGray).setHorizontalAlignment('center');
  sheet.setRowHeight(2, 30);
  
  // Income Sources (Column B) - ENHANCED
  const incomeSources = [
    ['Client Services'],
    ['Product Sales'],
    ['Consulting Fees'],
    ['Subscription Revenue'],
    ['Affiliate Income'],
    ['Other Income']
  ];
  sheet.getRange('B3:B8').setValues(incomeSources)
    .setBackground('#f0fdf4')
    .setFontWeight('bold');
  
  // Expense Categories (Column C) with Deductibility % (Column D) - ENHANCED & REALISTIC
  const expenseData = [
    ['Software & Subscriptions', 100],
    ['Marketing & Advertising', 100],
    ['Professional Services', 100],
    ['Office Supplies', 100],
    ['Business Meals', 50],
    ['Travel Expenses', 100],
    ['Equipment & Technology', 100],
    ['Education & Training', 100],
    ['Rent & Utilities', 100],
    ['Insurance', 100],
    ['Contract Labor', 100],
    ['Shipping & Delivery', 100],
    ['Bank Fees & Interest', 100],
    ['Miscellaneous', 100]
  ];
  
  const expenseCategories = expenseData.map(item => [item[0]]);
  const deductibilityPercentages = expenseData.map(item => [item[1]]);
  
  sheet.getRange('C3:C16').setValues(expenseCategories)
    .setBackground('#fef2f2')
    .setFontWeight('bold');
  
  sheet.getRange('D3:D16').setValues(deductibilityPercentages)
    .setNumberFormat('0"%"')
    .setBackground('#fff7ed')
    .setHorizontalAlignment('center')
    .setFontWeight('bold');
  
  // Instructions for Income/Vendor names (Column E & F)
  sheet.getRange('E3').setValue('(Auto-populated as you add transactions)')
    .setFontStyle('italic')
    .setFontColor('#9ca3af')
    .setFontSize(9);
  
  sheet.getRange('F3').setValue('(Auto-populated as you add transactions)')
    .setFontStyle('italic')
    .setFontColor('#9ca3af')
    .setFontSize(9);
  
  // Instructions
  sheet.getRange('A4:A8').merge()
    .setValue('📝 INSTRUCTIONS:\n\n• Add/edit categories above\n• Deduct % = Tax deductibility\n• 50% for meals\n• 100% for most business expenses')
    .setFontSize(9)
    .setFontStyle('italic')
    .setWrap(true)
    .setVerticalAlignment('top')
    .setBackground('#f9fafb')
    .setBorder(true, true, true, true, false, false, '#e5e7eb', SpreadsheetApp.BorderStyle.SOLID);
  
  sheet.getRange('A9:A13').merge()
    .setValue('⚠️ TAX NOTE:\n\nDeductibility rules vary by location and situation. Consult a tax professional.')
    .setFontSize(9)
    .setFontStyle('italic')
    .setWrap(true)
    .setVerticalAlignment('top')
    .setBackground('#fef3c7')
    .setBorder(true, true, true, true, false, false, '#f59e0b', SpreadsheetApp.BorderStyle.SOLID);
  
  // Protection - Allow editing categories and deductibility
  const protection = sheet.protect().setDescription('Categories Sheet Protection');
  protection.setWarningOnly(true);
  
  const unprotectedRanges = [
    sheet.getRange('B3:B20'),  // Income sources
    sheet.getRange('C3:C20'),  // Expense categories
    sheet.getRange('D3:D20'),  // Deductibility percentages
    sheet.getRange('E3:E100'), // Income source names
    sheet.getRange('F3:F100')  // Vendor names
  ];
  protection.setUnprotectedRanges(unprotectedRanges);
  
  logDebug('createCategoriesSheet', 'Categories sheet created with deductibility percentages');
}

/**
 * Creates Income data sheet
 */
function createIncomeSheet(ss) {
  let sheet = ss.getSheetByName('Income');
  if (!sheet) {
    sheet = ss.insertSheet('Income');
  } else {
    sheet.clear();
  }
  
  // Set column widths
  sheet.setColumnWidth(1, 150); // TransactionID
  sheet.setColumnWidth(2, 120); // Date
  sheet.setColumnWidth(3, 140); // Month/Year
  sheet.setColumnWidth(4, 300); // Description
  sheet.setColumnWidth(5, 180); // Source
  sheet.setColumnWidth(6, 130); // Amount
  sheet.setColumnWidth(7, 200); // Notes
  sheet.setColumnWidth(8, 180); // Created By
  sheet.setColumnWidth(9, 150); // Timestamp
  
  // Headers
  const headers = [
    'TransactionID', 'Date', 'Month/Year', 'Source', 
    'Category', 'Amount', 'Notes', 'Created By', 'Timestamp'
  ];
  const headerRange = sheet.getRange('A1:I1');
  headerRange.setValues([headers])
    .setBackground('#10b981')
    .setFontColor('#ffffff')
    .setFontWeight('bold')
    .setFontSize(11)
    .setHorizontalAlignment('center');
  
  sheet.setFrozenRows(1);
  
  // Format columns
  sheet.getRange('B2:B1000').setNumberFormat('mm/dd/yyyy');
  sheet.getRange('F2:F1000').setNumberFormat('$#,##0.00');
  sheet.getRange('I2:I1000').setNumberFormat('mm/dd/yyyy hh:mm:ss');
  
  // Alternating row colors
  const altRowRule = SpreadsheetApp.newConditionalFormatRule()
    .whenFormulaSatisfied('=MOD(ROW(),2)=0')
    .setBackground('#f0fdf4')
    .setRanges([sheet.getRange('A2:I1000')])
    .build();
  sheet.setConditionalFormatRules([altRowRule]);
  
  // Protect the sheet (users enter via sidebar)
  const protection = sheet.protect().setDescription('Income Data - Use Quick Entry or Bulk Entry');
  protection.setWarningOnly(true);
  
  logDebug('createIncomeSheet', 'Income sheet created');
}

/**
 * Creates Expenses data sheet
 */
function createExpensesSheet(ss) {
  let sheet = ss.getSheetByName('Expenses');
  if (!sheet) {
    sheet = ss.insertSheet('Expenses');
  } else {
    sheet.clear();
  }
  
  // Set column widths
  sheet.setColumnWidth(1, 150); // TransactionID
  sheet.setColumnWidth(2, 120); // Date
  sheet.setColumnWidth(3, 140); // Month/Year
  sheet.setColumnWidth(4, 300); // Description
  sheet.setColumnWidth(5, 180); // Category
  sheet.setColumnWidth(6, 130); // Amount
  sheet.setColumnWidth(7, 200); // Notes
  sheet.setColumnWidth(8, 180); // Created By
  sheet.setColumnWidth(9, 150); // Timestamp
  
  // Headers
  const headers = [
    'TransactionID', 'Date', 'Month/Year', 'Vendor Name',
    'Category', 'Amount', 'Notes', 'Created By', 'Timestamp'
  ];
  const headerRange = sheet.getRange('A1:I1');
  headerRange.setValues([headers])
    .setBackground('#ef4444')
    .setFontColor('#ffffff')
    .setFontWeight('bold')
    .setFontSize(11)
    .setHorizontalAlignment('center');
  
  sheet.setFrozenRows(1);
  
  // Format columns
  sheet.getRange('B2:B1000').setNumberFormat('mm/dd/yyyy');
  sheet.getRange('F2:F1000').setNumberFormat('$#,##0.00');
  sheet.getRange('I2:I1000').setNumberFormat('mm/dd/yyyy hh:mm:ss');
  
  // Alternating row colors
  const altRowRule = SpreadsheetApp.newConditionalFormatRule()
    .whenFormulaSatisfied('=MOD(ROW(),2)=0')
    .setBackground('#fef2f2')
    .setRanges([sheet.getRange('A2:I1000')])
    .build();
  sheet.setConditionalFormatRules([altRowRule]);
  
  // Protect the sheet
  const protection = sheet.protect().setDescription('Expenses Data - Use Quick Entry or Bulk Entry');
  protection.setWarningOnly(true);
  
  logDebug('createExpensesSheet', 'Expenses sheet created');
}

/**
 * Creates Monthly Summary sheet
 */
function createMonthlySummarySheet(ss) {
  let sheet = ss.getSheetByName('Monthly Summary');
  if (!sheet) {
    sheet = ss.insertSheet('Monthly Summary');
  } else {
    sheet.clear();
  }
  
  // Set column widths
  sheet.setColumnWidth(1, 150);
  sheet.setColumnWidth(2, 130);
  sheet.setColumnWidth(3, 130);
  sheet.setColumnWidth(4, 130);
  
  // Headers
  const headers = ['Month', 'Income', 'Expenses', 'Net Profit'];
  const headerRange = sheet.getRange('A1:D1');
  headerRange.setValues([headers])
    .setBackground('#e5e7eb')
    .setFontWeight('bold')
    .setHorizontalAlignment('center');
  
  // Months
  const months = [
    'January 2025', 'February 2025', 'March 2025', 'April 2025',
    'May 2025', 'June 2025', 'July 2025', 'August 2025',
    'September 2025', 'October 2025', 'November 2025', 'December 2025'
  ];
  sheet.getRange('A2:A13').setValues(months.map(m => [m]));
  
  // Income formulas
  for (let i = 2; i <= 13; i++) {
    sheet.getRange('B' + i).setFormula(`=SUMIF(Income!$C:$C,A${i},Income!$F:$F)`);
  }
  sheet.getRange('B2:B13').setNumberFormat('$#,##0.00');
  
  // Expenses formulas
  for (let i = 2; i <= 13; i++) {
    sheet.getRange('C' + i).setFormula(`=SUMIF(Expenses!$C:$C,A${i},Expenses!$F:$F)`);
  }
  sheet.getRange('C2:C13').setNumberFormat('$#,##0.00');
  
  // Net Profit formulas
  for (let i = 2; i <= 13; i++) {
    sheet.getRange('D' + i).setFormula(`=B${i}-C${i}`);
  }
  sheet.getRange('D2:D13').setNumberFormat('$#,##0.00');
  
  logDebug('createMonthlySummarySheet', 'Monthly Summary sheet created');
}

function createDashboardSheet(ss) {
  const sheetName = 'Dashboard';
  let sheet = ss.getSheetByName(sheetName);
  
  // Delete and recreate to ensure clean state
  if (sheet) {
    ss.deleteSheet(sheet);
  }
  
  sheet = ss.insertSheet(sheetName);
  
  // Brand colors
  const brandTeal = '#4db8a8';
  const brandOrange = '#f7941d';
  const lightGray = '#f9fafb';
  const darkGray = '#374151';
  
  let currentRow = 1;
  
  // ============================================
  // HEADER SECTION
  // ============================================
  
  // Business Name (from settings or default)
  const businessName = getBusinessName();
  
  sheet.getRange('A1:L1').merge()
    .setValue(businessName)
    .setBackground('#ffffff')
    .setFontColor(darkGray)
    .setFontSize(16)
    .setFontWeight('bold')
    .setHorizontalAlignment('center')
    .setVerticalAlignment('middle');
  sheet.setRowHeight(1, 40);
  
  // Dashboard Title
  sheet.getRange('A2:L2').merge()
    .setValue('📊 FINANCIAL DASHBOARD')
    .setBackground(brandTeal)
    .setFontColor('#ffffff')
    .setFontSize(20)
    .setFontWeight('bold')
    .setHorizontalAlignment('center')
    .setVerticalAlignment('middle');
  sheet.setRowHeight(2, 50);
  
  // Date Range Row
  sheet.getRange('A3').setValue('Period:')
    .setFontWeight('bold')
    .setFontSize(11)
    .setHorizontalAlignment('right')
    .setVerticalAlignment('middle');
  
  // Start Date - Default to first day of current month
  const today = new Date();
  const defaultStartDate = new Date(today.getFullYear(), today.getMonth(), 1);
  sheet.getRange('B3')
    .setValue(defaultStartDate)
    .setNumberFormat('mm/dd/yyyy')
    .setHorizontalAlignment('center')
    .setBackground('#ecfdf5');
  
  sheet.getRange('C3').setValue('to')
    .setHorizontalAlignment('center')
    .setFontStyle('italic');
  
  // End Date - Default to last day of current month
  const defaultEndDate = new Date(today.getFullYear(), today.getMonth() + 1, 0);
  sheet.getRange('D3')
    .setValue(defaultEndDate)
    .setNumberFormat('mm/dd/yyyy')
    .setHorizontalAlignment('center')
    .setBackground('#ecfdf5');
  
  sheet.getRange('E3:L3').merge()
    .setValue('👈 Click "Change Dashboard Dates" in menu to update')
    .setFontSize(10)
    .setFontStyle('italic')
    .setFontColor('#6b7280')
    .setHorizontalAlignment('left');
  
  sheet.setRowHeight(3, 30);
  
  currentRow = 5;
  
  // ============================================
  // KEY METRICS SECTION
  // ============================================
  
  sheet.getRange('A' + currentRow + ':L' + currentRow).merge()
    .setValue('💰 KEY METRICS')
    .setBackground(darkGray)
    .setFontColor('#ffffff')
    .setFontWeight('bold')
    .setFontSize(14)
    .setHorizontalAlignment('center');
  sheet.setRowHeight(currentRow, 35);
  currentRow++;
  
  // Metric headers
  sheet.getRange('A' + currentRow + ':D' + currentRow).merge()
    .setValue('Total Income')
    .setBackground(brandOrange)
    .setFontColor('#ffffff')
    .setFontWeight('bold')
    .setHorizontalAlignment('center');
  
  sheet.getRange('E' + currentRow + ':H' + currentRow).merge()
    .setValue('Total Expenses')
    .setBackground('#ef4444')
    .setFontColor('#ffffff')
    .setFontWeight('bold')
    .setHorizontalAlignment('center');
  
  sheet.getRange('I' + currentRow + ':L' + currentRow).merge()
    .setValue('Net Profit')
    .setBackground(brandTeal)
    .setFontColor('#ffffff')
    .setFontWeight('bold')
    .setHorizontalAlignment('center');
  
  sheet.setRowHeight(currentRow, 30);
  currentRow++;
  
  // Metric values with formulas
  sheet.getRange('A' + currentRow + ':D' + currentRow).merge()
    .setFormula('=IFERROR(SUMIFS(Income!F:F,Income!B:B,">="&B3,Income!B:B,"<="&D3),0)')
    .setNumberFormat('$#,##0.00')
    .setFontSize(18)
    .setFontWeight('bold')
    .setHorizontalAlignment('center')
    .setBackground('#fff7ed');
  
  sheet.getRange('E' + currentRow + ':H' + currentRow).merge()
    .setFormula('=IFERROR(SUMIFS(Expenses!F:F,Expenses!B:B,">="&B3,Expenses!B:B,"<="&D3),0)')
    .setNumberFormat('$#,##0.00')
    .setFontSize(18)
    .setFontWeight('bold')
    .setHorizontalAlignment('center')
    .setBackground('#fef2f2');
  
  sheet.getRange('I' + currentRow + ':L' + currentRow).merge()
    .setFormula('=(IFERROR(SUMIFS(Income!F:F,Income!B:B,">="&B3,Income!B:B,"<="&D3),0))-(IFERROR(SUMIFS(Expenses!F:F,Expenses!B:B,">="&B3,Expenses!B:B,"<="&D3),0))')
    .setNumberFormat('$#,##0.00')
    .setFontSize(18)
    .setFontWeight('bold')
    .setHorizontalAlignment('center')
    .setBackground('#ecfdf5');
  
  sheet.setRowHeight(currentRow, 45);
  currentRow += 2;
  
  // ============================================
  // BUDGET HEALTH SECTION
  // ============================================
  
  sheet.getRange('A' + currentRow + ':L' + currentRow).merge()
    .setValue('📊 BUDGET vs ACTUAL')
    .setBackground(darkGray)
    .setFontColor('#ffffff')
    .setFontWeight('bold')
    .setFontSize(14)
    .setHorizontalAlignment('center');
  sheet.setRowHeight(currentRow, 35);
  currentRow++;
  
  // Monthly Budget (reference)
  sheet.getRange('A' + currentRow + ':F' + currentRow).merge()
    .setValue('Monthly Budget')
    .setFontWeight('bold')
    .setBackground(lightGray)
    .setHorizontalAlignment('center');
  
  sheet.getRange('G' + currentRow + ':L' + currentRow).merge()
    .setFormula('=IFERROR(BudgetTotalRow,0)')
    .setNumberFormat('$#,##0.00')
    .setFontSize(12)
    .setHorizontalAlignment('center')
    .setBackground(lightGray);
  
  sheet.setRowHeight(currentRow, 30);
  currentRow++;
  
  // Budget for Selected Period (prorated)
  sheet.getRange('A' + currentRow + ':F' + currentRow).merge()
    .setValue('Budget for Selected Period')
    .setFontWeight('bold')
    .setBackground('#fff7ed')
    .setHorizontalAlignment('center');
  
  sheet.getRange('G' + currentRow + ':L' + currentRow).merge()
    .setFormula('=IFERROR(BudgetTotalRow*(DAYS(D3,B3)/30.44),0)')
    .setNumberFormat('$#,##0.00')
    .setFontSize(14)
    .setFontWeight('bold')
    .setHorizontalAlignment('center')
    .setBackground('#fff7ed');
  
  sheet.setRowHeight(currentRow, 30);
  currentRow++;
  
  // Actual Spending
  sheet.getRange('A' + currentRow + ':F' + currentRow).merge()
    .setValue('Actual Spending')
    .setFontWeight('bold')
    .setBackground('#fef2f2')
    .setHorizontalAlignment('center');
  
  sheet.getRange('G' + currentRow + ':L' + currentRow).merge()
    .setFormula('=IFERROR(SUMIFS(Expenses!F:F,Expenses!B:B,">="&B3,Expenses!B:B,"<="&D3),0)')
    .setNumberFormat('$#,##0.00')
    .setFontSize(14)
    .setFontWeight('bold')
    .setHorizontalAlignment('center')
    .setBackground('#fef2f2');
  
  sheet.setRowHeight(currentRow, 30);
  currentRow++;
  
  // Over/(Under) Budget
  sheet.getRange('A' + currentRow + ':F' + currentRow).merge()
    .setValue('Over/(Under) Budget')
    .setFontWeight('bold')
    .setBackground('#ecfdf5')
    .setHorizontalAlignment('center');
  
  sheet.getRange('G' + currentRow + ':L' + currentRow).merge()
    .setFormula('=IFERROR(SUMIFS(Expenses!F:F,Expenses!B:B,">="&B3,Expenses!B:B,"<="&D3)-BudgetTotalRow*(DAYS(D3,B3)/30.44),0)')
    .setNumberFormat('$#,##0.00')
    .setFontSize(14)
    .setFontWeight('bold')
    .setHorizontalAlignment('center')
    .setBackground('#ecfdf5');
  
  sheet.setRowHeight(currentRow, 30);
  currentRow++;
  
  // % of Period Budget Used
  sheet.getRange('A' + currentRow + ':F' + currentRow).merge()
    .setValue('% of Period Budget Used')
    .setFontWeight('bold')
    .setBackground(lightGray)
    .setHorizontalAlignment('center');
  
  sheet.getRange('G' + currentRow + ':L' + currentRow).merge()
    .setFormula('=IFERROR(SUMIFS(Expenses!F:F,Expenses!B:B,">="&B3,Expenses!B:B,"<="&D3)/(BudgetTotalRow*(DAYS(D3,B3)/30.44)),0)')
    .setNumberFormat('0.0%')
    .setFontSize(14)
    .setFontWeight('bold')
    .setHorizontalAlignment('center')
    .setBackground(lightGray);
  
  sheet.setRowHeight(currentRow, 30);
  currentRow += 2;
  
  // ============================================
  // EXPENSE BREAKDOWN SECTION WITH HELPER COLUMNS
  // ============================================
  
  sheet.getRange('A' + currentRow + ':L' + currentRow).merge()
    .setValue('💳 TOP 10 EXPENSE CATEGORIES (BY SPENDING)')
    .setBackground(darkGray)
    .setFontColor('#ffffff')
    .setFontWeight('bold')
    .setFontSize(14)
    .setHorizontalAlignment('center');
  sheet.setRowHeight(currentRow, 35);
  currentRow++;
  
  // Column headers for expense breakdown
  sheet.getRange('A' + currentRow).setValue('Category')
    .setFontWeight('bold')
    .setBackground(lightGray)
    .setHorizontalAlignment('center');
  
  sheet.getRange('B' + currentRow + ':J' + currentRow).merge()
    .setValue('Amount')
    .setFontWeight('bold')
    .setBackground(lightGray)
    .setHorizontalAlignment('center');
  
  sheet.getRange('K' + currentRow + ':L' + currentRow).merge()
    .setValue('% of Total')
    .setFontWeight('bold')
    .setBackground(lightGray)
    .setHorizontalAlignment('center');
  
  sheet.setRowHeight(currentRow, 25);
  
  const categoryHeaderRow = currentRow;
  currentRow++;
  
  // ✅ CREATE HIDDEN HELPER COLUMNS (N and O, columns 14 and 15)
  const helperCol1 = 14; // Column N - Category names
  const helperCol2 = 15; // Column O - Amounts
  
  // Helper column headers
  sheet.getRange(categoryHeaderRow, helperCol1).setValue('_Category');
  sheet.getRange(categoryHeaderRow, helperCol2).setValue('_Amount');
  
  // Get categories from Categories sheet
  const categoriesSheet = ss.getSheetByName('Categories');
  let categories = [];
  
  if (categoriesSheet) {
    categories = categoriesSheet.getRange('C3:C30').getValues()
      .flat()
      .filter(v => v !== '');
  }
  
  // Default categories if none exist
  if (categories.length === 0) {
    categories = [
      'Advertising & Marketing', 'Bank Fees & Interest', 'Contract Labor',
      'Education & Training', 'Equipment & Technology', 'Insurance',
      'Meals (Business)', 'Miscellaneous', 'Office Supplies',
      'Professional Services', 'Rent & Utilities', 'Shipping & Delivery',
      'Software & Subscriptions', 'Travel Expenses', 'Website'
    ];
  }
  
  // Write helper data (categories and their spending formulas)
  const helperStartRow = categoryHeaderRow + 1;
  
  for (let i = 0; i < categories.length && i < 20; i++) {
    const row = helperStartRow + i;
    
    // Category name in column N
    sheet.getRange(row, helperCol1).setValue(categories[i]);
    
    // Spending formula in column O
    sheet.getRange(row, helperCol2)
      .setFormula(`=IFERROR(SUMIFS(Expenses!$F:$F,Expenses!$E:$E,N${row},Expenses!$B:$B,">="&$B$3,Expenses!$B:$B,"<="&$D$3),0)`)
      .setNumberFormat('$#,##0.00');
  }
  
  // Hide helper columns
  sheet.hideColumns(helperCol1, 2);
  
  // ✅ CREATE VISIBLE TOP 10 USING FORMULAS THAT REFERENCE HELPERS
  const expenseBreakdownStartRow = currentRow;
  const helperEndRow = helperStartRow + 19; // Up to 20 categories
  
  for (let i = 0; i < 10; i++) {
    const row = expenseBreakdownStartRow + i;
    const rank = i + 1;
    
    // Category name - finds the category with nth highest amount
    sheet.getRange(row, 1)
      .setFormula(`=IFERROR(IF(LARGE($O$${helperStartRow}:$O$${helperEndRow},${rank})=0,"—",INDEX($N$${helperStartRow}:$N$${helperEndRow},MATCH(LARGE($O$${helperStartRow}:$O$${helperEndRow},${rank}),$O$${helperStartRow}:$O$${helperEndRow},0))),"—")`)
      .setFontSize(11);
    
    // Amount - shows the nth highest spending amount
    sheet.getRange(row, 2, 1, 9).merge()
      .setFormula(`=IFERROR(LARGE($O$${helperStartRow}:$O$${helperEndRow},${rank}),0)`)
      .setNumberFormat('$#,##0.00')
      .setHorizontalAlignment('right')
      .setFontSize(11);
    
    // Percentage - calculated as this amount / total expenses
    sheet.getRange(row, 11, 1, 2).merge()
      .setFormula(`=IFERROR(IF($E$7=0,0,B${row}/$E$7),0)`)
      .setNumberFormat('0.0%')
      .setHorizontalAlignment('center')
      .setFontSize(11);
    
    sheet.setRowHeight(row, 25);
  }
  
  currentRow += 10;
  
  // Set Budget Link
  currentRow++;
  sheet.getRange('A' + currentRow + ':L' + currentRow).merge()
    .setValue('💡 Click "Set Budget" in the menu to set monthly budgets by category')
    .setFontSize(11)
    .setFontStyle('italic')
    .setHorizontalAlignment('center')
    .setFontColor('#6b7280')
    .setBackground(lightGray);
  sheet.setRowHeight(currentRow, 35);
  
  // Column widths
  sheet.setColumnWidth(1, 180);
  for (let i = 2; i <= 12; i++) {
    sheet.setColumnWidth(i, 85);
  }
  
  // Freeze header rows
  sheet.setFrozenRows(3);
  
  logInfo('createDashboardSheet', 'Dashboard created with formula-based categories');
}

/**
 * Initializes dashboard with current data
 */
function initializeDashboard() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const dashboard = ss.getSheetByName('Dashboard');
    
    if (!dashboard) {
      logWarning('initializeDashboard', 'Dashboard sheet not found');
      return;
    }
    
    // Set default date range (current month)
    const today = new Date();
    const firstDay = new Date(today.getFullYear(), today.getMonth(), 1);
    const lastDay = new Date(today.getFullYear(), today.getMonth() + 1, 0);
    
    dashboard.getRange('B3').setValue(firstDay);
    dashboard.getRange('D3').setValue(lastDay);
    
    // Trigger calculation
    SpreadsheetApp.flush();
    
    logInfo('initializeDashboard', 'Dashboard initialized with current month');
    
  } catch (error) {
    logError('initializeDashboard', 'Failed to initialize dashboard', error.message);
  }
}
function createWelcomeSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  
  // Get the FIRST sheet (whatever it's called)
  const sheets = ss.getSheets();
  let sheet = sheets[0]; // Just use the first sheet that exists
  
  // Clear any existing content
  sheet.clear();
  
  // Rename to START HERE
  sheet.setName('🚀 START HERE');
  
  // Hide gridlines
  sheet.setHiddenGridlines(true);
  
  // Set column widths - two column layout
  sheet.setColumnWidth(1, 50);   // Left margin
  sheet.setColumnWidth(2, 800);  // Main content
  sheet.setColumnWidth(3, 50);   // Right margin
  
  let currentRow = 1;
  
  // Top spacing
  sheet.setRowHeight(currentRow, 20);
  currentRow++;
  
  // ═══════════════════════════════════════════════════════════════
  // MAIN HEADER
  // ═══════════════════════════════════════════════════════════════
  sheet.getRange(currentRow, 2).setValue('💰 INCOME & EXPENSE TRACKER')
    .setBackground('#4db8a8')
    .setFontColor('#ffffff')
    .setFontSize(32)
    .setFontWeight('bold')
    .setHorizontalAlignment('center')
    .setVerticalAlignment('middle');
  sheet.setRowHeight(currentRow, 80);
  currentRow++;
  
  // Subtitle
  sheet.getRange(currentRow, 2).setValue('Professional Bookkeeping Made Simple for Solopreneurs')
    .setBackground('#3a9688')
    .setFontColor('#ffffff')
    .setFontSize(16)
    .setFontStyle('italic')
    .setHorizontalAlignment('center')
    .setVerticalAlignment('middle');
  sheet.setRowHeight(currentRow, 40);
  currentRow++;
  
  // Spacing
  sheet.setRowHeight(currentRow, 30);
  currentRow++;
  
  // ═══════════════════════════════════════════════════════════════
  // CRITICAL: MAKE A COPY MESSAGE
  // ═══════════════════════════════════════════════════════════════
  sheet.getRange(currentRow, 2).setValue('⚠️ IMPORTANT: MAKE YOUR OWN COPY FIRST! ⚠️')
    .setFontSize(24)
    .setFontWeight('bold')
    .setFontColor('#ffffff')
    .setBackground('#ef4444')
    .setHorizontalAlignment('center')
    .setVerticalAlignment('middle');
  sheet.setRowHeight(currentRow, 60);
  currentRow++;
  
  sheet.getRange(currentRow, 2).setValue(
    '🚨 Before you do ANYTHING else, you MUST make your own copy:\n\n' +
    '1. Click: File → Make a copy\n' +
    '2. Give it a name (like "My Business Tracker")\n' +
    '3. Click "Make a copy"\n' +
    '4. Your new copy will open in a new tab\n' +
    '5. THEN follow the setup step below\n\n' +
    '❌ DO NOT setup on this sheet - it\'s the template!\n' +
    '✅ Setup ONLY on YOUR copy!'
  )
    .setFontSize(14)
    .setFontWeight('bold')
    .setFontColor('#991b1b')
    .setBackground('#fee2e2')
    .setWrap(true)
    .setHorizontalAlignment('center')
    .setVerticalAlignment('middle')
    .setBorder(true, true, true, true, false, false, '#ef4444', SpreadsheetApp.BorderStyle.SOLID_THICK);
  sheet.setRowHeight(currentRow, 200);
  currentRow++;
  
  // Spacing
  sheet.setRowHeight(currentRow, 30);
  currentRow++;
  
  // ═══════════════════════════════════════════════════════════════
  // WELCOME MESSAGE
  // ═══════════════════════════════════════════════════════════════
  sheet.getRange(currentRow, 2).setValue('👋 Welcome! Thanks for your purchase!')
    .setFontSize(18)
    .setFontWeight('bold')
    .setFontColor('#1f2937');
  sheet.setRowHeight(currentRow, 35);
  currentRow++;
  
  sheet.getRange(currentRow, 2).setValue(
    'Once you\'ve made your copy, setup takes just 60 seconds. ' +
    'Your complete tracking system will be ready to use!'
  )
    .setFontSize(14)
    .setFontColor('#6b7280')
    .setWrap(true);
  sheet.setRowHeight(currentRow, 40);
  currentRow++;
  
  // Spacing
  sheet.setRowHeight(currentRow, 20);
  currentRow++;
  
  // ═══════════════════════════════════════════════════════════════
  // WHAT YOU'LL GET
  // ═══════════════════════════════════════════════════════════════
  sheet.getRange(currentRow, 2).setValue('✨ What This Tracker Includes:')
    .setFontSize(16)
    .setFontWeight('bold')
    .setFontColor('#4db8a8')
    .setBackground('#f0fdf4');
  sheet.setRowHeight(currentRow, 35);
  currentRow++;
  
  sheet.getRange(currentRow, 2).setValue(
    '✓  Smart Dashboard with real-time KPIs and date range filtering\n' +
    '✓  Quick Entry, Bulk Entry, and CSV Import for transactions\n' +
    '✓  Tax Deductibility Tracking and Quarterly Tax Calculator\n' +
    '✓  Professional Reports (P&L, Category Breakdown, Tax Summary)\n' +
    '✓  Budget Planning with Budget vs Actual tracking\n' +
    '✓  TOP 10 Spending Categories (auto-updates)\n' +
    '✓  Customizable categories for your specific business\n' +
    '✓  Monthly and year-to-date summaries\n' +
    '✓  Archive system for old years'
  )
    .setFontSize(13)
    .setFontColor('#047857')
    .setBackground('#f0fdf4')
    .setWrap(true);
  sheet.setRowHeight(currentRow, 160);
  currentRow++;
  
  // Spacing
  sheet.setRowHeight(currentRow, 30);
  currentRow++;
  
  // ═══════════════════════════════════════════════════════════════
  // AUTHORIZATION WARNING
  // ═══════════════════════════════════════════════════════════════
  sheet.getRange(currentRow, 2).setValue('⚠️ READ THIS BEFORE YOU START SETUP!')
    .setFontSize(20)
    .setFontWeight('bold')
    .setFontColor('#ffffff')
    .setBackground('#f7941d')
    .setHorizontalAlignment('center')
    .setVerticalAlignment('middle');
  sheet.setRowHeight(currentRow, 50);
  currentRow++;
  
  sheet.getRange(currentRow, 2).setValue(
    '🔒 You Will See an "UNSAFE" Warning - This is NORMAL!\n\n' +
    'When you run setup, Google will show a warning:\n' +
    '"This app isn\'t verified" or "Go to [App Name] (unsafe)"\n\n' +
    '✅ DON\'T PANIC! This happens with ALL Google Sheets templates.\n\n' +
    'Why does this happen?\n' +
    '• When YOU make a copy, YOU own the code (not a published app)\n' +
    '• Google shows this for ALL template copies - even from trusted sellers\n' +
    '• It does NOT mean the tracker is dangerous or unsafe\n' +
    '• Your data stays 100% private in YOUR spreadsheet\n\n' +
    'What to do when you see the warning:\n' +
    '1. Click "Review Permissions"\n' +
    '2. Choose your Google account\n' +
    '3. Click "Advanced" (at the bottom)\n' +
    '4. Click "Go to Income & Expense Tracker (unsafe)"\n' +
    '5. Click "Allow"\n\n' +
    '🔐 Your data is completely safe:\n' +
    '✓  Nothing leaves your Google Sheet\n' +
    '✓  No external sharing or uploads\n' +
    '✓  Script only accesses THIS spreadsheet\n' +
    '✓  You control everything\n\n' +
    '💡 This is Google\'s standard warning for template copies.\n' +
    'It appears for ALL templates - not just this one!'
  )
    .setFontSize(13)
    .setFontColor('#92400e')
    .setBackground('#fff7ed')
    .setWrap(true)
    .setBorder(true, true, true, true, false, false, '#f7941d', SpreadsheetApp.BorderStyle.SOLID_THICK);
  sheet.setRowHeight(currentRow, 420);
  currentRow++;
  
  // Spacing
  sheet.setRowHeight(currentRow, 30);
  currentRow++;
  
  // ═══════════════════════════════════════════════════════════════
  // SETUP STEP - SINGLE STEP NOW
  // ═══════════════════════════════════════════════════════════════
  sheet.getRange(currentRow, 2).setValue('🚀 NOW YOU\'RE READY - RUN SETUP!')
    .setFontSize(20)
    .setFontWeight('bold')
    .setFontColor('#ffffff')
    .setBackground('#4db8a8')
    .setHorizontalAlignment('center')
    .setVerticalAlignment('middle');
  sheet.setRowHeight(currentRow, 60);
  currentRow++;
  
  // Spacing
  sheet.setRowHeight(currentRow, 20);
  currentRow++;
  
  // Single Setup Step
  sheet.getRange(currentRow, 2).setValue('Run the Setup Wizard ✨')
    .setFontSize(18)
    .setFontWeight('bold')
    .setFontColor('#ffffff')
    .setBackground('#4db8a8')
    .setHorizontalAlignment('center')
    .setVerticalAlignment('middle');
  sheet.setRowHeight(currentRow, 50);
  currentRow++;
  
  sheet.getRange(currentRow, 2).setValue(
    '👆 Look at the TOP of this page for the menu bar\n\n' +
    '➜  Click: 💰 Tracker → ⚙️ Settings → 🎯 First-Time Setup\n\n' +
    '➜  A welcome dialog will appear\n\n' +
    '➜  Click "Start Setup"\n\n' +
    '⚠️  You\'ll see the "unsafe" warning - follow the steps above!\n\n' +
    '➜  After you allow permissions, wait ~30 seconds\n\n' +
    '➜  All your sheets will be created automatically\n\n' +
    '➜  Enter your business information when prompted\n\n' +
    '➜  Done! Your tracker is ready to use! 🎉\n\n\n' +
    '💡 After setup, this START HERE sheet will be automatically deleted.\n' +
    '💡 A permanent Help & FAQ sheet will be available if you need it.'
  )
    .setFontSize(14)
    .setFontColor('#374151')
    .setBackground('#ecfdf5')
    .setWrap(true)
    .setBorder(true, true, true, true, false, false, '#4db8a8', SpreadsheetApp.BorderStyle.SOLID_THICK);
  sheet.setRowHeight(currentRow, 320);
  currentRow++;
  
  // Spacing
  sheet.setRowHeight(currentRow, 30);
  currentRow++;
  
  // ═══════════════════════════════════════════════════════════════
  // THAT'S IT!
  // ═══════════════════════════════════════════════════════════════
  sheet.getRange(currentRow, 2).setValue('That\'s All There Is To It! 🎊')
    .setFontSize(20)
    .setFontWeight('bold')
    .setFontColor('#047857')
    .setBackground('#d1fae5')
    .setHorizontalAlignment('center')
    .setVerticalAlignment('middle');
  sheet.setRowHeight(currentRow, 50);
  currentRow++;
  
  sheet.getRange(currentRow, 2).setValue(
    'After setup completes, you\'ll have a fully functional tracking system\n' +
    'ready to manage your business finances like a pro!\n\n' +
    'All features will be accessible from the 💰 Tracker menu at the top.'
  )
    .setFontSize(13)
    .setFontColor('#047857')
    .setBackground('#f0fdf4')
    .setHorizontalAlignment('center')
    .setWrap(true);
  sheet.setRowHeight(currentRow, 80);
  currentRow++;
  
  // Spacing
  sheet.setRowHeight(currentRow, 20);
  currentRow++;
  
  // ═══════════════════════════════════════════════════════════════
  // QUICK START GUIDE
  // ═══════════════════════════════════════════════════════════════
  sheet.getRange(currentRow, 2).setValue('⚡ Quick Start After Setup')
    .setFontSize(16)
    .setFontWeight('bold')
    .setFontColor('#1f2937')
    .setBackground('#dbeafe');
  sheet.setRowHeight(currentRow, 35);
  currentRow++;
  
  sheet.getRange(currentRow, 2).setValue(
    '1️⃣  Set Business Info: 💰 Tracker → Settings → Business Information\n\n' +
    '2️⃣  Review Categories: 💰 Tracker → Settings → Manage Categories\n\n' +
    '3️⃣  Set Your Budget: 💰 Tracker → Set Budget (optional but recommended)\n\n' +
    '4️⃣  Add Transactions: Use Quick Entry, Bulk Entry, or Import CSV\n\n' +
    '5️⃣  View Dashboard: See your financial overview anytime!\n\n' +
    '💡 Check the Help & FAQ sheet (green tab at the end) for detailed instructions'
  )
    .setFontSize(12)
    .setFontColor('#1e3a8a')
    .setBackground('#eff6ff')
    .setWrap(true);
  sheet.setRowHeight(currentRow, 140);
  currentRow++;
  
  // Spacing
  sheet.setRowHeight(currentRow, 30);
  currentRow++;
  
  // ═══════════════════════════════════════════════════════════════
  // NEED HELP?
  // ═══════════════════════════════════════════════════════════════
  sheet.getRange(currentRow, 2).setValue('❓ Need Help?')
    .setFontSize(15)
    .setFontWeight('bold')
    .setFontColor('#1f2937')
    .setBackground('#e5e7eb');
  sheet.setRowHeight(currentRow, 35);
  currentRow++;
  
  sheet.getRange(currentRow, 2).setValue(
    'If you get stuck or have questions:\n\n' +
    '📖 Check the Help & FAQ sheet (appears after setup)\n' +
    '🌐 Visit: www.balancewisebooks.com/support\n' +
    '📧 Email: support@balancewisebooks.com\n\n' +
    'We respond within 48 hours. We\'re here to help!'
  )
    .setFontSize(12)
    .setFontColor('#374151')
    .setBackground('#f3f4f6')
    .setWrap(true);
  sheet.setRowHeight(currentRow, 110);
  currentRow++;
  
  // Spacing
  sheet.setRowHeight(currentRow, 30);
  currentRow++;
  
  // ═══════════════════════════════════════════════════════════════
  // TERMS REMINDER
  // ═══════════════════════════════════════════════════════════════
  sheet.getRange(currentRow, 2).setValue('📄 Terms of Use')
    .setFontSize(14)
    .setFontWeight('bold')
    .setFontColor('#1f2937')
    .setBackground('#fef3c7');
  sheet.setRowHeight(currentRow, 35);
  currentRow++;
  
  sheet.getRange(currentRow, 2).setValue(
    'This tracker is for your personal business use.\n\n' +
    '✓  Use for all your businesses\n' +
    '✓  Make copies as needed\n' +
    '✓  Share with your accountant\n\n' +
    '✗  Please don\'t share the template file with others\n\n' +
    'Thank you for supporting small business! 💛'
  )
    .setFontSize(11)
    .setFontColor('#78350f')
    .setBackground('#fffbeb')
    .setWrap(true);
  sheet.setRowHeight(currentRow, 120);
  currentRow++;
  
  // Spacing
  sheet.setRowHeight(currentRow, 30);
  currentRow++;
  
  // ═══════════════════════════════════════════════════════════════
  // FOOTER
  // ═══════════════════════════════════════════════════════════════
  sheet.getRange(currentRow, 2).setValue('Created by BalanceWise Books')
    .setFontSize(16)
    .setFontWeight('bold')
    .setFontColor('#4db8a8')
    .setHorizontalAlignment('center');
  sheet.setRowHeight(currentRow, 30);
  currentRow++;
  
  sheet.getRange(currentRow, 2).setValue('Professional tools for solopreneurs who are building something real')
    .setFontSize(12)
    .setFontColor('#6b7280')
    .setFontStyle('italic')
    .setHorizontalAlignment('center');
  sheet.setRowHeight(currentRow, 25);
  currentRow++;
  
  sheet.getRange(currentRow, 2).setValue('www.balancewisebooks.com')
    .setFontSize(13)
    .setFontColor('#4db8a8')
    .setFontStyle('italic')
    .setHorizontalAlignment('center');
  sheet.setRowHeight(currentRow, 25);
  currentRow++;
  
  // Bottom spacing
  sheet.setRowHeight(currentRow, 30);
  
  logInfo('createWelcomeSheet', 'Welcome sheet created (Etsy version - no license)');
}
/**
 * Creates a separator tab for visual organization
 */
function createSeparatorTab(ss, name, color) {
  let sheet = ss.getSheetByName(name);
  
  if (!sheet) {
    sheet = ss.insertSheet(name);
  } else {
    sheet.clear();
  }
  
  // Make it visually clear this is just a separator
  sheet.getRange('A1:Z100')
    .setBackground(color)
    .setFontColor('#ffffff');
  
  sheet.getRange('E10:Q15').merge()
    .setValue(name)
    .setFontSize(48)
    .setFontWeight('bold')
    .setHorizontalAlignment('center')
    .setVerticalAlignment('middle');
  
  sheet.getRange('E17:Q17').merge()
    .setValue('← Use tabs below to navigate')
    .setFontSize(18)
    .setFontStyle('italic')
    .setHorizontalAlignment('center');
  
  // Protect separator (read-only)
  const protection = sheet.protect().setDescription('Separator Tab - Read Only');
  protection.setWarningOnly(true);
  
  sheet.setTabColor(color);
  
  logDebug('createSeparatorTab', 'Created separator: ' + name);
}