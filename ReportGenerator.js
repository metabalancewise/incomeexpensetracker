/**
 * ═══════════════════════════════════════════════════════════════════
 * REPORT GENERATOR - Create Custom Financial Reports
 * ═══════════════════════════════════════════════════════════════════
 */

/**
 * Shows P&L report selector
 */
function showProfitLossReport() {
  const html = HtmlService.createHtmlOutputFromFile('ProfitLossReport')
    .setWidth(450)
    .setHeight(400);
  SpreadsheetApp.getUi().showModalDialog(html, '💰 Profit & Loss Statement');
  logDebug('showProfitLossReport', 'P&L report dialog opened');
}

/**
 * Shows category breakdown report selector
 */
function showCategoryBreakdown() {
  const html = HtmlService.createHtmlOutputFromFile('CategoryBreakdown')
    .setWidth(450)
    .setHeight(400);
  SpreadsheetApp.getUi().showModalDialog(html, '📈 Category Breakdown');
  logDebug('showCategoryBreakdown', 'Category breakdown dialog opened');
}

/**
 * Shows detailed transaction report selector
 */
function showDetailReport() {
  const html = HtmlService.createHtmlOutputFromFile('DetailReport')
    .setWidth(450)
    .setHeight(450);
  SpreadsheetApp.getUi().showModalDialog(html, '📝 Transaction Details');
  logDebug('showDetailReport', 'Detail report dialog opened');
}

// ═══════════════════════════════════════════════════════════════════
// REPORT GENERATORS - Create the actual report sheets
// ═══════════════════════════════════════════════════════════════════

/**
 * Generates Profit & Loss Statement
 */
function generateProfitLossReport(startDate, endDate) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    
    // Parse dates correctly to avoid timezone issues
    const startParts = startDate.split('-');
    const endParts = endDate.split('-');
    
    const start = new Date(
      parseInt(startParts[0]), 
      parseInt(startParts[1]) - 1, 
      parseInt(startParts[2]),
      12, 0, 0
    );
    
    const end = new Date(
      parseInt(endParts[0]), 
      parseInt(endParts[1]) - 1, 
      parseInt(endParts[2]),
      12, 0, 0
    );
    
    // Format for display and sheet name
    const startStr = Utilities.formatDate(start, Session.getScriptTimeZone(), 'MM/dd/yyyy');
    const endStr = Utilities.formatDate(end, Session.getScriptTimeZone(), 'MM/dd/yyyy');
    const dateRange = Utilities.formatDate(start, Session.getScriptTimeZone(), 'MM-dd-yyyy') + 
                     ' to ' + 
                     Utilities.formatDate(end, Session.getScriptTimeZone(), 'MM-dd-yyyy');
    
    // ✅ DELETE OLD SHEET IF EXISTS
    const sheetName = 'P&L ' + dateRange;
    deleteSheetIfExists(sheetName);
    
    // Get data
    const plData = getProfitLossData(startDate, endDate);
    
    // ✅ CHECK: Did we get data?
    if (!plData || !plData.income || !plData.expenses) {
      SpreadsheetApp.getUi().alert('❌ Error: No data returned for report');
      return { success: false, error: 'No data returned' };
    }
    
    // Get business name
    const businessName = getBusinessName();
    
    // Create new sheet
    let reportSheet = ss.insertSheet(sheetName);
    
    // Brand colors
    const brandTeal = '#4db8a8';
    const darkTeal = '#3a9688';
    
    let currentRow = 1;
    
    // Business Name
    reportSheet.getRange(currentRow, 1, 1, 2).merge()
      .setValue(businessName)
      .setBackground('#ffffff')
      .setFontColor('#1f2937')
      .setFontSize(14)
      .setFontWeight('bold')
      .setHorizontalAlignment('center')
      .setVerticalAlignment('middle');
    reportSheet.setRowHeight(currentRow, 30);
    currentRow++;
    
    // Header
    reportSheet.getRange(currentRow, 1, 1, 2).merge()
      .setValue('💰 PROFIT & LOSS STATEMENT')
      .setBackground(brandTeal)
      .setFontColor('#ffffff')
      .setFontSize(18)
      .setFontWeight('bold')
      .setHorizontalAlignment('center')
      .setVerticalAlignment('middle');
    reportSheet.setRowHeight(currentRow, 50);
    currentRow++;
    
    // Date range
    reportSheet.getRange(currentRow, 1, 1, 2).merge()
      .setValue(startStr + ' to ' + endStr)
      .setFontSize(12)
      .setFontStyle('italic')
      .setHorizontalAlignment('center')
      .setFontColor('#6b7280');
    reportSheet.setRowHeight(currentRow, 25);
    currentRow++;
    
    // Blank row
    currentRow++;
    
    // INCOME SECTION
    reportSheet.getRange(currentRow, 1, 1, 2).merge()
      .setValue('INCOME')
      .setBackground(darkTeal)
      .setFontColor('#ffffff')
      .setFontWeight('bold')
      .setFontSize(14)
      .setHorizontalAlignment('center');
    reportSheet.setRowHeight(currentRow, 35);
    currentRow++;
    
    let totalIncome = 0;
    if (plData.income && plData.income.length > 0) {
      plData.income.forEach(item => {
        reportSheet.getRange(currentRow, 1).setValue(item.source);
        reportSheet.getRange(currentRow, 2).setValue(item.amount).setNumberFormat('$#,##0.00');
        totalIncome += item.amount;
        currentRow++;
      });
    }
    
    // Total Income
    reportSheet.getRange(currentRow, 1).setValue('TOTAL INCOME').setFontWeight('bold');
    reportSheet.getRange(currentRow, 2).setValue(totalIncome).setNumberFormat('$#,##0.00').setFontWeight('bold');
    reportSheet.getRange(currentRow, 1, 1, 2).setBackground('#e0f2f1');
    currentRow++;
    
    // Blank row
    currentRow++;
    
    // EXPENSES SECTION
    reportSheet.getRange(currentRow, 1, 1, 2).merge()
      .setValue('EXPENSES')
      .setBackground(darkTeal)
      .setFontColor('#ffffff')
      .setFontWeight('bold')
      .setFontSize(14)
      .setHorizontalAlignment('center');
    reportSheet.setRowHeight(currentRow, 35);
    currentRow++;
    
    let totalExpenses = 0;
    if (plData.expenses && plData.expenses.length > 0) {
      plData.expenses.forEach(item => {
        reportSheet.getRange(currentRow, 1).setValue(item.category);
        reportSheet.getRange(currentRow, 2).setValue(item.amount).setNumberFormat('$#,##0.00');
        totalExpenses += item.amount;
        currentRow++;
      });
    }
    
    // Total Expenses
    reportSheet.getRange(currentRow, 1).setValue('TOTAL EXPENSES').setFontWeight('bold');
    reportSheet.getRange(currentRow, 2).setValue(totalExpenses).setNumberFormat('$#,##0.00').setFontWeight('bold');
    reportSheet.getRange(currentRow, 1, 1, 2).setBackground('#ffebee');
    currentRow++;
    
    // Blank row
    currentRow++;
    
    // NET PROFIT/LOSS
    const netProfit = totalIncome - totalExpenses;
    reportSheet.getRange(currentRow, 1).setValue('NET PROFIT').setFontWeight('bold').setFontSize(14);
    reportSheet.getRange(currentRow, 2).setValue(netProfit).setNumberFormat('$#,##0.00').setFontWeight('bold').setFontSize(14);
    reportSheet.getRange(currentRow, 1, 1, 2).setBackground(brandTeal).setFontColor('#ffffff');
    reportSheet.setRowHeight(currentRow, 40);
    currentRow++;
    
    // Format columns
    reportSheet.setColumnWidth(1, 300);
    reportSheet.setColumnWidth(2, 150);
    
    // Activate the new sheet
    ss.setActiveSheet(reportSheet);
    
    // ✅ Position in Reports section
    positionReportSheet(reportSheet);
    
    SpreadsheetApp.getActiveSpreadsheet().toast('✅ P&L report generated!', 'Success', 3);
    
    logInfo('generateProfitLossReport', 'P&L report generated', { startDate: startStr, endDate: endStr });
    
    return { success: true, message: 'Report generated successfully!' };
    
  } catch (error) {
    logError('generateProfitLossReport', 'Failed to generate report', error.message);
    return { success: false, error: error.message };
  }
}

/**
 * Generates Category Breakdown report
 */
function generateCategoryBreakdownReport(startDate, endDate, type) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    
    // Parse dates
    const startParts = startDate.split('-');
    const endParts = endDate.split('-');
    
    const start = new Date(
      parseInt(startParts[0]), 
      parseInt(startParts[1]) - 1, 
      parseInt(startParts[2]),
      12, 0, 0
    );
    
    const end = new Date(
      parseInt(endParts[0]), 
      parseInt(endParts[1]) - 1, 
      parseInt(endParts[2]),
      12, 0, 0
    );
    
    const startStr = Utilities.formatDate(start, Session.getScriptTimeZone(), 'MM/dd/yyyy');
    const endStr = Utilities.formatDate(end, Session.getScriptTimeZone(), 'MM/dd/yyyy');
    const dateRange = Utilities.formatDate(start, Session.getScriptTimeZone(), 'MM-dd-yyyy') + 
                     ' to ' + 
                     Utilities.formatDate(end, Session.getScriptTimeZone(), 'MM-dd-yyyy');
    
    // ✅ DELETE OLD SHEET IF EXISTS
    const typeLabel = type === 'both' ? 'All Categories' : (type === 'income' ? 'Income' : 'Expenses');
    const sheetName = 'Category ' + typeLabel + ' ' + dateRange;
    deleteSheetIfExists(sheetName);
    
    // Get data
    const breakdownData = getCategoryBreakdown(startDate, endDate, type);
    
    // Get business name
    const businessName = getBusinessName();
    
    // Create new sheet
    let reportSheet = ss.insertSheet(sheetName);
    
    // Brand colors
    const brandTeal = '#4db8a8';
    const incomeOrange = '#f7941d';
    const expenseRed = '#ef4444';
    
    let currentRow = 1;
    
    // Business Name
    reportSheet.getRange(currentRow, 1, 1, 3).merge()
      .setValue(businessName)
      .setBackground('#ffffff')
      .setFontColor('#1f2937')
      .setFontSize(14)
      .setFontWeight('bold')
      .setHorizontalAlignment('center')
      .setVerticalAlignment('middle');
    reportSheet.setRowHeight(currentRow, 30);
    currentRow++;
    
    // Header
    reportSheet.getRange(currentRow, 1, 1, 3).merge()
      .setValue('📈 CATEGORY BREAKDOWN REPORT')
      .setBackground(brandTeal)
      .setFontColor('#ffffff')
      .setFontSize(18)
      .setFontWeight('bold')
      .setHorizontalAlignment('center')
      .setVerticalAlignment('middle');
    reportSheet.setRowHeight(currentRow, 50);
    currentRow++;
    
    // Date range
    reportSheet.getRange(currentRow, 1, 1, 3).merge()
      .setValue(startStr + ' to ' + endStr)
      .setFontSize(12)
      .setFontStyle('italic')
      .setHorizontalAlignment('center')
      .setFontColor('#6b7280');
    reportSheet.setRowHeight(currentRow, 25);
    currentRow++;
    
    // Blank row
    currentRow++;
    
    // Income Section
    if ((type === 'income' || type === 'both') && breakdownData.income.length > 0) {
      reportSheet.getRange(currentRow, 1, 1, 3).merge()
        .setValue('💰 INCOME BY SOURCE')
        .setBackground(incomeOrange)
        .setFontColor('#ffffff')
        .setFontSize(14)
        .setFontWeight('bold')
        .setHorizontalAlignment('center');
      reportSheet.setRowHeight(currentRow, 35);
      currentRow++;
      
      // Headers
      reportSheet.getRange(currentRow, 1).setValue('Source');
      reportSheet.getRange(currentRow, 2).setValue('Amount');
      reportSheet.getRange(currentRow, 3).setValue('% of Total');
      reportSheet.getRange(currentRow, 1, 1, 3)
        .setBackground('#fff7ed')
        .setFontWeight('bold')
        .setHorizontalAlignment('center');
      currentRow++;
      
      // Data
      let incomeTotal = 0;
      breakdownData.income.sort((a, b) => b.amount - a.amount);
      breakdownData.income.forEach(item => {
        if (item.amount > 0) {
          reportSheet.getRange(currentRow, 1).setValue(item.name);
          reportSheet.getRange(currentRow, 2).setValue(item.amount).setNumberFormat('$#,##0.00');
          reportSheet.getRange(currentRow, 3).setValue(item.percent / 100).setNumberFormat('0.0%');
          incomeTotal += item.amount;
          currentRow++;
        }
      });
      
      // Total
      reportSheet.getRange(currentRow, 1).setValue('TOTAL INCOME').setFontWeight('bold');
      reportSheet.getRange(currentRow, 2).setValue(incomeTotal).setNumberFormat('$#,##0.00').setFontWeight('bold');
      reportSheet.getRange(currentRow, 3).setValue('100.0%').setFontWeight('bold');
      reportSheet.getRange(currentRow, 1, 1, 3).setBackground('#fff7ed');
      currentRow++;
      
      currentRow++; // Blank row
    }
    
    // Expense Section
    if ((type === 'expense' || type === 'both') && breakdownData.expense.length > 0) {
      reportSheet.getRange(currentRow, 1, 1, 3).merge()
        .setValue('💳 EXPENSES BY CATEGORY')
        .setBackground(expenseRed)
        .setFontColor('#ffffff')
        .setFontSize(14)
        .setFontWeight('bold')
        .setHorizontalAlignment('center');
      reportSheet.setRowHeight(currentRow, 35);
      currentRow++;
      
      // Headers
      reportSheet.getRange(currentRow, 1).setValue('Category');
      reportSheet.getRange(currentRow, 2).setValue('Amount');
      reportSheet.getRange(currentRow, 3).setValue('% of Total');
      reportSheet.getRange(currentRow, 1, 1, 3)
        .setBackground('#fef2f2')
        .setFontWeight('bold')
        .setHorizontalAlignment('center');
      currentRow++;
      
      // Data
      let expenseTotal = 0;
      breakdownData.expense.sort((a, b) => b.amount - a.amount);
      
      breakdownData.expense.forEach(item => {
        if (item.amount > 0) {
          reportSheet.getRange(currentRow, 1).setValue(item.name);
          reportSheet.getRange(currentRow, 2).setValue(item.amount).setNumberFormat('$#,##0.00');
          reportSheet.getRange(currentRow, 3).setValue(item.percent / 100).setNumberFormat('0.0%');
          expenseTotal += item.amount;
          currentRow++;
        }
      });
      
      // Total
      reportSheet.getRange(currentRow, 1).setValue('TOTAL EXPENSES').setFontWeight('bold');
      reportSheet.getRange(currentRow, 2).setValue(expenseTotal).setNumberFormat('$#,##0.00').setFontWeight('bold');
      reportSheet.getRange(currentRow, 3).setValue('100.0%').setFontWeight('bold');
      reportSheet.getRange(currentRow, 1, 1, 3).setBackground('#fef2f2');
      currentRow++;
      
      currentRow++; // Blank row
    }
    
    // Net Profit (if both)
    if (type === 'both' && breakdownData.income.length > 0 && breakdownData.expense.length > 0) {
      const incomeTotal = breakdownData.income.reduce((sum, item) => sum + item.amount, 0);
      const expenseTotal = breakdownData.expense.reduce((sum, item) => sum + item.amount, 0);
      const netProfit = incomeTotal - expenseTotal;
      
      reportSheet.getRange(currentRow, 1, 1, 3).merge()
        .setValue('NET PROFIT')
        .setBackground(brandTeal)
        .setFontColor('#ffffff')
        .setFontSize(14)
        .setFontWeight('bold')
        .setHorizontalAlignment('center');
      currentRow++;
      
      reportSheet.getRange(currentRow, 1, 1, 3).merge()
        .setValue(netProfit)
        .setNumberFormat('$#,##0.00')
        .setFontSize(18)
        .setFontWeight('bold')
        .setHorizontalAlignment('center')
        .setBackground('#ecfdf5');
      currentRow++;
    }
    
    // Format columns
    reportSheet.setColumnWidth(1, 250);
    reportSheet.setColumnWidth(2, 150);
    reportSheet.setColumnWidth(3, 120);
    
    // Activate the new sheet
    ss.setActiveSheet(reportSheet);
    
    // ✅ Position in Reports section
    positionReportSheet(reportSheet);
    
    SpreadsheetApp.getActiveSpreadsheet().toast('✅ Category breakdown report generated!', 'Success', 3);
    
    logInfo('generateCategoryBreakdownReport', 'Category breakdown sheet generated', { type, startDate, endDate });
    
    return { success: true, message: 'Report generated successfully!' };
    
  } catch (error) {
    logError('generateCategoryBreakdownReport', 'Failed to generate report', error.message);
    return { success: false, error: error.message };
  }
}

/**
 * Generates Detail Report (all transactions)
 */
function generateDetailReport(startDate, endDate, type) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    
    // Parse dates
    const startParts = startDate.split('-');
    const endParts = endDate.split('-');
    
    const start = new Date(
      parseInt(startParts[0]), 
      parseInt(startParts[1]) - 1, 
      parseInt(startParts[2]),
      12, 0, 0
    );
    
    const end = new Date(
      parseInt(endParts[0]), 
      parseInt(endParts[1]) - 1, 
      parseInt(endParts[2]),
      12, 0, 0
    );
    
    const startStr = Utilities.formatDate(start, Session.getScriptTimeZone(), 'MM/dd/yyyy');
    const endStr = Utilities.formatDate(end, Session.getScriptTimeZone(), 'MM/dd/yyyy');
    const dateRange = Utilities.formatDate(start, Session.getScriptTimeZone(), 'MM-dd-yyyy') + 
                     ' to ' + 
                     Utilities.formatDate(end, Session.getScriptTimeZone(), 'MM-dd-yyyy');
    
    // Delete old sheet if exists
    const typeLabel = type === 'both' ? 'All Transactions' : (type === 'income' ? 'Income' : 'Expenses');
    const sheetName = 'Detail ' + typeLabel + ' ' + dateRange;
    deleteSheetIfExists(sheetName);
    
    // Get data
    const transactions = getDetailedTransactions(startDate, endDate, type);
    
    // Get business name
    const businessName = getBusinessName();
    
    // Create new sheet
    let reportSheet = ss.insertSheet(sheetName);
    
    // Brand colors
    const brandTeal = '#4db8a8';
    const incomeOrange = '#f7941d';
    const expenseRed = '#ef4444';
    
    let currentRow = 1;
    
    // Business Name
    reportSheet.getRange(currentRow, 1, 1, 5).merge()
      .setValue(businessName)
      .setBackground('#ffffff')
      .setFontColor('#1f2937')
      .setFontSize(14)
      .setFontWeight('bold')
      .setHorizontalAlignment('center')
      .setVerticalAlignment('middle');
    reportSheet.setRowHeight(currentRow, 30);
    currentRow++;
    
    // Header
    reportSheet.getRange(currentRow, 1, 1, 5).merge()
      .setValue('📝 TRANSACTION DETAILS - ' + typeLabel.toUpperCase())
      .setBackground(brandTeal)
      .setFontColor('#ffffff')
      .setFontSize(18)
      .setFontWeight('bold')
      .setHorizontalAlignment('center')
      .setVerticalAlignment('middle');
    reportSheet.setRowHeight(currentRow, 50);
    currentRow++;
    
    // Date range
    reportSheet.getRange(currentRow, 1, 1, 5).merge()
      .setValue(startStr + ' to ' + endStr + ' - ' + transactions.length + ' transactions')
      .setFontSize(12)
      .setFontStyle('italic')
      .setHorizontalAlignment('center')
      .setFontColor('#6b7280');
    reportSheet.setRowHeight(currentRow, 25);
    currentRow++;
    
    // Blank row
    currentRow++;
    
    // Separate transactions by type
    const incomeTransactions = transactions.filter(t => t.type === 'income');
    const expenseTransactions = transactions.filter(t => t.type === 'expense');
    
    // INCOME SECTION
    if ((type === 'income' || type === 'both') && incomeTransactions.length > 0) {
      reportSheet.getRange(currentRow, 1, 1, 5).merge()
        .setValue('💰 INCOME TRANSACTIONS')
        .setBackground(incomeOrange)
        .setFontColor('#ffffff')
        .setFontWeight('bold')
        .setFontSize(14)
        .setHorizontalAlignment('center');
      reportSheet.setRowHeight(currentRow, 35);
      currentRow++;
      
      // Column headers
      reportSheet.getRange(currentRow, 1).setValue('Date');
      reportSheet.getRange(currentRow, 2).setValue('Source');
      reportSheet.getRange(currentRow, 3).setValue('Category');
      reportSheet.getRange(currentRow, 4).setValue('Amount');
      reportSheet.getRange(currentRow, 5).setValue('Notes');
      reportSheet.getRange(currentRow, 1, 1, 5)
        .setBackground('#fff7ed')
        .setFontWeight('bold')
        .setHorizontalAlignment('center');
      currentRow++;
      
      // Income data
      let incomeTotal = 0;
      incomeTransactions.forEach(transaction => {
        reportSheet.getRange(currentRow, 1).setValue(transaction.date);
        reportSheet.getRange(currentRow, 2).setValue(transaction.source);
        reportSheet.getRange(currentRow, 3).setValue(transaction.category);
        reportSheet.getRange(currentRow, 4).setValue(transaction.amount).setNumberFormat('$#,##0.00');
        reportSheet.getRange(currentRow, 5).setValue(transaction.notes || '');
        incomeTotal += transaction.amount;
        currentRow++;
      });
      
      // Income total row
      reportSheet.getRange(currentRow, 1, 1, 3).merge()
        .setValue('TOTAL INCOME')
        .setFontWeight('bold')
        .setBackground('#fff7ed');
      reportSheet.getRange(currentRow, 4).setValue(incomeTotal)
        .setNumberFormat('$#,##0.00')
        .setFontWeight('bold')
        .setBackground('#fff7ed');
      reportSheet.getRange(currentRow, 5).setBackground('#fff7ed');
      reportSheet.setRowHeight(currentRow, 30);
      currentRow++;
      
      currentRow++; // Blank row
    }
    
    // EXPENSE SECTION
    if ((type === 'expense' || type === 'both') && expenseTransactions.length > 0) {
      reportSheet.getRange(currentRow, 1, 1, 5).merge()
        .setValue('💳 EXPENSE TRANSACTIONS')
        .setBackground(expenseRed)
        .setFontColor('#ffffff')
        .setFontWeight('bold')
        .setFontSize(14)
        .setHorizontalAlignment('center');
      reportSheet.setRowHeight(currentRow, 35);
      currentRow++;
      
      // Column headers
      reportSheet.getRange(currentRow, 1).setValue('Date');
      reportSheet.getRange(currentRow, 2).setValue('Vendor');
      reportSheet.getRange(currentRow, 3).setValue('Category');
      reportSheet.getRange(currentRow, 4).setValue('Amount');
      reportSheet.getRange(currentRow, 5).setValue('Notes');
      reportSheet.getRange(currentRow, 1, 1, 5)
        .setBackground('#fef2f2')
        .setFontWeight('bold')
        .setHorizontalAlignment('center');
      currentRow++;
      
      // Expense data
      let expenseTotal = 0;
      expenseTransactions.forEach(transaction => {
        reportSheet.getRange(currentRow, 1).setValue(transaction.date);
        reportSheet.getRange(currentRow, 2).setValue(transaction.source);
        reportSheet.getRange(currentRow, 3).setValue(transaction.category);
        reportSheet.getRange(currentRow, 4).setValue(transaction.amount).setNumberFormat('$#,##0.00');
        reportSheet.getRange(currentRow, 5).setValue(transaction.notes || '');
        expenseTotal += transaction.amount;
        currentRow++;
      });
      
      // Expense total row
      reportSheet.getRange(currentRow, 1, 1, 3).merge()
        .setValue('TOTAL EXPENSES')
        .setFontWeight('bold')
        .setBackground('#fef2f2');
      reportSheet.getRange(currentRow, 4).setValue(expenseTotal)
        .setNumberFormat('$#,##0.00')
        .setFontWeight('bold')
        .setBackground('#fef2f2');
      reportSheet.getRange(currentRow, 5).setBackground('#fef2f2');
      reportSheet.setRowHeight(currentRow, 30);
      currentRow++;
      
      currentRow++; // Blank row
    }
    
    // NET SUMMARY (if both types)
    if (type === 'both' && incomeTransactions.length > 0 && expenseTransactions.length > 0) {
      const incomeTotal = incomeTransactions.reduce((sum, t) => sum + t.amount, 0);
      const expenseTotal = expenseTransactions.reduce((sum, t) => sum + t.amount, 0);
      const netProfit = incomeTotal - expenseTotal;
      
      reportSheet.getRange(currentRow, 1, 1, 3).merge()
        .setValue('NET PROFIT')
        .setFontWeight('bold')
        .setFontSize(13)
        .setBackground(brandTeal)
        .setFontColor('#ffffff');
      reportSheet.getRange(currentRow, 4).setValue(netProfit)
        .setNumberFormat('$#,##0.00')
        .setFontWeight('bold')
        .setFontSize(14)
        .setBackground(brandTeal)
        .setFontColor('#ffffff');
      reportSheet.getRange(currentRow, 5).setBackground(brandTeal);
      reportSheet.setRowHeight(currentRow, 35);
      currentRow++;
    }
    
    // Format columns
    reportSheet.setColumnWidth(1, 100);
    reportSheet.setColumnWidth(2, 200);
    reportSheet.setColumnWidth(3, 150);
    reportSheet.setColumnWidth(4, 120);
    reportSheet.setColumnWidth(5, 250);
    
    // Freeze header rows
    reportSheet.setFrozenRows(4);
    
    // Activate the new sheet
    ss.setActiveSheet(reportSheet);
    
    // ✅ Position in Reports section
    positionReportSheet(reportSheet);
    
    SpreadsheetApp.getActiveSpreadsheet().toast('✅ Transaction detail report generated!', 'Success', 3);
    
    logInfo('generateDetailReport', 'Detail report generated', { 
      type, 
      startDate, 
      endDate, 
      count: transactions.length,
      incomeCount: incomeTransactions.length,
      expenseCount: expenseTransactions.length
    });
    
    return { success: true, message: 'Report generated successfully!' };
    
  } catch (error) {
    logError('generateDetailReport', 'Failed to generate report', error.message);
    return { success: false, error: error.message };
  }
}

// ═══════════════════════════════════════════════════════════════════
// HELPER FUNCTIONS - Get data for reports
// ═══════════════════════════════════════════════════════════════════

/**
 * Gets P&L data for the specified date range
 */
function getProfitLossData(startDate, endDate) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    
    // Parse dates correctly - start of day to end of day for comparisons
    const startParts = startDate.split('-');
    const endParts = endDate.split('-');
    
    const start = new Date(
      parseInt(startParts[0]), 
      parseInt(startParts[1]) - 1, 
      parseInt(startParts[2]),
      0, 0, 0
    );
    
    const end = new Date(
      parseInt(endParts[0]), 
      parseInt(endParts[1]) - 1, 
      parseInt(endParts[2]),
      23, 59, 59
    );
    
    const result = {
      income: [],
      expenses: []
    };
    
    // Get Income data
    const incomeSheet = ss.getSheetByName('Income');
    if (incomeSheet) {
      const incomeData = incomeSheet.getDataRange().getValues();
      if (incomeData.length > 1) {
        const incomeHeaders = incomeData[0];
        
        const dateCol = incomeHeaders.indexOf('Date');
        const sourceCol = incomeHeaders.indexOf('Source');
        const amountCol = incomeHeaders.indexOf('Amount');
        
        if (dateCol !== -1 && sourceCol !== -1 && amountCol !== -1) {
          const sourceTotals = {};
          
          for (let i = 1; i < incomeData.length; i++) {
            const row = incomeData[i];
            if (!row[dateCol]) continue;
            
            const rowDate = new Date(row[dateCol]);
            const source = row[sourceCol] || 'Uncategorized';
            const amount = parseFloat(row[amountCol]) || 0;
            
            if (rowDate >= start && rowDate <= end && amount > 0) {
              if (!sourceTotals[source]) {
                sourceTotals[source] = 0;
              }
              sourceTotals[source] += amount;
            }
          }
          
          for (const source in sourceTotals) {
            result.income.push({
              source: source,
              amount: sourceTotals[source]
            });
          }
        }
      }
    }
    
    // Get Expense data
    const expenseSheet = ss.getSheetByName('Expenses');
    if (expenseSheet) {
      const expenseData = expenseSheet.getDataRange().getValues();
      if (expenseData.length > 1) {
        const expenseHeaders = expenseData[0];
        
        const dateCol = expenseHeaders.indexOf('Date');
        const categoryCol = expenseHeaders.indexOf('Category');
        const amountCol = expenseHeaders.indexOf('Amount');
        
        if (dateCol !== -1 && categoryCol !== -1 && amountCol !== -1) {
          const categoryTotals = {};
          
          for (let i = 1; i < expenseData.length; i++) {
            const row = expenseData[i];
            if (!row[dateCol]) continue;
            
            const rowDate = new Date(row[dateCol]);
            const category = row[categoryCol] || 'Uncategorized';
            const amount = parseFloat(row[amountCol]) || 0;
            
            if (rowDate >= start && rowDate <= end && amount > 0) {
              if (!categoryTotals[category]) {
                categoryTotals[category] = 0;
              }
              categoryTotals[category] += amount;
            }
          }
          
          for (const category in categoryTotals) {
            result.expenses.push({
              category: category,
              amount: categoryTotals[category]
            });
          }
        }
      }
    }
    
    logInfo('getProfitLossData', 'Data retrieved', { 
      incomeSources: result.income.length, 
      expenseCategories: result.expenses.length 
    });
    
    return result;
    
  } catch (error) {
    logError('getProfitLossData', 'Failed to get data', error.message);
    return { income: [], expenses: [] };
  }
}

/**
 * Gets category breakdown data for date range (income, expense, or both)
 */
function getCategoryBreakdown(startDate, endDate, type) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const result = {
      income: [],
      expense: []
    };
    
    // Parse dates correctly - start of day to end of day for comparisons
    const startParts = startDate.split('-');
    const endParts = endDate.split('-');
    
    const start = new Date(
      parseInt(startParts[0]), 
      parseInt(startParts[1]) - 1, 
      parseInt(startParts[2]),
      0, 0, 0
    );
    
    const end = new Date(
      parseInt(endParts[0]), 
      parseInt(endParts[1]) - 1, 
      parseInt(endParts[2]),
      23, 59, 59
    );
    
    // Get Income data if requested
    if (type === 'income' || type === 'both') {
      const incomeSheet = ss.getSheetByName('Income');
      if (incomeSheet) {
        const data = incomeSheet.getDataRange().getValues();
        if (data.length > 1) {
          const headers = data[0];
          
          const dateCol = headers.indexOf('Date');
          const sourceCol = headers.indexOf('Source');
          const amountCol = headers.indexOf('Amount');
          
          if (dateCol !== -1 && sourceCol !== -1 && amountCol !== -1) {
            const sourceTotals = {};
            let grandTotal = 0;
            
            for (let i = 1; i < data.length; i++) {
              const row = data[i];
              if (!row[dateCol]) continue;
              
              const rowDate = new Date(row[dateCol]);
              const source = row[sourceCol] || 'Uncategorized';
              const amount = parseFloat(row[amountCol]) || 0;
              
              if (rowDate >= start && rowDate <= end && amount > 0) {
                if (!sourceTotals[source]) {
                  sourceTotals[source] = 0;
                }
                sourceTotals[source] += amount;
                grandTotal += amount;
              }
            }
            
            // Format results
            for (const source in sourceTotals) {
              result.income.push({
                name: source,
                amount: sourceTotals[source],
                percent: grandTotal > 0 ? (sourceTotals[source] / grandTotal) * 100 : 0
              });
            }
          }
        }
      }
    }
    
    // Get Expense data if requested
    if (type === 'expense' || type === 'both') {
      const expensesSheet = ss.getSheetByName('Expenses');
      if (expensesSheet) {
        const data = expensesSheet.getDataRange().getValues();
        if (data.length > 1) {
          const headers = data[0];
          
          const dateCol = headers.indexOf('Date');
          const categoryCol = headers.indexOf('Category');
          const amountCol = headers.indexOf('Amount');
          
          if (dateCol !== -1 && categoryCol !== -1 && amountCol !== -1) {
            const categoryTotals = {};
            let grandTotal = 0;
            
            for (let i = 1; i < data.length; i++) {
              const row = data[i];
              if (!row[dateCol]) continue;
              
              const rowDate = new Date(row[dateCol]);
              const category = row[categoryCol] || 'Uncategorized';
              const amount = parseFloat(row[amountCol]) || 0;
              
              if (rowDate >= start && rowDate <= end && amount > 0) {
                if (!categoryTotals[category]) {
                  categoryTotals[category] = 0;
                }
                categoryTotals[category] += amount;
                grandTotal += amount;
              }
            }
            
            // Format results
            for (const category in categoryTotals) {
              result.expense.push({
                name: category,
                amount: categoryTotals[category],
                percent: grandTotal > 0 ? (categoryTotals[category] / grandTotal) * 100 : 0
              });
            }
          }
        }
      }
    }
    
    logInfo('getCategoryBreakdown', 'Data retrieved', { 
      incomeSources: result.income.length, 
      expenseCategories: result.expense.length 
    });
    
    return result;
    
  } catch (error) {
    logError('getCategoryBreakdown', 'Failed to get breakdown', error.message);
    return { income: [], expense: [] };
  }
}

/**
 * Gets detailed transaction list for the specified date range and type
 */
function getDetailedTransactions(startDate, endDate, type) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    
    // Parse dates correctly - start of day to end of day for comparisons
    const startParts = startDate.split('-');
    const endParts = endDate.split('-');
    
    const start = new Date(
      parseInt(startParts[0]), 
      parseInt(startParts[1]) - 1, 
      parseInt(startParts[2]),
      0, 0, 0
    );
    
    const end = new Date(
      parseInt(endParts[0]), 
      parseInt(endParts[1]) - 1, 
      parseInt(endParts[2]),
      23, 59, 59
    );
    
    const transactions = [];
    
    // Get Income transactions if requested
    if (type === 'income' || type === 'both') {
      const incomeSheet = ss.getSheetByName('Income');
      if (incomeSheet) {
        const data = incomeSheet.getDataRange().getValues();
        if (data.length > 1) {
          const headers = data[0];
          
          const dateCol = headers.indexOf('Date');
          const sourceCol = headers.indexOf('Source');
          const categoryCol = headers.indexOf('Category');
          const amountCol = headers.indexOf('Amount');
          const notesCol = headers.indexOf('Notes');
          
          if (dateCol !== -1 && sourceCol !== -1 && amountCol !== -1) {
            for (let i = 1; i < data.length; i++) {
              const row = data[i];
              if (!row[dateCol]) continue;
              
              const rowDate = new Date(row[dateCol]);
              
              if (rowDate >= start && rowDate <= end) {
                const amount = parseFloat(row[amountCol]) || 0;
                if (amount > 0) {
                  transactions.push({
                    date: Utilities.formatDate(rowDate, Session.getScriptTimeZone(), 'MM/dd/yyyy'),
                    source: row[sourceCol] || '',
                    category: categoryCol !== -1 ? (row[categoryCol] || '') : '',
                    amount: amount,
                    notes: notesCol !== -1 ? (row[notesCol] || '') : '',
                    type: 'income'
                  });
                }
              }
            }
          }
        }
      }
    }
    
    // Get Expense transactions if requested
    if (type === 'expense' || type === 'both') {
      const expenseSheet = ss.getSheetByName('Expenses');
      if (expenseSheet) {
        const data = expenseSheet.getDataRange().getValues();
        if (data.length > 1) {
          const headers = data[0];
          
          const dateCol = headers.indexOf('Date');
          const vendorCol = headers.indexOf('Vendor Name');
          const categoryCol = headers.indexOf('Category');
          const amountCol = headers.indexOf('Amount');
          const notesCol = headers.indexOf('Notes');
          
          if (dateCol !== -1 && vendorCol !== -1 && amountCol !== -1) {
            for (let i = 1; i < data.length; i++) {
              const row = data[i];
              if (!row[dateCol]) continue;
              
              const rowDate = new Date(row[dateCol]);
              
              if (rowDate >= start && rowDate <= end) {
                const amount = parseFloat(row[amountCol]) || 0;
                if (amount > 0) {
                  transactions.push({
                    date: Utilities.formatDate(rowDate, Session.getScriptTimeZone(), 'MM/dd/yyyy'),
                    source: row[vendorCol] || '',
                    category: categoryCol !== -1 ? (row[categoryCol] || '') : '',
                    amount: amount,
                    notes: notesCol !== -1 ? (row[notesCol] || '') : '',
                    type: 'expense'
                  });
                }
              }
            }
          }
        }
      }
    }
    
    // Sort by date (newest first)
    transactions.sort((a, b) => {
      const dateA = new Date(a.date);
      const dateB = new Date(b.date);
      return dateB - dateA;
    });
    
    logInfo('getDetailedTransactions', 'Transactions retrieved', { 
      count: transactions.length,
      type: type
    });
    
    return transactions;
    
  } catch (error) {
    logError('getDetailedTransactions', 'Failed to get transactions', error.message);
    return [];
  }
}
/**
 * Gets the business name from Document Properties
 */
function getBusinessName() {
  try {
    const docProps = PropertiesService.getDocumentProperties();
    const businessName = docProps.getProperty('businessName');
    
    // If no business name set, return a helpful default
    if (!businessName || businessName.trim() === '') {
      return 'My Business'; // Better default than just "Business"
    }
    
    return businessName;
    
  } catch (error) {
    logError('getBusinessName', 'Failed to get business name', error.message);
    return 'My Business';
  }
}
// ═══════════════════════════════════════════════════════════════════
// TAX SUMMARY REPORT
// ═══════════════════════════════════════════════════════════════════

/**
 * Shows tax summary report selector
 */
function showTaxSummaryReport() {
  const html = HtmlService.createHtmlOutputFromFile('TaxSummary')
    .setWidth(450)
    .setHeight(650);
  SpreadsheetApp.getUi().showModalDialog(html, '📋 Tax Summary Report');
  logDebug('showTaxSummaryReport', 'Tax summary dialog opened');
}

/**
 * Generates Tax Summary Report WITH DEDUCTIBILITY
 */
function generateTaxSummaryReport(startDate, endDate, taxBracket) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    
    // Parse dates correctly to avoid timezone issues
    const startParts = startDate.split('-');
    const endParts = endDate.split('-');
    
    const start = new Date(
      parseInt(startParts[0]), 
      parseInt(startParts[1]) - 1, 
      parseInt(startParts[2]),
      12, 0, 0
    );
    
    const end = new Date(
      parseInt(endParts[0]), 
      parseInt(endParts[1]) - 1, 
      parseInt(endParts[2]),
      12, 0, 0
    );
    
    // Format for display
    const startStr = Utilities.formatDate(start, Session.getScriptTimeZone(), 'MM/dd/yyyy');
    const endStr = Utilities.formatDate(end, Session.getScriptTimeZone(), 'MM/dd/yyyy');
    const dateRange = Utilities.formatDate(start, Session.getScriptTimeZone(), 'MM-dd-yyyy') + 
                     ' to ' + 
                     Utilities.formatDate(end, Session.getScriptTimeZone(), 'MM-dd-yyyy');
    
    // ✅ DELETE OLD SHEET IF EXISTS
    const sheetName = 'Tax Summary ' + dateRange;
    deleteSheetIfExists(sheetName);
    
    // Get data
    const taxData = getTaxData(startDate, endDate);
    
    // Get business name
    const businessName = getBusinessName();
    
    // Create new sheet
    let reportSheet = ss.insertSheet(sheetName);
    
    // Brand colors
    const brandTeal = '#4db8a8';
    const incomeGreen = '#10b981';
    const expenseRed = '#ef4444';
    const warningYellow = '#f59e0b';
    
    let currentRow = 1;
    
    // Business Name
    reportSheet.getRange(currentRow, 1, 1, 4).merge()
      .setValue(businessName)
      .setBackground('#ffffff')
      .setFontColor('#1f2937')
      .setFontSize(14)
      .setFontWeight('bold')
      .setHorizontalAlignment('center')
      .setVerticalAlignment('middle');
    reportSheet.setRowHeight(currentRow, 30);
    currentRow++;
    
    // Header
    reportSheet.getRange(currentRow, 1, 1, 4).merge()
      .setValue('📋 TAX SUMMARY REPORT')
      .setBackground(brandTeal)
      .setFontColor('#ffffff')
      .setFontSize(18)
      .setFontWeight('bold')
      .setHorizontalAlignment('center')
      .setVerticalAlignment('middle');
    reportSheet.setRowHeight(currentRow, 50);
    currentRow++;
    
    // Date range
    reportSheet.getRange(currentRow, 1, 1, 4).merge()
      .setValue(startStr + ' to ' + endStr)
      .setFontSize(12)
      .setFontStyle('italic')
      .setHorizontalAlignment('center')
      .setFontColor('#6b7280');
    reportSheet.setRowHeight(currentRow, 25);
    currentRow++;
    
    // Warning
    reportSheet.getRange(currentRow, 1, 1, 4).merge()
      .setValue('⚠️ ESTIMATE ONLY - Consult a tax professional for official tax advice')
      .setFontSize(10)
      .setFontWeight('bold')
      .setHorizontalAlignment('center')
      .setFontColor('#92400e')
      .setBackground('#fef3c7');
    reportSheet.setRowHeight(currentRow, 30);
    currentRow++;
    
    // Blank row
    currentRow++;
    
    // INCOME SECTION
    reportSheet.getRange(currentRow, 1, 1, 4).merge()
      .setValue('💰 TOTAL INCOME (1099 Income)')
      .setBackground(incomeGreen)
      .setFontColor('#ffffff')
      .setFontWeight('bold')
      .setFontSize(14)
      .setHorizontalAlignment('center');
    reportSheet.setRowHeight(currentRow, 35);
    currentRow++;
    
    reportSheet.getRange(currentRow, 1, 1, 3).merge()
      .setValue('Gross Revenue')
      .setFontWeight('bold')
      .setBackground('#f0fdf4');
    
    reportSheet.getRange(currentRow, 4)
      .setValue(taxData.totalIncome)
      .setNumberFormat('$#,##0.00')
      .setFontWeight('bold')
      .setFontSize(16)
      .setHorizontalAlignment('right')
      .setBackground('#f0fdf4');
    reportSheet.setRowHeight(currentRow, 35);
    currentRow++;
    
    // Blank row
    currentRow++;
    
    // DEDUCTIONS SECTION - WITH DEDUCTIBILITY
    reportSheet.getRange(currentRow, 1, 1, 4).merge()
      .setValue('💳 DEDUCTIBLE EXPENSES BY CATEGORY')
      .setBackground(expenseRed)
      .setFontColor('#ffffff')
      .setFontWeight('bold')
      .setFontSize(14)
      .setHorizontalAlignment('center');
    reportSheet.setRowHeight(currentRow, 35);
    currentRow++;
    
    // Column Headers
    reportSheet.getRange(currentRow, 1).setValue('Category').setFontWeight('bold').setBackground('#fef2f2');
    reportSheet.getRange(currentRow, 2).setValue('Total Spent').setFontWeight('bold').setBackground('#fef2f2').setHorizontalAlignment('center');
    reportSheet.getRange(currentRow, 3).setValue('Deduct %').setFontWeight('bold').setBackground('#fef2f2').setHorizontalAlignment('center');
    reportSheet.getRange(currentRow, 4).setValue('Deductible').setFontWeight('bold').setBackground('#fef2f2').setHorizontalAlignment('center');
    reportSheet.setRowHeight(currentRow, 25);
    currentRow++;
    
    // Category breakdown WITH DEDUCTIBILITY
    let totalDeductions = 0;
    let totalSpent = 0;
    
    if (taxData.expenses && taxData.expenses.length > 0) {
      taxData.expenses.forEach(item => {
        reportSheet.getRange(currentRow, 1).setValue(item.category);
        
        reportSheet.getRange(currentRow, 2)
          .setValue(item.totalSpent)
          .setNumberFormat('$#,##0.00')
          .setHorizontalAlignment('right');
        
        reportSheet.getRange(currentRow, 3)
          .setValue(item.deductibilityPercent / 100)
          .setNumberFormat('0%')
          .setHorizontalAlignment('center');
        
        reportSheet.getRange(currentRow, 4)
          .setValue(item.deductibleAmount)
          .setNumberFormat('$#,##0.00')
          .setHorizontalAlignment('right')
          .setFontWeight('bold');
        
        totalSpent += item.totalSpent;
        totalDeductions += item.deductibleAmount;
        currentRow++;
      });
    }
    
    // Total deductions row
    reportSheet.getRange(currentRow, 1).setValue('TOTAL').setFontWeight('bold').setBackground('#fef2f2');
    
    reportSheet.getRange(currentRow, 2)
      .setValue(totalSpent)
      .setNumberFormat('$#,##0.00')
      .setFontWeight('bold')
      .setBackground('#fef2f2')
      .setHorizontalAlignment('right');
    
    reportSheet.getRange(currentRow, 3).setBackground('#fef2f2');
    
    reportSheet.getRange(currentRow, 4)
      .setValue(totalDeductions)
      .setNumberFormat('$#,##0.00')
      .setFontWeight('bold')
      .setFontSize(14)
      .setHorizontalAlignment('right')
      .setBackground('#fef2f2');
    reportSheet.setRowHeight(currentRow, 35);
    currentRow++;
    
    // Blank row
    currentRow++;
    
    // TAX CALCULATION SECTION
    reportSheet.getRange(currentRow, 1, 1, 4).merge()
      .setValue('📊 ESTIMATED TAX LIABILITY')
      .setBackground(warningYellow)
      .setFontColor('#ffffff')
      .setFontWeight('bold')
      .setFontSize(14)
      .setHorizontalAlignment('center');
    reportSheet.setRowHeight(currentRow, 35);
    currentRow++;
    
    const netIncome = taxData.totalIncome - totalDeductions;
    const selfEmploymentTax = netIncome * 0.153; // 15.3%
    const incomeTax = netIncome * (taxBracket / 100);
    const totalTax = selfEmploymentTax + incomeTax;
    const quarterlyPayment = totalTax / 4;
    
    // Net Income
    reportSheet.getRange(currentRow, 1, 1, 3).merge()
      .setValue('Net Income (Revenue - Deductions)')
      .setBackground('#fffbeb');
    
    reportSheet.getRange(currentRow, 4)
      .setValue(netIncome)
      .setNumberFormat('$#,##0.00')
      .setHorizontalAlignment('right')
      .setBackground('#fffbeb');
    currentRow++;
    
    // Self-Employment Tax
    reportSheet.getRange(currentRow, 1, 1, 3).merge()
      .setValue('Self-Employment Tax (15.3%)')
      .setBackground('#fffbeb');
    
    reportSheet.getRange(currentRow, 4)
      .setValue(selfEmploymentTax)
      .setNumberFormat('$#,##0.00')
      .setHorizontalAlignment('right')
      .setBackground('#fffbeb');
    currentRow++;
    
    // Income Tax
    reportSheet.getRange(currentRow, 1, 1, 3).merge()
      .setValue('Estimated Income Tax (' + taxBracket + '%)')
      .setBackground('#fffbeb');
    
    reportSheet.getRange(currentRow, 4)
      .setValue(incomeTax)
      .setNumberFormat('$#,##0.00')
      .setHorizontalAlignment('right')
      .setBackground('#fffbeb');
    currentRow++;
    
    // Total Tax
    reportSheet.getRange(currentRow, 1, 1, 3).merge()
      .setValue('TOTAL ESTIMATED TAX')
      .setFontWeight('bold')
      .setFontSize(13)
      .setBackground('#fef3c7');
    
    reportSheet.getRange(currentRow, 4)
      .setValue(totalTax)
      .setNumberFormat('$#,##0.00')
      .setFontWeight('bold')
      .setFontSize(16)
      .setHorizontalAlignment('right')
      .setBackground('#fef3c7');
    reportSheet.setRowHeight(currentRow, 40);
    currentRow++;
    
    // Blank row
    currentRow++;
    
    // QUARTERLY PAYMENT SECTION - WITH PROPER LOGIC
    reportSheet.getRange(currentRow, 1, 1, 4).merge()
      .setValue('💡 QUARTERLY PAYMENT CALCULATOR')
      .setBackground(brandTeal)
      .setFontColor('#ffffff')
      .setFontWeight('bold')
      .setFontSize(14)
      .setHorizontalAlignment('center');
    reportSheet.setRowHeight(currentRow, 35);
    currentRow++;
    
    // Calculate days in period to determine if this is annual or partial
    const daysInPeriod = Math.round((end - start) / (1000 * 60 * 60 * 24));
    const isAnnualEstimate = daysInPeriod >= 300; // Roughly a full year
    
    if (isAnnualEstimate) {
      // This is a full year estimate - show quarterly payments
      reportSheet.getRange(currentRow, 1, 1, 3).merge()
        .setValue('Quarterly Payment (Total Tax ÷ 4)')
        .setFontStyle('italic')
        .setBackground('#ecfdf5');
      
      reportSheet.getRange(currentRow, 4)
        .setValue(quarterlyPayment)
        .setNumberFormat('$#,##0.00')
        .setFontWeight('bold')
        .setFontSize(16)
        .setHorizontalAlignment('right')
        .setBackground('#ecfdf5');
      reportSheet.setRowHeight(currentRow, 35);
      currentRow++;
      
      // Add explanation
      reportSheet.getRange(currentRow, 1, 1, 4).merge()
        .setValue('💡 For quarterly estimated taxes, pay this SAME amount 4 times per year')
        .setFontSize(10)
        .setFontStyle('italic')
        .setWrap(true)
        .setHorizontalAlignment('center')
        .setBackground('#f0fdf4');
      reportSheet.setRowHeight(currentRow, 40);
      currentRow++;
      
    } else {
      // This is a partial period - show different guidance
      reportSheet.getRange(currentRow, 1, 1, 4).merge()
        .setValue('⚠️ This is a partial period (' + Math.round(daysInPeriod) + ' days)')
        .setFontSize(11)
        .setFontWeight('bold')
        .setHorizontalAlignment('center')
        .setBackground('#fef3c7');
      currentRow++;
      
      reportSheet.getRange(currentRow, 1, 1, 4).merge()
        .setValue(
          'For quarterly estimated taxes, run this report for the FULL YEAR to get accurate quarterly payments.\n\n' +
          'Quarterly payments are based on your estimated ANNUAL income, not individual quarter income.'
        )
        .setFontSize(10)
        .setFontStyle('italic')
        .setWrap(true)
        .setHorizontalAlignment('center')
        .setVerticalAlignment('top')
        .setBackground('#fffbeb');
      reportSheet.setRowHeight(currentRow, 60);
      currentRow++;
      
      // Still show what the payment would be if annualized
      reportSheet.getRange(currentRow, 1, 1, 3).merge()
        .setValue('If this pace continues all year, quarterly payment would be:')
        .setFontSize(10)
        .setBackground('#ecfdf5');
      
      // Annualize the tax (multiply by periods in year)
      const periodsInYear = 365 / daysInPeriod;
      const annualizedTax = totalTax * periodsInYear;
      const annualizedQuarterly = annualizedTax / 4;
      
      reportSheet.getRange(currentRow, 4)
        .setValue(annualizedQuarterly)
        .setNumberFormat('$#,##0.00')
        .setFontWeight('bold')
        .setFontSize(14)
        .setHorizontalAlignment('right')
        .setBackground('#ecfdf5');
      reportSheet.setRowHeight(currentRow, 35);
      currentRow++;
    }
    
    // Blank row
    currentRow++;
    
    // Due dates reminder
    reportSheet.getRange(currentRow, 1, 1, 4).merge()
      .setValue('📅 2025 QUARTERLY TAX PAYMENT DUE DATES')
      .setBackground('#f3f4f6')
      .setFontWeight('bold')
      .setFontSize(13)
      .setHorizontalAlignment('center');
    currentRow++;
    
    reportSheet.getRange(currentRow, 1, 1, 4).merge()
      .setValue('Pay the SAME quarterly amount by each of these dates:')
      .setFontSize(10)
      .setFontStyle('italic')
      .setHorizontalAlignment('center')
      .setBackground('#f9fafb');
    currentRow++;
    
    const dueDates = [
      'Q1 Payment: April 15, 2025',
      'Q2 Payment: June 16, 2025',
      'Q3 Payment: September 15, 2025',
      'Q4 Payment: January 15, 2026'
    ];
    
    dueDates.forEach(dueDate => {
      reportSheet.getRange(currentRow, 1, 1, 4).merge()
        .setValue(dueDate)
        .setFontSize(11)
        .setHorizontalAlignment('center')
        .setBackground('#f9fafb');
      currentRow++;
    });
    
    // Blank row
    currentRow++;
    
    // Final disclaimer - ENHANCED
    reportSheet.getRange(currentRow, 1, 1, 4).merge()
      .setValue(
        '⚠️ IMPORTANT TAX INFORMATION\n\n' +
        'DEDUCTIBILITY:\n' +
        '• Deductibility percentages are pulled from your Categories sheet\n' +
        '• Business Meals: Typically 50% deductible (IRS standard)\n' +
        '• Most business expenses: 100% deductible\n' +
        '• Adjust deductibility % in Categories sheet for your specific situation\n\n' +
        'QUARTERLY ESTIMATED TAXES:\n' +
        '• Based on your estimated ANNUAL income\n' +
        '• You pay the SAME amount each quarter (not based on that quarter\'s actual income)\n' +
        '• Run this report for the full year to get accurate quarterly payments\n\n' +
        'DISCLAIMER:\n' +
        'This is an estimate for planning purposes only. Actual tax liability may vary based on:\n' +
        '• Additional income sources • Tax credits and deductions • State and local taxes\n' +
        '• Changes in tax law • Your specific tax situation\n\n' +
        'Always consult a licensed CPA or tax professional for official tax advice.'
      )
      .setFontSize(10)
      .setFontStyle('italic')
      .setHorizontalAlignment('center')
      .setVerticalAlignment('top')
      .setWrap(true)
      .setBackground('#fef3c7')
      .setBorder(true, true, true, true, false, false, '#f59e0b', SpreadsheetApp.BorderStyle.SOLID_MEDIUM);
    reportSheet.setRowHeight(currentRow, 230);
    currentRow++;
    
    // Format columns
    reportSheet.setColumnWidth(1, 220);
    reportSheet.setColumnWidth(2, 120);
    reportSheet.setColumnWidth(3, 80);
    reportSheet.setColumnWidth(4, 120);
    
    // Activate the new sheet
    ss.setActiveSheet(reportSheet);
    
    // ✅ Position in Reports section
    positionReportSheet(reportSheet);
    
    SpreadsheetApp.getActiveSpreadsheet().toast('✅ Tax summary generated with deductibility!', 'Success', 3);
    
    logInfo('generateTaxSummaryReport', 'Tax summary generated', { startDate, endDate, taxBracket });
    
    return { success: true };
    
  } catch (error) {
    logError('generateTaxSummaryReport', 'Failed to generate report', error.message);
    return { success: false, error: error.message };
  }
}

/**
 * Gets tax data for the specified date range WITH DEDUCTIBILITY
 */
function getTaxData(startDate, endDate) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    
    // Parse dates correctly - start of day to end of day for comparisons
    const startParts = startDate.split('-');
    const endParts = endDate.split('-');
    
    const start = new Date(
      parseInt(startParts[0]), 
      parseInt(startParts[1]) - 1, 
      parseInt(startParts[2]),
      0, 0, 0
    );
    
    const end = new Date(
      parseInt(endParts[0]), 
      parseInt(endParts[1]) - 1, 
      parseInt(endParts[2]),
      23, 59, 59
    );
    
    const result = {
      totalIncome: 0,
      expenses: []
    };
    
    // Get deductibility percentages from Categories sheet
    const deductibilityMap = getDeductibilityPercentages();
    
    // Get Income
    const incomeSheet = ss.getSheetByName('Income');
    if (incomeSheet) {
      const incomeData = incomeSheet.getDataRange().getValues();
      if (incomeData.length > 1) {
        const headers = incomeData[0];
        const dateCol = headers.indexOf('Date');
        const amountCol = headers.indexOf('Amount');
        
        if (dateCol !== -1 && amountCol !== -1) {
          for (let i = 1; i < incomeData.length; i++) {
            const row = incomeData[i];
            if (!row[dateCol]) continue;
            
            const rowDate = new Date(row[dateCol]);
            const amount = parseFloat(row[amountCol]) || 0;
            
            if (rowDate >= start && rowDate <= end && amount > 0) {
              result.totalIncome += amount;
            }
          }
        }
      }
    }
    
    // Get Expenses by Category WITH DEDUCTIBILITY
    const expenseSheet = ss.getSheetByName('Expenses');
    if (expenseSheet) {
      const expenseData = expenseSheet.getDataRange().getValues();
      if (expenseData.length > 1) {
        const headers = expenseData[0];
        const dateCol = headers.indexOf('Date');
        const categoryCol = headers.indexOf('Category');
        const amountCol = headers.indexOf('Amount');
        
        if (dateCol !== -1 && categoryCol !== -1 && amountCol !== -1) {
          const categoryTotals = {};
          
          for (let i = 1; i < expenseData.length; i++) {
            const row = expenseData[i];
            if (!row[dateCol]) continue;
            
            const rowDate = new Date(row[dateCol]);
            const category = row[categoryCol] || 'Uncategorized';
            const amount = parseFloat(row[amountCol]) || 0;
            
            if (rowDate >= start && rowDate <= end && amount > 0) {
              if (!categoryTotals[category]) {
                categoryTotals[category] = {
                  totalSpent: 0,
                  deductibleAmount: 0
                };
              }
              
              // Get deductibility percentage for this category (default 100%)
              const deductPercent = deductibilityMap[category] || 100;
              const deductibleAmount = amount * (deductPercent / 100);
              
              categoryTotals[category].totalSpent += amount;
              categoryTotals[category].deductibleAmount += deductibleAmount;
            }
          }
          
          // Convert to array and sort by deductible amount (highest first)
          for (const category in categoryTotals) {
            const deductPercent = deductibilityMap[category] || 100;
            
            result.expenses.push({
              category: category,
              totalSpent: categoryTotals[category].totalSpent,
              deductibleAmount: categoryTotals[category].deductibleAmount,
              deductibilityPercent: deductPercent
            });
          }
          
          result.expenses.sort((a, b) => b.deductibleAmount - a.deductibleAmount);
        }
      }
    }
    
    logInfo('getTaxData', 'Tax data retrieved with deductibility', { 
      income: result.totalIncome,
      expenseCategories: result.expenses.length
    });
    
    return result;
    
  } catch (error) {
    logError('getTaxData', 'Failed to get tax data', error.message);
    return { totalIncome: 0, expenses: [] };
  }
}

/**
 * Gets deductibility percentages from Categories sheet
 */
function getDeductibilityPercentages() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const categoriesSheet = ss.getSheetByName('Categories');
    
    if (!categoriesSheet) {
      return {};
    }
    
    const deductibilityMap = {};
    
    // Read categories (C) and deductibility % (D)
    const data = categoriesSheet.getRange('C3:D20').getValues();
    
    data.forEach(row => {
      const category = row[0];
      const deductPercent = parseFloat(row[1]) || 100; // Default 100% if not set
      
      if (category && category !== '') {
        deductibilityMap[category] = deductPercent;
      }
    });
    
    logDebug('getDeductibilityPercentages', 'Loaded deductibility map', { count: Object.keys(deductibilityMap).length });
    
    return deductibilityMap;
    
  } catch (error) {
    logError('getDeductibilityPercentages', 'Failed to get deductibility', error.message);
    return {};
  }
}
/**
 * Helper function to delete existing report sheet if it exists
 */
function deleteSheetIfExists(sheetName) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const existingSheet = ss.getSheetByName(sheetName);
    
    if (existingSheet) {
      ss.deleteSheet(existingSheet);
      logDebug('deleteSheetIfExists', 'Deleted existing sheet', { sheetName });
      return true;
    }
    return false;
  } catch (error) {
    logError('deleteSheetIfExists', 'Error deleting sheet', error.message);
    return false;
  }
}
/**
 * Positions a report sheet at the END of the Reports section (right before →ARCHIVES)
 */
function positionReportSheet(reportSheet) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    
    // Set tab color first
    reportSheet.setTabColor('#a78bfa');
    
    // Find current positions AFTER the new sheet was created
    const allSheets = ss.getSheets();
    
    let reportSeparatorPosition = -1;
    let archiveSeparatorPosition = -1;
    let currentReportPosition = -1;
    
    for (let i = 0; i < allSheets.length; i++) {
      const sheet = allSheets[i];
      const sheetName = sheet.getName();
      
      if (sheetName === '→ REPORTS') {
        reportSeparatorPosition = i + 1; // Convert to 1-indexed immediately
      } else if (sheetName === '→ ARCHIVES') {
        archiveSeparatorPosition = i + 1; // Convert to 1-indexed immediately
      } else if (sheet.getSheetId() === reportSheet.getSheetId()) {
        currentReportPosition = i + 1; // Where the new report currently is (1-indexed)
      }
    }
    
    // If no Reports separator exists, we're done
    if (reportSeparatorPosition === -1) {
      return;
    }
    
    // ✅ Calculate target position
    let targetPosition;
    
    if (archiveSeparatorPosition === -1) {
      // No archives - place at the end
      targetPosition = allSheets.length;
    } else {
      // ✅ KEY FIX: Check if the new report is currently BEFORE or AFTER archives
      if (currentReportPosition < archiveSeparatorPosition) {
        // Report is before archives - move to position right before archives
        targetPosition = archiveSeparatorPosition - 1;
      } else {
        // Report is after archives - need to move it before
        // When we move it, archives will shift, so target is archives' current position
        targetPosition = archiveSeparatorPosition;
      }
    }
    
    // Only move if we're not already in the right position
    if (currentReportPosition !== targetPosition) {
      ss.setActiveSheet(reportSheet);
      ss.moveActiveSheet(targetPosition);
    }
    
    // Keep the report sheet active so user sees it
    ss.setActiveSheet(reportSheet);
    
    logDebug('positionReportSheet', 'Report positioned', { 
      reportSeparatorPosition: reportSeparatorPosition,
      archiveSeparatorPosition: archiveSeparatorPosition,
      currentReportPosition: currentReportPosition,
      targetPosition: targetPosition,
      reportName: reportSheet.getName()
    });
    
  } catch (error) {
    logError('positionReportSheet', 'Failed to position report', error.message);
    try {
      reportSheet.setTabColor('#a78bfa');
    } catch (e) {
      // Ignore
    }
  }
}