/**
 * ═══════════════════════════════════════════════════════════════════
 * YEAR SUMMARY - Annual Financial Overview
 * ═══════════════════════════════════════════════════════════════════
 */

/**
 * Creates/recreates the Year Summary sheet structure
 */
function createYearSummarySheet(ss) {
  const sheetName = 'Year Summary';
  let sheet = ss.getSheetByName(sheetName);
  
  if (sheet) {
    sheet.clear();
  } else {
    sheet = ss.insertSheet(sheetName);
  }
  
  // Brand colors
  const brandTeal = '#4db8a8';
  const brandOrange = '#f7941d';
  
  // Header Section
  sheet.getRange('A1:H1').merge()
    .setValue('📅 YEAR SUMMARY')
    .setBackground(brandTeal)
    .setFontColor('#ffffff')
    .setFontSize(18)
    .setFontWeight('bold')
    .setHorizontalAlignment('center')
    .setVerticalAlignment('middle');
  sheet.setRowHeight(1, 50);
  
  // Instructions
  sheet.getRange('A2:H2').merge()
    .setValue('Annual financial overview. Use 💰 Tracker menu > Refresh Year Summary to update.')
    .setFontSize(11)
    .setFontStyle('italic')
    .setHorizontalAlignment('center')
    .setFontColor('#6b7280')
    .setBackground('#f9fafb');
  sheet.setRowHeight(2, 35);
  
  // Info box
  sheet.getRange('A3:H3').merge()
    .setValue('💡 Archive old years to improve performance while keeping historical data accessible')
    .setBackground('#dbeafe')
    .setFontSize(10)
    .setFontStyle('italic')
    .setFontColor('#1e40af')
    .setHorizontalAlignment('center');
  sheet.setRowHeight(3, 25);
  
  sheet.setRowHeight(4, 10); // Blank row
  
  // Column Headers
  const headers = [
    ['Year', 'Total Income', 'Total Expenses', 'Net Profit', 'Transactions', 'Status', 'Archived', 'Actions']
  ];
  
  sheet.getRange('A5:H5').setValues(headers)
    .setBackground('#374151')
    .setFontColor('#ffffff')
    .setFontWeight('bold')
    .setHorizontalAlignment('center')
    .setVerticalAlignment('middle')
    .setFontSize(12);
  sheet.setRowHeight(5, 35);
  
  // Column widths
  sheet.setColumnWidth(1, 80);  // Year
  sheet.setColumnWidth(2, 140); // Total Income
  sheet.setColumnWidth(3, 140); // Total Expenses
  sheet.setColumnWidth(4, 140); // Net Profit
  sheet.setColumnWidth(5, 100); // Transactions
  sheet.setColumnWidth(6, 100); // Status
  sheet.setColumnWidth(7, 100); // Archived
  sheet.setColumnWidth(8, 120); // Actions
  
  // Freeze header rows
  sheet.setFrozenRows(5);
  
  // Initial message
  sheet.getRange('A6:H6').merge()
    .setValue('Click 💰 Tracker menu > Refresh Year Summary to populate data')
    .setFontStyle('italic')
    .setFontColor('#6b7280')
    .setHorizontalAlignment('center')
    .setVerticalAlignment('middle');
  sheet.setRowHeight(6, 40);
  
  logInfo('createYearSummarySheet', 'Year Summary sheet created');
}

/**
 * Refreshes Year Summary with current data
 */
function refreshYearSummary() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const summarySheet = ss.getSheetByName('Year Summary');
    const incomeSheet = ss.getSheetByName('Income');
    const expensesSheet = ss.getSheetByName('Expenses');
    
    if (!summarySheet) {
      SpreadsheetApp.getUi().alert('❌ Year Summary sheet not found. Please run setup.');
      return { success: false, error: 'Sheet not found' };
    }
    
    if (!incomeSheet || !expensesSheet) {
      SpreadsheetApp.getUi().alert('❌ Income or Expenses sheet not found.');
      return { success: false, error: 'Transaction sheets not found' };
    }
    
    // Clear existing data (keep headers)
    const lastRow = summarySheet.getLastRow();
    if (lastRow > 5) {
      summarySheet.getRange(6, 1, lastRow - 5, 8).clearContent();
      summarySheet.getRange(6, 1, lastRow - 5, 8).setBackground(null);
    }
    
    // Get all transactions
    const incomeData = incomeSheet.getRange('B2:F' + Math.max(incomeSheet.getLastRow(), 2)).getValues();
    const expenseData = expensesSheet.getRange('B2:F' + Math.max(expensesSheet.getLastRow(), 2)).getValues();
    
    // Group by year
    const yearlyData = {};
    
    // Process income
    incomeData.forEach(row => {
      const dateValue = row[0]; // Column B
      const amount = row[4]; // Column F
      
      if (dateValue && amount) {
        const date = dateValue instanceof Date ? dateValue : new Date(dateValue);
        
        if (isNaN(date.getTime())) {
          return;
        }
        
        const year = date.getFullYear();
        
        if (!yearlyData[year]) {
          yearlyData[year] = { 
            income: 0, 
            expenses: 0, 
            incomeCount: 0, 
            expenseCount: 0,
            archived: false
          };
        }
        yearlyData[year].income += parseFloat(amount) || 0;
        yearlyData[year].incomeCount++;
      }
    });
    
    // Process expenses
    expenseData.forEach(row => {
      const dateValue = row[0]; // Column B
      const amount = row[4]; // Column F
      
      if (dateValue && amount) {
        const date = dateValue instanceof Date ? dateValue : new Date(dateValue);
        
        if (isNaN(date.getTime())) {
          return;
        }
        
        const year = date.getFullYear();
        
        if (!yearlyData[year]) {
          yearlyData[year] = { 
            income: 0, 
            expenses: 0, 
            incomeCount: 0, 
            expenseCount: 0,
            archived: false
          };
        }
        yearlyData[year].expenses += parseFloat(amount) || 0;
        yearlyData[year].expenseCount++;
      }
    });
    
    // Check which years are archived
    const allSheets = ss.getSheets();
    allSheets.forEach(sheet => {
      const sheetName = sheet.getName();
      const match = sheetName.match(/^(\d{4}) Archive$/);
      if (match) {
        const year = parseInt(match[1]);
        if (yearlyData[year]) {
          yearlyData[year].archived = true;
        }
      }
    });
    
    // Sort by year (most recent first)
    const sortedYears = Object.keys(yearlyData).sort((a, b) => b - a);
    
    if (sortedYears.length === 0) {
      summarySheet.getRange('A6:H6').merge()
        .setValue('No transactions found. Add income or expenses to see yearly summaries.')
        .setFontStyle('italic')
        .setFontColor('#6b7280')
        .setHorizontalAlignment('center');
      
      return { success: true, message: 'No transactions to summarize' };
    }
    
    // Write data
    let currentRow = 6;
    const brandTeal = '#4db8a8';
    
    sortedYears.forEach(year => {
      const data = yearlyData[year];
      const netProfit = data.income - data.expenses;
      const totalTransactions = data.incomeCount + data.expenseCount;
      
      // Year
      summarySheet.getRange(currentRow, 1)
        .setValue(year)
        .setFontWeight('bold')
        .setFontSize(12)
        .setHorizontalAlignment('center');
      
      // Total Income
      summarySheet.getRange(currentRow, 2)
        .setValue(data.income)
        .setNumberFormat('$#,##0.00')
        .setBackground('#f0fdf4')
        .setHorizontalAlignment('right')
        .setFontSize(11);
      
      // Total Expenses
      summarySheet.getRange(currentRow, 3)
        .setValue(data.expenses)
        .setNumberFormat('$#,##0.00')
        .setBackground('#fef2f2')
        .setHorizontalAlignment('right')
        .setFontSize(11);
      
      // Net Profit
      summarySheet.getRange(currentRow, 4)
        .setValue(netProfit)
        .setNumberFormat('$#,##0.00')
        .setBackground(netProfit >= 0 ? '#ecfdf5' : '#fee2e2')
        .setFontColor(netProfit >= 0 ? '#065f46' : '#991b1b')
        .setFontWeight('bold')
        .setHorizontalAlignment('right')
        .setFontSize(11);
      
      // Transaction Count
      summarySheet.getRange(currentRow, 5)
        .setValue(totalTransactions)
        .setHorizontalAlignment('center')
        .setFontSize(11);
      
      // Status
      const status = netProfit >= 0 ? '✅ Profit' : '⚠️ Loss';
      summarySheet.getRange(currentRow, 6)
        .setValue(status)
        .setHorizontalAlignment('center')
        .setFontSize(10)
        .setFontWeight('bold');
      
      // Archived Status
      summarySheet.getRange(currentRow, 7)
        .setValue(data.archived ? '📦 Yes' : '📂 No')
        .setHorizontalAlignment('center')
        .setFontSize(10)
        .setBackground(data.archived ? '#f3f4f6' : '#ffffff');
      
      // Actions (placeholder for future archive buttons)
      summarySheet.getRange(currentRow, 8)
        .setValue(data.archived ? 'View Archive' : 'Archive Year')
        .setHorizontalAlignment('center')
        .setFontSize(9)
        .setFontStyle('italic')
        .setFontColor('#6b7280');
      
      summarySheet.setRowHeight(currentRow, 30);
      currentRow++;
    });
    
    // Add borders
    summarySheet.getRange(6, 1, sortedYears.length, 8)
      .setBorder(true, true, true, true, true, true, '#e5e7eb', SpreadsheetApp.BorderStyle.SOLID);
    
    SpreadsheetApp.flush();
    
    SpreadsheetApp.getActiveSpreadsheet().toast(
      `✅ Year Summary refreshed! ${sortedYears.length} years found.`,
      'Success',
      3
    );
    
    logInfo('refreshYearSummary', 'Summary refreshed', { yearCount: sortedYears.length });
    
    return { success: true, yearCount: sortedYears.length };
    
  } catch (error) {
    logError('refreshYearSummary', 'Failed to refresh summary', error.message);
    SpreadsheetApp.getUi().alert('❌ Error refreshing year summary: ' + error.message);
    return { success: false, error: error.message };
  }
}

/**
 * Gets list of available years (for dropdowns, reports, etc.)
 */
function getAvailableYears() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const summarySheet = ss.getSheetByName('Year Summary');
    
    if (!summarySheet) {
      return { success: false, error: 'Year Summary not found' };
    }
    
    const lastRow = summarySheet.getLastRow();
    if (lastRow <= 5) {
      return { success: true, years: [] };
    }
    
    // Get years from column A (starting at row 6)
    const yearData = summarySheet.getRange(6, 1, lastRow - 5, 1).getValues();
    const years = yearData
      .filter(row => row[0] && row[0] !== '')
      .map(row => parseInt(row[0]))
      .filter(year => !isNaN(year));
    
    return { success: true, years: years };
    
  } catch (error) {
    logError('getAvailableYears', 'Failed to get years', error.message);
    return { success: false, error: error.message };
  }
}