/**
 * ═══════════════════════════════════════════════════════════════════
 * MONTHLY SUMMARY - Auto-Generated Monthly Totals Hub
 * ═══════════════════════════════════════════════════════════════════
 */

/**
 * Creates/recreates the Monthly Summary sheet structure
 */
function createMonthlySummarySheet(ss) {
  const sheetName = 'Monthly Summary';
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
  sheet.getRange('A1:G1').merge()
    .setValue('📊 MONTHLY SUMMARY')
    .setBackground(brandTeal)
    .setFontColor('#ffffff')
    .setFontSize(18)
    .setFontWeight('bold')
    .setHorizontalAlignment('center')
    .setVerticalAlignment('middle');
  sheet.setRowHeight(1, 50);
  
  // Instructions
  sheet.getRange('A2:G2').merge()
    .setValue('Auto-generated monthly totals. Use 💰 Tracker menu > Refresh Monthly Summary to update.')
    .setFontSize(11)
    .setFontStyle('italic')
    .setHorizontalAlignment('center')
    .setFontColor('#6b7280')
    .setBackground('#f9fafb');
  sheet.setRowHeight(2, 35);
  
  // Info box
  sheet.getRange('A3:G3').merge()
    .setValue('💡 This sheet is the hub for Budget tracking, Year Archives, and historical analysis')
    .setBackground('#dbeafe')
    .setFontSize(10)
    .setFontStyle('italic')
    .setFontColor('#1e40af')
    .setHorizontalAlignment('center');
  sheet.setRowHeight(3, 25);
  
  sheet.setRowHeight(4, 10); // Blank row
  
  // Column Headers
  const headers = [
    ['Month', 'Year', 'Total Income', 'Total Expenses', 'Net Profit', 'Transactions', 'Status']
  ];
  
  sheet.getRange('A5:G5').setValues(headers)
    .setBackground('#374151')
    .setFontColor('#ffffff')
    .setFontWeight('bold')
    .setHorizontalAlignment('center')
    .setVerticalAlignment('middle')
    .setFontSize(12);
  sheet.setRowHeight(5, 35);
  
  // Column widths
  sheet.setColumnWidth(1, 120); // Month
  sheet.setColumnWidth(2, 80);  // Year
  sheet.setColumnWidth(3, 140); // Total Income
  sheet.setColumnWidth(4, 140); // Total Expenses
  sheet.setColumnWidth(5, 140); // Net Profit
  sheet.setColumnWidth(6, 100); // Transactions
  sheet.setColumnWidth(7, 120); // Status
  
  // Freeze header rows
  sheet.setFrozenRows(5);
  
  // Initial message
  sheet.getRange('A6:G6').merge()
    .setValue('Click 💰 Tracker menu > Refresh Monthly Summary to populate data')
    .setFontStyle('italic')
    .setFontColor('#6b7280')
    .setHorizontalAlignment('center')
    .setVerticalAlignment('middle');
  sheet.setRowHeight(6, 40);
  
  logInfo('createMonthlySummarySheet', 'Monthly Summary sheet created');
}

/**
 * Refreshes Monthly Summary with current data from Income/Expenses sheets
 */
function refreshMonthlySummary() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const summarySheet = ss.getSheetByName('Monthly Summary');
    const incomeSheet = ss.getSheetByName('Income');
    const expensesSheet = ss.getSheetByName('Expenses');
    
    if (!summarySheet) {
      SpreadsheetApp.getUi().alert('❌ Monthly Summary sheet not found. Please run setup.');
      return { success: false, error: 'Sheet not found' };
    }
    
    if (!incomeSheet || !expensesSheet) {
      SpreadsheetApp.getUi().alert('❌ Income or Expenses sheet not found.');
      return { success: false, error: 'Transaction sheets not found' };
    }
    
    // Clear existing data (keep headers)
    const lastRow = summarySheet.getLastRow();
    if (lastRow > 5) {
      summarySheet.getRange(6, 1, lastRow - 5, 7).clearContent();
      summarySheet.getRange(6, 1, lastRow - 5, 7).setBackground(null);
    }
    
    // Get all transactions
    const incomeData = incomeSheet.getRange('B2:F' + incomeSheet.getLastRow()).getValues();
    const expenseData = expensesSheet.getRange('B2:F' + expensesSheet.getLastRow()).getValues();
    
    // Group by month
    const monthlyData = {};
    
    // Process income
    incomeData.forEach(row => {
      const dateValue = row[0]; // Column B
      const amount = row[4]; // Column F
      
      if (dateValue && amount) {
        // ✅ Ensure it's a Date object
        const date = dateValue instanceof Date ? dateValue : new Date(dateValue);
        
        // Skip invalid dates
        if (isNaN(date.getTime())) {
          return;
        }
        
        const monthKey = getMonthKey(date);
        
        if (!monthlyData[monthKey]) {
          monthlyData[monthKey] = { 
            date: new Date(date.getFullYear(), date.getMonth(), 1),
            income: 0, 
            expenses: 0, 
            incomeCount: 0, 
            expenseCount: 0 
          };
        }
        monthlyData[monthKey].income += parseFloat(amount) || 0;
        monthlyData[monthKey].incomeCount++;
      }
    });
    
    // Process expenses
    expenseData.forEach(row => {
      const dateValue = row[0]; // Column B
      const amount = row[4]; // Column F
      
      if (dateValue && amount) {
        // ✅ Ensure it's a Date object
        const date = dateValue instanceof Date ? dateValue : new Date(dateValue);
        
        // Skip invalid dates
        if (isNaN(date.getTime())) {
          return;
        }
        
        const monthKey = getMonthKey(date);
        
        if (!monthlyData[monthKey]) {
          monthlyData[monthKey] = { 
            date: new Date(date.getFullYear(), date.getMonth(), 1),
            income: 0, 
            expenses: 0, 
            incomeCount: 0, 
            expenseCount: 0 
          };
        }
        monthlyData[monthKey].expenses += parseFloat(amount) || 0;
        monthlyData[monthKey].expenseCount++;
      }
    });
    
    // Sort by date (most recent first)
    const sortedMonths = Object.keys(monthlyData).sort((a, b) => {
      return monthlyData[b].date - monthlyData[a].date;
    });
    
    if (sortedMonths.length === 0) {
      summarySheet.getRange('A6:G6').merge()
        .setValue('No transactions found. Add income or expenses to see monthly summaries.')
        .setFontStyle('italic')
        .setFontColor('#6b7280')
        .setHorizontalAlignment('center');
      
      return { success: true, message: 'No transactions to summarize' };
    }
    
    // Write data
    let currentRow = 6;
    const brandTeal = '#4db8a8';
    
    sortedMonths.forEach(monthKey => {
      const data = monthlyData[monthKey];
      const netProfit = data.income - data.expenses;
      const totalTransactions = data.incomeCount + data.expenseCount;
      
      // Month name
      summarySheet.getRange(currentRow, 1)
        .setValue(Utilities.formatDate(data.date, Session.getScriptTimeZone(), 'MMMM yyyy'))
        .setFontWeight('bold')
        .setFontSize(11);
      
      // Year
      summarySheet.getRange(currentRow, 2)
        .setValue(data.date.getFullYear())
        .setHorizontalAlignment('center')
        .setFontSize(11);
      
      // Total Income
      summarySheet.getRange(currentRow, 3)
        .setValue(data.income)
        .setNumberFormat('$#,##0.00')
        .setBackground('#f0fdf4')
        .setHorizontalAlignment('right')
        .setFontSize(11);
      
      // Total Expenses
      summarySheet.getRange(currentRow, 4)
        .setValue(data.expenses)
        .setNumberFormat('$#,##0.00')
        .setBackground('#fef2f2')
        .setHorizontalAlignment('right')
        .setFontSize(11);
      
      // Net Profit
      summarySheet.getRange(currentRow, 5)
        .setValue(netProfit)
        .setNumberFormat('$#,##0.00')
        .setBackground(netProfit >= 0 ? '#ecfdf5' : '#fee2e2')
        .setFontColor(netProfit >= 0 ? '#065f46' : '#991b1b')
        .setFontWeight('bold')
        .setHorizontalAlignment('right')
        .setFontSize(11);
      
      // Transaction Count
      summarySheet.getRange(currentRow, 6)
        .setValue(totalTransactions)
        .setHorizontalAlignment('center')
        .setFontSize(11);
      
      // Status
      const status = netProfit >= 0 ? '✅ Profit' : '⚠️ Loss';
      summarySheet.getRange(currentRow, 7)
        .setValue(status)
        .setHorizontalAlignment('center')
        .setFontSize(10)
        .setFontWeight('bold');
      
      summarySheet.setRowHeight(currentRow, 30);
      currentRow++;
    });
    
    // Add borders
    summarySheet.getRange(6, 1, sortedMonths.length, 7)
      .setBorder(true, true, true, true, true, true, '#e5e7eb', SpreadsheetApp.BorderStyle.SOLID);
    
    SpreadsheetApp.flush();
    
    SpreadsheetApp.getActiveSpreadsheet().toast(
      `✅ Monthly Summary refreshed! ${sortedMonths.length} months found.`,
      'Success',
      3
    );
    
    logInfo('refreshMonthlySummary', 'Summary refreshed', { monthCount: sortedMonths.length });
    
    return { success: true, monthCount: sortedMonths.length };
    
  } catch (error) {
    logError('refreshMonthlySummary', 'Failed to refresh summary', error.message);
    SpreadsheetApp.getUi().alert('❌ Error refreshing monthly summary: ' + error.message);
    return { success: false, error: error.message };
  }
}

/**
 * Helper: Gets month key for grouping (YYYY-MM format)
 */
function getMonthKey(date) {
  // ✅ Date is already validated as Date object before calling this
  const year = date.getFullYear();
  const month = String(date.getMonth() + 1).padStart(2, '0');
  return `${year}-${month}`;
}

/**
 * Helper: Gets month key for grouping (YYYY-MM format)
 */
function getMonthKey(date) {
  const d = new Date(date);
  const year = d.getFullYear();
  const month = String(d.getMonth() + 1).padStart(2, '0');
  return `${year}-${month}`;
}

/**
 * Gets list of available months from Monthly Summary (for dropdowns)
 */
function getAvailableMonths() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const summarySheet = ss.getSheetByName('Monthly Summary');
    
    if (!summarySheet) {
      return { success: false, error: 'Monthly Summary not found' };
    }
    
    const lastRow = summarySheet.getLastRow();
    if (lastRow <= 5) {
      return { success: true, months: [] };
    }
    
    // Get month names from column A (starting at row 6)
    const monthData = summarySheet.getRange(6, 1, lastRow - 5, 2).getValues();
    const months = monthData
      .filter(row => row[0] && row[0] !== '')
      .map(row => ({
        display: row[0],  // "January 2025"
        year: row[1]      // 2025
      }));
    
    return { success: true, months: months };
    
  } catch (error) {
    logError('getAvailableMonths', 'Failed to get months', error.message);
    return { success: false, error: error.message };
  }
}