/**
 * ═══════════════════════════════════════════════════════════════════
 * ARCHIVE MANAGER - Move old years to archive sheets
 * ═══════════════════════════════════════════════════════════════════
 */

/**
 * Shows the archive year dialog
 */
function showArchiveYearDialog() {
  const html = HtmlService.createHtmlOutputFromFile('ArchiveYear')
    .setWidth(450)
    .setHeight(400);
  SpreadsheetApp.getUi().showModalDialog(html, '📦 Archive Year');
  logDebug('showArchiveYearDialog', 'Archive dialog opened');
}

/**
 * Gets list of years that can be archived (not current year, not already archived)
 */
function getArchivableYears() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const currentYear = new Date().getFullYear();
    
    // Get all years from Year Summary
    const yearResult = getAvailableYears();
    if (!yearResult.success) {
      return { success: false, error: yearResult.error };
    }
    
    // Get list of already archived years
    const archivedYears = [];
    const allSheets = ss.getSheets();
    allSheets.forEach(sheet => {
      const sheetName = sheet.getName();
      const match = sheetName.match(/^(\d{4}) Archive$/);
      if (match) {
        archivedYears.push(parseInt(match[1]));
      }
    });
    
    // Filter to only years that can be archived (not current year, not already archived)
    const archivableYears = yearResult.years.filter(year => {
      return year !== currentYear && !archivedYears.includes(year);
    });
    
    return { 
      success: true, 
      years: archivableYears.sort((a, b) => b - a) // Most recent first
    };
    
  } catch (error) {
    logError('getArchivableYears', 'Failed to get archivable years', error.message);
    return { success: false, error: error.message };
  }
}

/**
 * Archives a specific year's transactions to a separate sheet
 */
function archiveYear(year) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const currentYear = new Date().getFullYear();
    
    // Safety check: Don't archive current year
    if (year === currentYear) {
      return { 
        success: false, 
        error: `Cannot archive ${year} - it's the current year! Archive past years only.` 
      };
    }
    
    // Check if already archived
    const archiveSheetName = year + ' Archive';
    if (ss.getSheetByName(archiveSheetName)) {
      return { 
        success: false, 
        error: `${year} is already archived!` 
      };
    }
    
    const incomeSheet = ss.getSheetByName('Income');
    const expensesSheet = ss.getSheetByName('Expenses');
    
    if (!incomeSheet || !expensesSheet) {
      return { success: false, error: 'Income or Expenses sheet not found' };
    }
    
    // Get all transactions for this year
    const incomeData = incomeSheet.getDataRange().getValues();
    const expenseData = expensesSheet.getDataRange().getValues();
    
    // Filter transactions from the year to archive
    const incomeHeaders = incomeData[0];
    const expenseHeaders = expenseData[0];
    
    const dateColIncome = incomeHeaders.indexOf('Date');
    const dateColExpense = expenseHeaders.indexOf('Date');
    
    const incomeToArchive = [incomeHeaders]; // Start with headers
    const expensesToArchive = [expenseHeaders];
    
    let incomeCount = 0;
    let expenseCount = 0;
    
    // Collect income transactions
    const incomeRowsToDelete = [];
    for (let i = 1; i < incomeData.length; i++) {
      const date = incomeData[i][dateColIncome];
      if (date && date instanceof Date) {
        if (date.getFullYear() === year) {
          incomeToArchive.push(incomeData[i]);
          incomeRowsToDelete.push(i + 1); // +1 because sheet rows are 1-indexed
          incomeCount++;
        }
      }
    }
    
    // Collect expense transactions
    const expenseRowsToDelete = [];
    for (let i = 1; i < expenseData.length; i++) {
      const date = expenseData[i][dateColExpense];
      if (date && date instanceof Date) {
        if (date.getFullYear() === year) {
          expensesToArchive.push(expenseData[i]);
          expenseRowsToDelete.push(i + 1);
          expenseCount++;
        }
      }
    }
    
    const totalTransactions = incomeCount + expenseCount;
    
    if (totalTransactions === 0) {
      return { 
        success: false, 
        error: `No transactions found for ${year}` 
      };
    }
    
    // Create archive sheet
    const archiveSheet = ss.insertSheet(archiveSheetName);
    
    // Brand colors
    const brandTeal = '#4db8a8';
    const brandOrange = '#f7941d';
    
    let currentRow = 1;
    
    // Archive Header
    archiveSheet.getRange('A1:I1').merge()
      .setValue(`📦 ${year} ARCHIVE`)
      .setBackground(brandTeal)
      .setFontColor('#ffffff')
      .setFontSize(18)
      .setFontWeight('bold')
      .setHorizontalAlignment('center')
      .setVerticalAlignment('middle');
    archiveSheet.setRowHeight(1, 50);
    currentRow++;
    
    // Info
    archiveSheet.getRange('A2:I2').merge()
      .setValue(`Archived on ${new Date().toLocaleDateString()} - ${totalTransactions} transactions (${incomeCount} income, ${expenseCount} expenses)`)
      .setFontSize(11)
      .setFontStyle('italic')
      .setHorizontalAlignment('center')
      .setFontColor('#6b7280')
      .setBackground('#f9fafb');
    archiveSheet.setRowHeight(2, 30);
    currentRow++;
    
    currentRow++; // Blank row
    
    // INCOME SECTION
    if (incomeToArchive.length > 1) {
      archiveSheet.getRange(currentRow, 1, 1, 9).merge()
        .setValue('💰 INCOME TRANSACTIONS')
        .setBackground(brandOrange)
        .setFontColor('#ffffff')
        .setFontWeight('bold')
        .setFontSize(14)
        .setHorizontalAlignment('center');
      archiveSheet.setRowHeight(currentRow, 35);
      currentRow++;
      
      // Write income data
      archiveSheet.getRange(currentRow, 1, incomeToArchive.length, incomeToArchive[0].length)
        .setValues(incomeToArchive);
      
      // Format header row
      archiveSheet.getRange(currentRow, 1, 1, incomeToArchive[0].length)
        .setBackground('#374151')
        .setFontColor('#ffffff')
        .setFontWeight('bold')
        .setHorizontalAlignment('center');
      
      currentRow += incomeToArchive.length;
      currentRow++; // Blank row
    }
    
    // EXPENSE SECTION
    if (expensesToArchive.length > 1) {
      archiveSheet.getRange(currentRow, 1, 1, 9).merge()
        .setValue('💳 EXPENSE TRANSACTIONS')
        .setBackground('#ef4444')
        .setFontColor('#ffffff')
        .setFontWeight('bold')
        .setFontSize(14)
        .setHorizontalAlignment('center');
      archiveSheet.setRowHeight(currentRow, 35);
      currentRow++;
      
      // Write expense data
      archiveSheet.getRange(currentRow, 1, expensesToArchive.length, expensesToArchive[0].length)
        .setValues(expensesToArchive);
      
      // Format header row
      archiveSheet.getRange(currentRow, 1, 1, expensesToArchive[0].length)
        .setBackground('#374151')
        .setFontColor('#ffffff')
        .setFontWeight('bold')
        .setHorizontalAlignment('center');
      
      currentRow += expensesToArchive.length;
    }
    
    // Set column widths
    archiveSheet.setColumnWidth(1, 200); // Transaction ID
    archiveSheet.setColumnWidth(2, 100); // Date
    archiveSheet.setColumnWidth(3, 120); // Month/Year
    archiveSheet.setColumnWidth(4, 180); // Source/Vendor
    archiveSheet.setColumnWidth(5, 150); // Category
    archiveSheet.setColumnWidth(6, 120); // Amount
    archiveSheet.setColumnWidth(7, 200); // Notes
    archiveSheet.setColumnWidth(8, 150); // Created By
    archiveSheet.setColumnWidth(9, 150); // Timestamp
    
    // Protect archive sheet (read-only)
    const protection = archiveSheet.protect().setDescription(`${year} Archive - Read Only`);
    protection.setWarningOnly(true);
    
    // NOW DELETE FROM MAIN SHEETS (in reverse order to avoid index shifting)
    // Delete income rows
    incomeRowsToDelete.sort((a, b) => b - a); // Reverse order
    incomeRowsToDelete.forEach(rowNum => {
      incomeSheet.deleteRow(rowNum);
    });
    
    // Delete expense rows
    expenseRowsToDelete.sort((a, b) => b - a); // Reverse order
    expenseRowsToDelete.forEach(rowNum => {
      expensesSheet.deleteRow(rowNum);
    });
    
    // Refresh summaries
    refreshMonthlySummary();
    refreshYearSummary();
    
    SpreadsheetApp.flush();
    
    SpreadsheetApp.getActiveSpreadsheet().toast(
      `✅ ${year} archived! ${totalTransactions} transactions moved to "${archiveSheetName}" sheet.`,
      'Success',
      5
    );
    
    logInfo('archiveYear', 'Year archived', { 
      year: year, 
      totalTransactions: totalTransactions,
      income: incomeCount,
      expenses: expenseCount
    });
    
    return { 
      success: true, 
      year: year,
      transactionCount: totalTransactions,
      incomeCount: incomeCount,
      expenseCount: expenseCount
    };
    
  } catch (error) {
    logError('archiveYear', 'Failed to archive year', error.message);
    return { success: false, error: error.message };
  }
}

/**
 * Gets list of archived years
 */
function getArchivedYears() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const archivedYears = [];
    
    const allSheets = ss.getSheets();
    allSheets.forEach(sheet => {
      const sheetName = sheet.getName();
      const match = sheetName.match(/^(\d{4}) Archive$/);
      if (match) {
        archivedYears.push({
          year: parseInt(match[1]),
          sheetName: sheetName
        });
      }
    });
    
    // Sort by year (most recent first)
    archivedYears.sort((a, b) => b.year - a.year);
    
    return { success: true, archives: archivedYears };
    
  } catch (error) {
    logError('getArchivedYears', 'Failed to get archived years', error.message);
    return { success: false, error: error.message };
  }
}
