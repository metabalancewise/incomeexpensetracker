/**
 * ═══════════════════════════════════════════════════════════════════
 * BULK ENTRY - Multiple Daily Transactions Backend
 * ═══════════════════════════════════════════════════════════════════
 */

/**
 * Shows bulk entry dialog
 */
function showBulkEntry() {
  const html = HtmlService.createHtmlOutputFromFile('BulkEntry')
    .setWidth(800)
    .setHeight(600);
  SpreadsheetApp.getUi().showModalDialog(html, '📋 Bulk Entry');
  logDebug('showBulkEntry', 'Bulk entry dialog opened');
}

/**
 * Saves bulk entries
 */
function saveBulkEntries(bulkData) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const incomeSheet = ss.getSheetByName('Income');
    const expenseSheet = ss.getSheetByName('Expenses');
    
    if (!incomeSheet || !expenseSheet) {
      return { success: false, error: 'Income or Expense sheet not found' };
    }
    
    // Parse date
    const dateParts = bulkData.date.split('-');
    const transactionDate = new Date(
      parseInt(dateParts[0]),
      parseInt(dateParts[1]) - 1,
      parseInt(dateParts[2]),
      12, 0, 0
    );
    
    // Format Month/Year
    const monthYear = Utilities.formatDate(transactionDate, Session.getScriptTimeZone(), 'MMMM/yyyy');
    
    let incomeCount = 0;
    let expenseCount = 0;
    
    bulkData.entries.forEach(entry => {
      const targetSheet = entry.type === 'income' ? incomeSheet : expenseSheet;
      const lastRow = Math.max(targetSheet.getLastRow(), 1);
      const newRow = lastRow + 1;
      
      // ✅ CORRECT COLUMN MAPPING WITH MONTH/YEAR
      targetSheet.getRange(newRow, 1).setValue(generateUniqueId()); // A: Transaction ID
      targetSheet.getRange(newRow, 2).setValue(transactionDate).setNumberFormat('mm/dd/yyyy'); // B: Date
      targetSheet.getRange(newRow, 3).setValue(monthYear); // C: Month/Year
      targetSheet.getRange(newRow, 4).setValue(entry.sourceName); // D: Source/Vendor Name
      targetSheet.getRange(newRow, 5).setValue(entry.category); // E: Category
      targetSheet.getRange(newRow, 6).setValue(parseFloat(entry.amount)).setNumberFormat('$#,##0.00'); // F: Amount
      targetSheet.getRange(newRow, 7).setValue(entry.notes || ''); // G: Notes
      
      // Add to categories sheet
      addSourceOrVendorToCategories(entry.sourceName, entry.type);
      
      if (entry.type === 'income') {
        incomeCount++;
      } else {
        expenseCount++;
      }
    });
    
    // ✅ AUTO-UPDATE MONTHLY SUMMARY
    refreshMonthlySummary();
    refreshYearSummary();
    
    const message = `Successfully saved ${incomeCount} income and ${expenseCount} expense entries!`;
    
    logInfo('saveBulkEntries', 'Bulk entries saved', { incomeCount, expenseCount });
    
    return { success: true, message: message };
    
  } catch (error) {
    logError('saveBulkEntries', 'Failed to save bulk entries', error.message);
    return { success: false, error: 'System error: ' + error.message };
  }
}