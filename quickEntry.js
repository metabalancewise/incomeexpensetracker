/**
 * ═══════════════════════════════════════════════════════════════════
 * QUICK ENTRY - Single Transaction Entry Backend
 * ═══════════════════════════════════════════════════════════════════
 */

/**
 * Shows quick entry dialog
 */
function showQuickEntry() {
  const html = HtmlService.createHtmlOutputFromFile('QuickEntry')
    .setWidth(400)
    .setHeight(600);
  SpreadsheetApp.getUi().showModalDialog(html, '➕ Quick Entry');
  logDebug('showQuickEntry', 'Quick entry dialog opened');
}

function saveQuickEntry(transactionData) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const transactionType = transactionData.type;
    const targetSheet = transactionType === 'income' ? 'Income' : 'Expenses';
    
    const sheet = ss.getSheetByName(targetSheet);
    if (!sheet) {
      return { success: false, error: targetSheet + ' sheet not found' };
    }
    
    // Parse date
    const dateParts = transactionData.date.split('-');
    const transactionDate = new Date(
      parseInt(dateParts[0]),
      parseInt(dateParts[1]) - 1,
      parseInt(dateParts[2]),
      12, 0, 0
    );
    
    // Format Month/Year
    const monthYear = Utilities.formatDate(transactionDate, Session.getScriptTimeZone(), 'MMMM/yyyy');
    
    // Add to appropriate sheet
    const lastRow = Math.max(sheet.getLastRow(), 1);
    const newRow = lastRow + 1;
    
    // ✅ CORRECT COLUMN MAPPING WITH MONTH/YEAR
    sheet.getRange(newRow, 1).setValue(generateUniqueId()); // A: Transaction ID
    sheet.getRange(newRow, 2).setValue(transactionDate).setNumberFormat('mm/dd/yyyy'); // B: Date
    sheet.getRange(newRow, 3).setValue(monthYear); // C: Month/Year
    sheet.getRange(newRow, 4).setValue(transactionData.sourceName); // D: Source/Vendor Name
    sheet.getRange(newRow, 5).setValue(transactionData.category); // E: Category
    sheet.getRange(newRow, 6).setValue(parseFloat(transactionData.amount)).setNumberFormat('$#,##0.00'); // F: Amount
    sheet.getRange(newRow, 7).setValue(transactionData.notes || ''); // G: Notes
    
    // Add source/vendor name to Categories sheet
    addSourceOrVendorToCategories(transactionData.sourceName, transactionType);
    
    // ✅ AUTO-UPDATE MONTHLY SUMMARY
    refreshMonthlySummary();
    refreshYearSummary();
    
    const typeLabel = transactionType === 'income' ? 'Income' : 'Expense';
    logInfo('saveQuickEntry', typeLabel + ' saved', { 
      amount: transactionData.amount,
      category: transactionData.category
    });
    
    return { 
      success: true, 
      message: typeLabel + ' entry saved successfully!' 
    };
    
  } catch (error) {
    logError('saveQuickEntry', 'Failed to save entry', error.message);
    return { success: false, error: 'System error: ' + error.message };
  }
}

/**
 * Adds source/vendor name to Categories sheet in the correct column
 */
function addSourceOrVendorToCategories(name, type) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const categoriesSheet = ss.getSheetByName('Categories');
    
    if (!categoriesSheet || !name || name.trim() === '') {
      return;
    }
    
    // ✅ CHOOSE CORRECT COLUMN BASED ON TYPE
    const column = type === 'income' ? 5 : 6; // E for income, F for vendors
    const columnLetter = type === 'income' ? 'E' : 'F';
    
    // Get existing names in the correct column
    const existingNames = categoriesSheet.getRange(columnLetter + '3:' + columnLetter + '100')
      .getValues()
      .flat()
      .filter(v => v !== '');
    
    // Check if name already exists (case-insensitive)
    const nameLower = name.trim().toLowerCase();
    const exists = existingNames.some(n => n.toLowerCase() === nameLower);
    
    if (!exists) {
      // Add to next empty row in the correct column
      const nextRow = existingNames.length + 3;
      categoriesSheet.getRange(nextRow, column).setValue(name.trim());
      
      logDebug('addSourceOrVendorToCategories', 'Added name to categories', { 
        name: name,
        type: type,
        column: columnLetter
      });
    }
    
  } catch (error) {
    logError('addSourceOrVendorToCategories', 'Failed to add name', error.message);
  }
}