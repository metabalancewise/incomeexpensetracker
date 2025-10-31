/**
 * ═══════════════════════════════════════════════════════════════════
 * IMPORT TEMPLATE - CSV Download & Upload Import Backend (UPDATED)
 * ═══════════════════════════════════════════════════════════════════
 */

/**
 * Shows import template dialog
 */
function showImportTemplate() {
  const html = HtmlService.createHtmlOutputFromFile('ImportTemplate')
    .setWidth(700)
    .setHeight(600);
  SpreadsheetApp.getUi().showModalDialog(html, '📥 Import Transactions');
  logDebug('showImportTemplate', 'Import dialog opened');
}

/**
 * Generates CSV template for download
 */
function generateImportTemplate() {
  try {
    // Create CSV content with headers and example rows - SIMPLIFIED
    const csvContent = 
`Date,Name,Amount,Notes
1/15/2025,ABC Company,1500.00,Client payment
1/20/2025,Amazon,-49.99,Office supplies
2/5/2025,Adobe Creative Cloud,-54.99,Monthly subscription
2/10/2025,Consulting Project,2500.00,October consulting

INSTRUCTIONS:
1. Delete the example rows above
2. Fill in your transactions from your bank statement
3. Amount: Use POSITIVE numbers for income, NEGATIVE numbers for expenses
4. Date: Accepts M/D/YY, M/D/YYYY, or YYYY-MM-DD formats
5. Name: Who paid you (income) or who you paid (expense)
6. Notes: Optional - can contain commas and special characters
7. Don't worry about categories - you'll assign those after import!

After filling in your data, save this file and upload it through the Import sidebar.
You can then assign categories directly in the Income/Expenses sheets.`;
    
    logInfo('generateImportTemplate', 'CSV template generated');
    return { success: true, csvContent: csvContent };
    
  } catch (error) {
    logError('generateImportTemplate', 'Failed to generate template', error.message);
    return { success: false, error: error.message };
  }
}

/**
 * Parses date strings in various formats
 */
function parseDateFlexible(dateStr) {
  if (!dateStr || dateStr === '') return null;
  
  const cleaned = dateStr.trim();
  
  // Try to parse as-is first (handles YYYY-MM-DD and other ISO formats)
  let date = new Date(cleaned);
  if (!isNaN(date.getTime())) {
    return date;
  }
  
  // Try M/D/YY or M/D/YYYY format (e.g., 1/15/25 or 1/15/2025)
  const mdyMatch = cleaned.match(/^(\d{1,2})\/(\d{1,2})\/(\d{2,4})$/);
  if (mdyMatch) {
    let month = parseInt(mdyMatch[1]);
    let day = parseInt(mdyMatch[2]);
    let year = parseInt(mdyMatch[3]);
    
    // Handle 2-digit year
    if (year < 100) {
      year += 2000; // Assume 2000s
    }
    
    date = new Date(year, month - 1, day);
    if (!isNaN(date.getTime())) {
      return date;
    }
  }
  
  return null;
}
function parseAmountWithSign(amountStr) {
  if (!amountStr || amountStr === '') return null;
  
  // Convert to string and trim
  let cleaned = String(amountStr).trim();
  
  // Check for parentheses (accounting format) - (123) means negative
  const hasParentheses = cleaned.match(/^\(([^)]+)\)$/);
  if (hasParentheses) {
    // Extract number from parentheses and make it negative
    cleaned = hasParentheses[1].replace(/[$,\s]/g, '');
    const parsed = parseFloat(cleaned);
    return isNaN(parsed) ? null : -Math.abs(parsed);
  }
  
  // Remove common formatting but keep the negative sign
  cleaned = cleaned.replace(/[$,\s]/g, '');
  
  // Try to parse
  const parsed = parseFloat(cleaned);
  
  if (isNaN(parsed)) return null;
  
  return parsed; // Return with sign intact
}

/**
 * Processes uploaded CSV file content
 */
function processUploadedCSV(csvContent) {
  try {
    logInfo('processUploadedCSV', 'Processing uploaded CSV');
    
    const lines = csvContent.split('\n').filter(line => line.trim() !== '');
    
    logInfo('processUploadedCSV', `Found ${lines.length} lines in CSV`);
    
    if (lines.length < 2) {
      return { success: false, error: 'CSV file appears to be empty or invalid' };
    }
    
    // Get header row
    const headers = lines[0].split(',').map(h => h.trim().toLowerCase());
    
    logInfo('processUploadedCSV', `Headers: ${headers.join(', ')}`);
    
    // Validate headers - SIMPLIFIED
    const requiredHeaders = ['date', 'name', 'amount'];
    const missingHeaders = requiredHeaders.filter(h => !headers.some(header => header.includes(h)));
    
    if (missingHeaders.length > 0) {
      return { success: false, error: 'Missing required columns: ' + missingHeaders.join(', ') + '. Template needs: Date, Name, Amount' };
    }
    
    // Find column indices
    const dateIdx = headers.findIndex(h => h.includes('date'));
    const nameIdx = headers.findIndex(h => h.includes('name') || h.includes('description') || h.includes('source') || h.includes('vendor'));
    const amountIdx = headers.findIndex(h => h.includes('amount'));
    const notesIdx = headers.findIndex(h => h.includes('note'));
    
    logInfo('processUploadedCSV', `Column indices - date: ${dateIdx}, name: ${nameIdx}, amount: ${amountIdx}, notes: ${notesIdx}`);
    
    const transactions = [];
    const errors = [];
    
    // Process data rows
    for (let i = 1; i < lines.length; i++) {
      const line = lines[i].trim();
      
      // Skip empty lines and instruction lines
      if (!line || line.toUpperCase().startsWith('INSTRUCTIONS') || 
          line.toUpperCase().startsWith('AFTER FILLING')) {
        logDebug('processUploadedCSV', `Skipping instruction/empty line ${i + 1}`);
        continue;
      }
      
      const values = parseCSVLine(line);
      
      logDebug('processUploadedCSV', `Row ${i + 1}: Parsed ${values.length} values: [${values.join(' | ')}]`);
      
      if (values.length < 3) { // Need at least date, name, amount
        errors.push(`Row ${i + 1}: Incomplete data - need at least Date, Name, and Amount`);
        continue;
      }
      
      const date = values[dateIdx];
      const name = values[nameIdx] ? values[nameIdx].trim() : '';
      const amountStr = values[amountIdx] ? values[amountIdx].trim() : '';
      const notes = notesIdx >= 0 && values[notesIdx] ? values[notesIdx].trim() : '';
      
      // Validate required fields
      if (!date || !name || !amountStr) {
        errors.push(`Row ${i + 1}: Missing data → Date: "${date || 'MISSING'}" | Name: "${name || 'MISSING'}" | Amount: "${amountStr || 'MISSING'}"`);
        continue;
      }
      
      // Parse date flexibly
      const parsedDate = parseDateFlexible(date);
      if (!parsedDate) {
        errors.push(`Row ${i + 1}: Invalid Date → "${date}" could not be converted to a date. Use formats like 1/15/25 or 2025-01-15.`);
        continue;
      }
      
      const parsedAmount = parseAmountWithSign(amountStr);
      if (parsedAmount === null || parsedAmount === 0) {
        errors.push(`Row ${i + 1}: Invalid Amount → "${amountStr}" could not be converted to a number. Use positive for income, negative for expenses.`);
        continue;
      }
      
      // Determine type based on sign
      const type = parsedAmount > 0 ? 'income' : 'expense';
      const absoluteAmount = Math.abs(parsedAmount);
      
      // Log for debugging
      logDebug('processUploadedCSV', `Row ${i + 1}: date=${parsedDate.toLocaleDateString()}, amount=${parsedAmount}, type=${type}, name="${name}"`);
      
      transactions.push({
        date: parsedDate, // Use parsed date object
        type: type,
        sourceName: name,
        category: '⚠️ NEEDS CATEGORY',
        amount: absoluteAmount,
        notes: notes
      });
    }
    
    // ALL-OR-NOTHING: If there are ANY errors, don't import anything
    if (errors.length > 0) {
      logWarning('processUploadedCSV', `Found ${errors.length} errors, aborting import`);
      return { 
        success: false, 
        error: 'Found errors in your CSV file. Please fix these issues and try again:',
        errors: errors,
        hasErrors: true
      };
    }
    
    if (transactions.length === 0) {
      logWarning('processUploadedCSV', 'No valid transactions found');
      return { 
        success: false, 
        error: 'No valid transactions found in the file.'
      };
    }
    
    logInfo('processUploadedCSV', `Validated ${transactions.length} transactions successfully`);
    
    // Save transactions with NEEDS CATEGORY flag
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const userEmail = getCurrentUser();
    const timestamp = new Date();
    
    let incomeRows = [];
    let expenseRows = [];
    
    transactions.forEach(transaction => {
      // Save source/vendor for autocomplete
      addSourceOrVendorToCategories(transaction.sourceName, transaction.type);
      
      const monthYear = formatDate(transaction.date);
      
      const newRow = [
        generateUniqueId(),
        transaction.date, // Already a Date object now
        monthYear,
        transaction.sourceName,
        transaction.category,  // Will be "⚠️ NEEDS CATEGORY"
        transaction.amount,
        transaction.notes,
        userEmail,
        timestamp
      ];
      
      // Log which sheet this goes to
      logDebug('processUploadedCSV', `Transaction: type="${transaction.type}", name="${transaction.sourceName}", amount=${transaction.amount}, going to ${transaction.type === 'income' ? 'Income' : 'Expenses'} sheet`);
      
      if (transaction.type === 'income') {
        incomeRows.push(newRow);
        logDebug('processUploadedCSV', `Added to incomeRows. Total income rows now: ${incomeRows.length}`);
      } else if (transaction.type === 'expense') {
        expenseRows.push(newRow);
        logDebug('processUploadedCSV', `Added to expenseRows. Total expense rows now: ${expenseRows.length}`);
      }
    });
    
    logInfo('processUploadedCSV', `Final counts - Income: ${incomeRows.length}, Expenses: ${expenseRows.length}`);
    
    // Append to sheets
    if (incomeRows.length > 0) {
      const incomeSheet = ss.getSheetByName('Income');
      if (!incomeSheet) {
        return { success: false, error: 'Income sheet not found' };
      }
      const startRow = incomeSheet.getLastRow() + 1;
      
      logInfo('processUploadedCSV', `Writing ${incomeRows.length} income rows starting at row ${startRow}`);
      
      // CRITICAL: Clear any existing validation first
      incomeSheet.getRange(startRow, 5, incomeRows.length, 1).clearDataValidations();
      
      // Write the data
      incomeSheet.getRange(startRow, 1, incomeRows.length, incomeRows[0].length).setValues(incomeRows);
      
      // Then add validation
      addCategoryDropdowns(incomeSheet, startRow, incomeRows.length, 'income');
      
      logInfo('processUploadedCSV', `Successfully wrote ${incomeRows.length} income transactions`);
    }
    
    if (expenseRows.length > 0) {
      const expensesSheet = ss.getSheetByName('Expenses');
      if (!expensesSheet) {
        return { success: false, error: 'Expenses sheet not found' };
      }
      const startRow = expensesSheet.getLastRow() + 1;
      
      logInfo('processUploadedCSV', `Writing ${expenseRows.length} expense rows starting at row ${startRow}`);
      
      // CRITICAL: Clear any existing validation first
      expensesSheet.getRange(startRow, 5, expenseRows.length, 1).clearDataValidations();
      
      // Write the data
      expensesSheet.getRange(startRow, 1, expenseRows.length, expenseRows[0].length).setValues(expenseRows);
      
      // Then add validation
      addCategoryDropdowns(expensesSheet, startRow, expenseRows.length, 'expense');
      
      logInfo('processUploadedCSV', `Successfully wrote ${expenseRows.length} expense transactions`);
    }
    
    // Update dashboard
    updateDashboardStats();
    
    // ✅ AUTO-UPDATE MONTHLY SUMMARY
    refreshMonthlySummary();
    refreshYearSummary();

    logInfo('processUploadedCSV', 'Import successful', {
      imported: transactions.length,
      income: incomeRows.length,
      expenses: expenseRows.length,
      incomeSheet: incomeRows.length > 0 ? 'written' : 'skipped',
      expenseSheet: expenseRows.length > 0 ? 'written' : 'skipped'
    });
    
    let message = `Successfully imported ${transactions.length} transaction(s)! (${incomeRows.length} income, ${expenseRows.length} expense)\n\n`;
    message += `⚠️ Next step: Go to your Income/Expenses sheets and assign categories to the imported transactions.`;
    
    return {
      success: true,
      message: message,
      importedCount: transactions.length
    };
    
  } catch (error) {
    logError('processUploadedCSV', 'Import failed', error.message);
    return { success: false, error: 'System error: ' + error.message };
  }
}

/**
 * Adds category dropdown validation to imported rows
 */
function addCategoryDropdowns(sheet, startRow, numRows, type) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const categoriesSheet = ss.getSheetByName('Categories');
    
    if (!categoriesSheet) {
      logWarning('addCategoryDropdowns', 'Categories sheet not found');
      return;
    }
    
    // Get the appropriate category list - EXTENDED RANGE for dynamic updates
    const categoryRange = type === 'income' ? 
      categoriesSheet.getRange('B2:B100') : 
      categoriesSheet.getRange('C2:C100');
    
    // Create data validation rule with better error handling
    try {
      const rule = SpreadsheetApp.newDataValidation()
        .requireValueInRange(categoryRange, true)
        .setAllowInvalid(true) // Allow invalid temporarily
        .setHelpText('Select a category from the list')
        .build();
      
      // Apply to Category column (column E) for the imported rows
      const targetRange = sheet.getRange(startRow, 5, numRows, 1);
      targetRange.setDataValidation(rule);
      
      logDebug('addCategoryDropdowns', `Applied validation to ${numRows} rows in ${type} sheet`);
    } catch (validationError) {
      logWarning('addCategoryDropdowns', `Validation error: ${validationError.message}`);
    }
    
    // Add conditional formatting to highlight NEEDS CATEGORY
    try {
      const targetRange = sheet.getRange(startRow, 5, numRows, 1);
      const conditionalFormatRule = SpreadsheetApp.newConditionalFormatRule()
        .whenTextContains('NEEDS CATEGORY')
        .setBackground('#fef3c7')
        .setFontColor('#92400e')
        .setBold(true)
        .setRanges([targetRange])
        .build();
      
      const rules = sheet.getConditionalFormatRules();
      rules.push(conditionalFormatRule);
      sheet.setConditionalFormatRules(rules);
      
      logDebug('addCategoryDropdowns', `Applied conditional formatting to ${numRows} rows`);
    } catch (formatError) {
      logWarning('addCategoryDropdowns', `Formatting error: ${formatError.message}`);
    }
    
  } catch (error) {
    logError('addCategoryDropdowns', 'Failed to add dropdowns', error.message);
  }
}

/**
 * Parses a CSV line handling quoted values with commas
 */
function parseCSVLine(line) {
  const values = [];
  let current = '';
  let inQuotes = false;
  
  for (let i = 0; i < line.length; i++) {
    const char = line[i];
    
    if (char === '"') {
      inQuotes = !inQuotes;
    } else if (char === ',' && !inQuotes) {
      values.push(current.trim());
      current = '';
    } else {
      current += char;
    }
  }
  
  values.push(current.trim());
  return values;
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