/**
 * ═══════════════════════════════════════════════════════════════════
 * BUDGET SHEET SETUP
 * Creates and manages the Budget tracking sheet
 * ═══════════════════════════════════════════════════════════════════
 */

/**
 * Creates the Budget sheet
 */
function createBudgetSheet(ss) {
  const sheetName = 'Budget';
  let sheet = ss.getSheetByName(sheetName);
  
  // ✅ DELETE AND RECREATE (prevents old data from persisting)
  if (sheet) {
    ss.deleteSheet(sheet);
  }
  
  sheet = ss.insertSheet(sheetName);
  
  // Brand colors
  const brandTeal = '#4db8a8';
  const lightTeal = '#e0f2f1';
  const headerGray = '#f3f4f6';
  
  // Header Section
  sheet.getRange('A1:E1').merge()
    .setValue('💰 MONTHLY BUDGET PLANNER')
    .setBackground(brandTeal)
    .setFontColor('#ffffff')
    .setFontSize(18)
    .setFontWeight('bold')
    .setHorizontalAlignment('center')
    .setVerticalAlignment('middle');
  sheet.setRowHeight(1, 50);
  
  // Instructions
  sheet.getRange('A2:E2').merge()
    .setValue('Set your monthly budgets below. The Dashboard will show Budget vs Actual automatically.')
    .setFontSize(11)
    .setFontStyle('italic')
    .setHorizontalAlignment('center')
    .setFontColor('#6b7280')
    .setBackground('#f9fafb');
  sheet.setRowHeight(2, 35);
  
  // ✅ MONTH SELECTOR WITH DROPDOWN
  sheet.getRange('A3').setValue('View Month:')
    .setFontWeight('bold')
    .setFontSize(11)
    .setHorizontalAlignment('right')
    .setVerticalAlignment('middle');
  
  // Set default to current month
  const today = new Date();
  const defaultMonth = Utilities.formatDate(new Date(today.getFullYear(), today.getMonth(), 1), Session.getScriptTimeZone(), 'MMMM yyyy');
  
  sheet.getRange('B3')
    .setValue(defaultMonth)
    .setFontWeight('bold')
    .setFontSize(11)
    .setBackground('#ecfdf5')
    .setHorizontalAlignment('center')
    .setVerticalAlignment('middle');
  
  // ✅ ADD DROPDOWN VALIDATION (pulls from Monthly Summary)
  const summarySheet = ss.getSheetByName('Monthly Summary');
  if (summarySheet) {
    const monthRange = summarySheet.getRange('A6:A100');
    const rule = SpreadsheetApp.newDataValidation()
      .requireValueInRange(monthRange, true)
      .setAllowInvalid(false)
      .setHelpText('Select a month from your transaction history')
      .build();
    sheet.getRange('B3').setDataValidation(rule);
  }
  
  sheet.getRange('C3:E3').merge()
    .setValue('👈 Select month to view actuals for that period')
    .setFontSize(10)
    .setFontStyle('italic')
    .setFontColor('#6b7280')
    .setHorizontalAlignment('left')
    .setVerticalAlignment('middle');
  
  sheet.setRowHeight(3, 30);
  
  // ✅ HIDDEN HELPER CELLS - Convert text to dates for formulas
  sheet.getRange('F3')
    .setFormula('=IFERROR(DATE(VALUE(RIGHT(B3,4)),MATCH(LEFT(B3,FIND(" ",B3)-1),{"January";"February";"March";"April";"May";"June";"July";"August";"September";"October";"November";"December"},0),1),TODAY())')
    .setNumberFormat('mm/dd/yyyy');
  
  sheet.getRange('G3')
    .setFormula('=EOMONTH(F3,0)')
    .setNumberFormat('mm/dd/yyyy');
  
  // Hide helper columns
  sheet.hideColumns(6, 2); // Hide F and G
  
  // Blank row
  sheet.setRowHeight(4, 10);
  
  // EXPENSE BUDGET SECTION
  sheet.getRange('A5:E5').merge()
    .setValue('📊 EXPENSE BUDGETS')
    .setBackground('#374151')
    .setFontColor('#ffffff')
    .setFontWeight('bold')
    .setFontSize(14)
    .setHorizontalAlignment('center');
  sheet.setRowHeight(5, 35);
  
  // ✅ Column Headers - SET EACH ONE INDIVIDUALLY
  sheet.getRange('A6').setValue('Category')
    .setNumberFormat('@')
    .setBackground(headerGray)
    .setFontWeight('bold')
    .setHorizontalAlignment('center')
    .setVerticalAlignment('middle')
    .setFontSize(11);
  
  sheet.getRange('B6').setValue('Monthly Budget')
    .setNumberFormat('@')
    .setBackground(headerGray)
    .setFontWeight('bold')
    .setHorizontalAlignment('center')
    .setVerticalAlignment('middle')
    .setFontSize(11);
  
  sheet.getRange('C6').setValue('YTD Budget')
    .setNumberFormat('@')
    .setBackground(headerGray)
    .setFontWeight('bold')
    .setHorizontalAlignment('center')
    .setVerticalAlignment('middle')
    .setFontSize(11);
  
  sheet.getRange('D6').setValue('Current Status')
    .setNumberFormat('@')
    .setBackground(headerGray)
    .setFontWeight('bold')
    .setHorizontalAlignment('center')
    .setVerticalAlignment('middle')
    .setFontSize(11);
  
  sheet.getRange('E6').setValue('Notes')
    .setNumberFormat('@')
    .setBackground(headerGray)
    .setFontWeight('bold')
    .setHorizontalAlignment('center')
    .setVerticalAlignment('middle')
    .setFontSize(11);
  
  sheet.setRowHeight(6, 30);
  
  // Get expense categories from Categories sheet
  const categoriesSheet = ss.getSheetByName('Categories');
  let expenseCategories = [];
  
  if (categoriesSheet) {
    expenseCategories = categoriesSheet.getRange('C3:C30').getValues()
      .flat()
      .filter(v => v !== '');
  }
  
  // If no categories, use defaults
  if (expenseCategories.length === 0) {
    expenseCategories = [
      'Software & Tools',
      'Marketing & Advertising',
      'Professional Services',
      'Office Supplies',
      'Travel & Meals',
      'Equipment',
      'Education & Training',
      'Utilities & Rent',
      'Miscellaneous',
      'Other'
    ];
  }
  
  // Alphabetize
  expenseCategories.sort((a, b) => a.localeCompare(b));
  
  // Add expense categories
  let currentRow = 7;
  expenseCategories.forEach(category => {
    sheet.getRange(currentRow, 1).setValue(category)
      .setFontWeight('bold');
    
    // Monthly Budget (editable)
    sheet.getRange(currentRow, 2)
      .setNumberFormat('$#,##0.00')
      .setBackground('#ffffff')
      .setHorizontalAlignment('right');
    
    // YTD Budget (calculated: Monthly * 12)
    sheet.getRange(currentRow, 3)
      .setFormula('=B' + currentRow + '*12')
      .setNumberFormat('$#,##0.00')
      .setBackground(lightTeal)
      .setHorizontalAlignment('right');
    
    // ✅ Current Status (uses hidden helper cells F3 and G3)
    sheet.getRange(currentRow, 4)
      .setFormula(`=IFERROR(SUMIFS(Expenses!$F:$F,Expenses!$E:$E,A${currentRow},Expenses!$B:$B,">="&$F$3,Expenses!$B:$B,"<="&$G$3),0)`)
      .setNumberFormat('$#,##0.00')
      .setHorizontalAlignment('center');
    
    // Notes (optional)
    sheet.getRange(currentRow, 5)
      .setBackground('#ffffff')
      .setFontSize(10);
    
    currentRow++;
  });
  
  // Total row
  const totalRow = currentRow;
  sheet.getRange(totalRow, 1).setValue('TOTAL MONTHLY BUDGET')
    .setFontWeight('bold')
    .setFontSize(12)
    .setBackground(headerGray)
    .setFontColor('#374151');
  
  sheet.getRange(totalRow, 2)
    .setFormula('=SUM(B7:B' + (totalRow - 1) + ')')
    .setNumberFormat('$#,##0.00')
    .setFontWeight('bold')
    .setFontSize(12)
    .setBackground(headerGray)
    .setHorizontalAlignment('right');
  
  sheet.getRange(totalRow, 3)
    .setFormula('=SUM(C7:C' + (totalRow - 1) + ')')
    .setNumberFormat('$#,##0.00')
    .setFontWeight('bold')
    .setFontSize(12)
    .setBackground(headerGray)
    .setHorizontalAlignment('right');
  
  sheet.getRange(totalRow, 4)
    .setFormula('=SUM(D7:D' + (totalRow - 1) + ')')
    .setNumberFormat('$#,##0.00')
    .setFontWeight('bold')
    .setFontSize(12)
    .setBackground(headerGray)
    .setHorizontalAlignment('right');
  
  sheet.getRange(totalRow, 5)
    .setBackground(headerGray);
  
  sheet.setRowHeight(totalRow, 35);
  
  // Borders around expense section
  sheet.getRange(7, 1, totalRow - 6, 5)
    .setBorder(true, true, true, true, true, true, '#e5e7eb', SpreadsheetApp.BorderStyle.SOLID);
  
  sheet.getRange(totalRow, 1, 1, 5)
    .setBorder(true, true, true, true, false, false, brandTeal, SpreadsheetApp.BorderStyle.SOLID_MEDIUM);
  
  currentRow = totalRow + 2;
  
  // ✅ INCOME TARGET SECTION
  sheet.getRange('A' + currentRow + ':E' + currentRow).merge()
    .setValue('💵 INCOME TARGET')
    .setBackground('#374151')
    .setFontColor('#ffffff')
    .setFontWeight('bold')
    .setFontSize(14)
    .setHorizontalAlignment('center');
  sheet.setRowHeight(currentRow, 35);
  currentRow++;
  
  // Income Goal Label
  sheet.getRange('A' + currentRow)
    .setValue('Monthly Income Goal')
    .setFontWeight('bold');
  
  // Monthly Income Goal (editable)
  sheet.getRange('B' + currentRow)
    .setNumberFormat('$#,##0.00')
    .setBackground('#ffffff')
    .setHorizontalAlignment('right');
  
  // YTD Income Goal
  sheet.getRange('C' + currentRow)
    .setFormula('=B' + currentRow + '*12')
    .setNumberFormat('$#,##0.00')
    .setBackground(lightTeal)
    .setHorizontalAlignment('right');
  
  // ✅ ACTUAL INCOME for selected month (uses helper cells F3 and G3)
  sheet.getRange('D' + currentRow)
    .setFormula('=IFERROR(SUMIFS(Income!$F:$F,Income!$B:$B,">="&$F$3,Income!$B:$B,"<="&$G$3),0)')
    .setNumberFormat('$#,##0.00')
    .setHorizontalAlignment('right')
    .setFontWeight('bold')
    .setBackground('#f0fdf4');
  
  // Description
  sheet.getRange('E' + currentRow)
    .setValue('Actual for selected month')
    .setFontStyle('italic')
    .setFontColor('#6b7280')
    .setFontSize(10);
  
  const incomeRow = currentRow;
  
  // Column widths
  sheet.setColumnWidth(1, 220);
  sheet.setColumnWidth(2, 140);
  sheet.setColumnWidth(3, 140);
  sheet.setColumnWidth(4, 150);
  sheet.setColumnWidth(5, 200);
  
  // Protect formulas, allow editing specific cells
  const protection = sheet.protect().setDescription('Budget Sheet Protection');
  protection.setWarningOnly(true);
  
  const unprotected1 = sheet.getRange('B7:B' + (totalRow - 1)); // Monthly budgets
  const unprotected2 = sheet.getRange('B' + incomeRow); // Income goal
  const unprotected3 = sheet.getRange('E7:E' + (totalRow - 1)); // Notes column
  const unprotected4 = sheet.getRange('B3'); // Month selector
  
  protection.setUnprotectedRanges([unprotected1, unprotected2, unprotected3, unprotected4]);
  
  // ✅ CREATE NAMED RANGE FOR BUDGET TOTAL (for Dashboard Budget Health)
  ss.setNamedRange('BudgetTotalRow', sheet.getRange('B' + totalRow));
  
  logInfo('createBudgetSheet', 'Budget sheet created with dropdown and actual income tracking');
}