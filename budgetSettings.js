/**
 * ═══════════════════════════════════════════════════════════════════
 * BUDGET SETTINGS - Backend Functions
 * ═══════════════════════════════════════════════════════════════════
 */

/**
 * Shows budget settings dialog
 */
function showBudgetSettings() {
  const html = HtmlService.createHtmlOutputFromFile('BudgetSettings')
    .setWidth(500)
    .setHeight(700);
  SpreadsheetApp.getUi().showModalDialog(html, '💰 Budget Settings');
  logDebug('showBudgetSettings', 'Budget settings dialog opened');
}

/**
 * Saves budget settings to Budget sheet - DYNAMIC with AUTO-SYNC
 */
function saveBudgetSettings(budgets) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const budgetSheet = ss.getSheetByName('Budget');
    
    if (!budgetSheet) {
      return { success: false, error: 'Budget sheet not found. Please run Initial Setup first.' };
    }
    
    // FIRST: Auto-sync categories to ensure Budget sheet matches Categories sheet
    refreshBudgetCategories();
    SpreadsheetApp.flush(); // Make sure sync completes
    
    // NOW: Get all categories from Budget sheet (which are now synced)
    const data = budgetSheet.getRange('A6:A30').getValues();
    
    let row = 6;
    for (let i = 0; i < data.length; i++) {
      const category = data[i][0];
      
      if (category && category !== '' && category !== 'TOTAL MONTHLY BUDGET') {
        const budgetValue = budgets[category] || 0;
        budgetSheet.getRange(row, 2).setValue(budgetValue);
        row++;
      } else if (category === 'TOTAL MONTHLY BUDGET') {
        break; // Stop at total row
      }
    }
    
    // Save income goal (find the "Monthly Income Goal" row dynamically)
    const allData = budgetSheet.getDataRange().getValues();
    for (let i = 0; i < allData.length; i++) {
      if (allData[i][0] === 'Monthly Income Goal') {
        budgetSheet.getRange(i + 1, 2).setValue(budgets['incomeGoal'] || 0);
        break;
      }
    }
    
    SpreadsheetApp.flush();
    
    // Update dashboard
    updateDashboardBudgetSection();
    
    SpreadsheetApp.getActiveSpreadsheet().toast('✅ Budget saved successfully!', 'Success', 3);
    
    logInfo('saveBudgetSettings', 'Budget settings saved with auto-sync');
    
    return { success: true };
    
  } catch (error) {
    logError('saveBudgetSettings', 'Failed to save budget', error.message);
    return { success: false, error: error.message };
  }
}

/**
 * Gets existing budgets from Budget sheet - DYNAMIC
 */
function getExistingBudgets() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const budgetSheet = ss.getSheetByName('Budget');
    
    if (!budgetSheet) {
      return {};
    }
    
    const budgets = {};
    
    // Get categories and budgets DYNAMICALLY
    const data = budgetSheet.getRange('A6:B30').getValues();
    
    data.forEach(row => {
      const category = row[0];
      const budget = row[1];
      
      if (category && category !== '' && category !== 'TOTAL MONTHLY BUDGET') {
        budgets[category] = budget || 0;
      }
    });
    
    // Get income goal
    const allData = budgetSheet.getDataRange().getValues();
    for (let i = 0; i < allData.length; i++) {
      if (allData[i][0] === 'Monthly Income Goal') {
        budgets['incomeGoal'] = allData[i][1] || 0;
        break;
      }
    }
    
    return budgets;
    
  } catch (error) {
    logError('getExistingBudgets', 'Failed to get budgets', error.message);
    return {};
  }
}

/**
 * Updates the budget section on the Dashboard
 */
function updateDashboardBudgetSection() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const dashboard = ss.getSheetByName('Dashboard');
    const budgetSheet = ss.getSheetByName('Budget');
    
    if (!dashboard || !budgetSheet) {
      return;
    }
    
    // Flush to trigger recalculation
    SpreadsheetApp.flush();
    
    logDebug('updateDashboardBudgetSection', 'Dashboard budget section updated');
    
  } catch (error) {
    logError('updateDashboardBudgetSection', 'Failed to update dashboard', error.message);
  }
}

/**
 * Refreshes Budget categories from Categories sheet
 */
function refreshBudgetCategories() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const budgetSheet = ss.getSheetByName('Budget');
    const categoriesSheet = ss.getSheetByName('Categories');
    
    if (!budgetSheet || !categoriesSheet) {
      SpreadsheetApp.getUi().alert('❌ Error: Budget or Categories sheet not found.');
      return { success: false, error: 'Sheets not found' };
    }
    
    // Get current budget values to preserve them
    const currentBudgets = {};
    const lastRow = budgetSheet.getLastRow();
    
    if (lastRow >= 7) {
      const currentData = budgetSheet.getRange('A7:B' + lastRow).getValues();
      currentData.forEach(row => {
        if (row[0] && row[0] !== '' && row[0] !== 'TOTAL MONTHLY BUDGET') {
          currentBudgets[row[0]] = row[1] || 0;
        }
      });
    }
    
    // Preserve selected month
    let selectedMonth = budgetSheet.getRange('B3').getValue();
    if (!selectedMonth) {
      selectedMonth = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'MMMM yyyy');
    }
    
    // Find and preserve the income goal
    let incomeGoal = 0;
    if (lastRow >= 1) {
      const allData = budgetSheet.getRange('A1:B' + lastRow).getValues();
      for (let i = 0; i < allData.length; i++) {
        if (allData[i][0] === 'Monthly Income Goal') {
          incomeGoal = allData[i][1] || 0;
          break;
        }
      }
    }
    
    // Get categories from Categories sheet
    const newCategories = categoriesSheet.getRange('C3:C30').getValues()
      .flat()
      .filter(v => v !== '');
    
    if (newCategories.length === 0) {
      SpreadsheetApp.getUi().alert('❌ Error: No expense categories found in Categories sheet.');
      return { success: false, error: 'No categories found' };
    }
    
    // Alphabetize
    newCategories.sort((a, b) => a.localeCompare(b));
    
    // Clear everything from row 6 onwards (but NOT rows 1-5!)
    const maxRow = budgetSheet.getMaxRows();
    if (maxRow > 5) {
      budgetSheet.getRange(6, 1, maxRow - 5, 7).clearContent();
      budgetSheet.getRange(6, 1, maxRow - 5, 7).setBackground(null);
      budgetSheet.getRange(6, 1, maxRow - 5, 7).setFontWeight('normal');
      budgetSheet.getRange(6, 1, maxRow - 5, 7).setFontStyle('normal');
      budgetSheet.getRange(6, 1, maxRow - 5, 7).setFontColor('#000000');
      budgetSheet.getRange(6, 1, maxRow - 5, 7).setHorizontalAlignment('left');
      budgetSheet.getRange(6, 1, maxRow - 5, 7).breakApart();
      budgetSheet.getRange(6, 1, maxRow - 5, 7).setFontSize(10);
    }
    
    // Brand colors
    const brandTeal = '#4db8a8';
    const lightTeal = '#e0f2f1';
    const headerGray = '#f3f4f6';
    
    // ✅ RESTORE MONTH SELECTOR
    budgetSheet.getRange('B3').setValue(selectedMonth);
    
    // ✅ RESTORE HELPER FORMULAS
    budgetSheet.getRange('F3')
      .setFormula('=IFERROR(DATE(VALUE(RIGHT(B3,4)),MATCH(LEFT(B3,FIND(" ",B3)-1),{"January";"February";"March";"April";"May";"June";"July";"August";"September";"October";"November";"December"},0),1),TODAY())')
      .setNumberFormat('mm/dd/yyyy');
    
    budgetSheet.getRange('G3')
      .setFormula('=EOMONTH(F3,0)')
      .setNumberFormat('mm/dd/yyyy');
    
    // Hide helper columns
    budgetSheet.hideColumns(6, 2);
    
    // ✅ RESTORE MONTH DROPDOWN
    const summarySheet = ss.getSheetByName('Monthly Summary');
    if (summarySheet) {
      const monthRange = summarySheet.getRange('A6:A100');
      const rule = SpreadsheetApp.newDataValidation()
        .requireValueInRange(monthRange, true)
        .setAllowInvalid(false)
        .setHelpText('Select a month from your transaction history')
        .build();
      budgetSheet.getRange('B3').setDataValidation(rule);
    }
    
    // ✅ REBUILD EXPENSE BUDGET SECTION HEADER
    budgetSheet.getRange('A5:E5').merge()
      .setNumberFormat('@')
      .setValue('📊 EXPENSE BUDGETS')
      .setBackground('#374151')
      .setFontColor('#ffffff')
      .setFontWeight('bold')
      .setFontSize(14)
      .setHorizontalAlignment('center');
    budgetSheet.setRowHeight(5, 35);
    
    // ✅ REBUILD COLUMN HEADERS - SET INDIVIDUALLY
    budgetSheet.getRange('A6').setValue('Category')
      .setNumberFormat('@')
      .setBackground(headerGray)
      .setFontWeight('bold')
      .setHorizontalAlignment('center')
      .setVerticalAlignment('middle')
      .setFontSize(11);
    
    budgetSheet.getRange('B6').setValue('Monthly Budget')
      .setNumberFormat('@')
      .setBackground(headerGray)
      .setFontWeight('bold')
      .setHorizontalAlignment('center')
      .setVerticalAlignment('middle')
      .setFontSize(11);
    
    budgetSheet.getRange('C6').setValue('YTD Budget')
      .setNumberFormat('@')
      .setBackground(headerGray)
      .setFontWeight('bold')
      .setHorizontalAlignment('center')
      .setVerticalAlignment('middle')
      .setFontSize(11);
    
    budgetSheet.getRange('D6').setValue('Current Status')
      .setNumberFormat('@')
      .setBackground(headerGray)
      .setFontWeight('bold')
      .setHorizontalAlignment('center')
      .setVerticalAlignment('middle')
      .setFontSize(11);
    
    budgetSheet.getRange('E6').setValue('Notes')
      .setNumberFormat('@')
      .setBackground(headerGray)
      .setFontWeight('bold')
      .setHorizontalAlignment('center')
      .setVerticalAlignment('middle')
      .setFontSize(11);
    
    budgetSheet.setRowHeight(6, 30);
    
    // Rebuild categories starting at row 7
    let currentRow = 7;
    
    newCategories.forEach(category => {
      // Category name
      budgetSheet.getRange(currentRow, 1)
        .setValue(category)
        .setFontWeight('bold');
      
      // Monthly Budget - PRESERVE EXISTING VALUE
      const existingBudget = currentBudgets[category] || 0;
      budgetSheet.getRange(currentRow, 2)
        .setValue(existingBudget)
        .setNumberFormat('$#,##0.00')
        .setBackground('#ffffff')
        .setHorizontalAlignment('right');
      
      // YTD Budget
      budgetSheet.getRange(currentRow, 3)
        .setFormula('=B' + currentRow + '*12')
        .setNumberFormat('$#,##0.00')
        .setBackground(lightTeal)
        .setHorizontalAlignment('right');
      
      // ✅ Current Status (uses hidden helper cells)
      budgetSheet.getRange(currentRow, 4)
        .setFormula(`=IFERROR(SUMIFS(Expenses!$F:$F,Expenses!$E:$E,A${currentRow},Expenses!$B:$B,">="&$F$3,Expenses!$B:$B,"<="&$G$3),0)`)
        .setNumberFormat('$#,##0.00')
        .setHorizontalAlignment('center');
      
      // Notes
      budgetSheet.getRange(currentRow, 5)
        .setBackground('#ffffff')
        .setFontSize(10);
      
      currentRow++;
    });
    
    // Total row
    const totalRow = currentRow;
    
    budgetSheet.getRange(totalRow, 1)
      .setValue('TOTAL MONTHLY BUDGET')
      .setFontWeight('bold')
      .setFontSize(12)
      .setBackground(headerGray)
      .setFontColor('#374151');
    
    budgetSheet.getRange(totalRow, 2)
      .setFormula('=SUM(B7:B' + (totalRow - 1) + ')')
      .setNumberFormat('$#,##0.00')
      .setFontWeight('bold')
      .setFontSize(12)
      .setBackground(headerGray)
      .setHorizontalAlignment('right');
    
    budgetSheet.getRange(totalRow, 3)
      .setFormula('=SUM(C7:C' + (totalRow - 1) + ')')
      .setNumberFormat('$#,##0.00')
      .setFontWeight('bold')
      .setFontSize(12)
      .setBackground(headerGray)
      .setHorizontalAlignment('right');
    
    budgetSheet.getRange(totalRow, 4)
      .setFormula('=SUM(D7:D' + (totalRow - 1) + ')')
      .setNumberFormat('$#,##0.00')
      .setFontWeight('bold')
      .setFontSize(12)
      .setBackground(headerGray)
      .setHorizontalAlignment('right');
    
    budgetSheet.getRange(totalRow, 5)
      .setBackground(headerGray);
    
    budgetSheet.setRowHeight(totalRow, 35);
    
    // Borders
    budgetSheet.getRange(7, 1, totalRow - 6, 5)
      .setBorder(true, true, true, true, true, true, '#e5e7eb', SpreadsheetApp.BorderStyle.SOLID);
    
    budgetSheet.getRange(totalRow, 1, 1, 5)
      .setBorder(true, true, true, true, false, false, brandTeal, SpreadsheetApp.BorderStyle.SOLID_MEDIUM);
    
    currentRow = totalRow + 2;
    
    // ✅ INCOME SECTION - MATCHES createBudgetSheet()
    budgetSheet.getRange('A' + currentRow + ':E' + currentRow).merge()
      .setValue('💵 INCOME TARGET')
      .setBackground('#374151')
      .setFontColor('#ffffff')
      .setFontWeight('bold')
      .setFontSize(14)
      .setHorizontalAlignment('center');
    budgetSheet.setRowHeight(currentRow, 35);
    currentRow++;
    
    budgetSheet.getRange('A' + currentRow)
      .setValue('Monthly Income Goal')
      .setFontWeight('bold');
    
    budgetSheet.getRange('B' + currentRow)
      .setValue(incomeGoal)
      .setNumberFormat('$#,##0.00')
      .setBackground('#ffffff')
      .setHorizontalAlignment('right');
    
    budgetSheet.getRange('C' + currentRow)
      .setFormula('=B' + currentRow + '*12')
      .setNumberFormat('$#,##0.00')
      .setBackground(lightTeal)
      .setHorizontalAlignment('right');
    
    // ✅ ACTUAL INCOME for selected month
    budgetSheet.getRange('D' + currentRow)
      .setFormula('=IFERROR(SUMIFS(Income!$F:$F,Income!$B:$B,">="&$F$3,Income!$B:$B,"<="&$G$3),0)')
      .setNumberFormat('$#,##0.00')
      .setHorizontalAlignment('right')
      .setFontWeight('bold')
      .setBackground('#f0fdf4');
    
    budgetSheet.getRange('E' + currentRow)
      .setValue('Actual for selected month')
      .setFontStyle('italic')
      .setFontColor('#6b7280')
      .setFontSize(10);
    
    const incomeRow = currentRow;
    
    // ✅ END OF BUDGET SHEET - NO BUDGET HEALTH SECTION
    
    // Update protection
    const protection = budgetSheet.getProtections(SpreadsheetApp.ProtectionType.SHEET)[0];
    if (protection) {
      const unprotected1 = budgetSheet.getRange('B7:B' + (totalRow - 1));
      const unprotected2 = budgetSheet.getRange('B' + incomeRow);
      const unprotected3 = budgetSheet.getRange('E7:E' + (totalRow - 1));
      const unprotected4 = budgetSheet.getRange('B3');
      protection.setUnprotectedRanges([unprotected1, unprotected2, unprotected3, unprotected4]);
    }
    
    // Update named range
    ss.setNamedRange('BudgetTotalRow', budgetSheet.getRange('B' + totalRow));
    
    SpreadsheetApp.flush();
    
    SpreadsheetApp.getActiveSpreadsheet().toast(
      '✅ Budget categories synced! ' + newCategories.length + ' categories updated.',
      'Success',
      4
    );
    
    logInfo('refreshBudgetCategories', 'Budget refreshed successfully', { 
      count: newCategories.length,
      preservedBudgets: Object.keys(currentBudgets).length
    });
    
    return { success: true, count: newCategories.length };
    
  } catch (error) {
    logError('refreshBudgetCategories', 'Failed to refresh categories', error.message);
    SpreadsheetApp.getUi().alert('❌ Error refreshing budget categories: ' + error.message);
    return { success: false, error: error.message };
  }
}

/**
 * Gets budget data for the UI (categories + current budgets)
 */
function getBudgetData() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const budgetSheet = ss.getSheetByName('Budget');
    const categoriesSheet = ss.getSheetByName('Categories');
    
    if (!budgetSheet || !categoriesSheet) {
      return { success: false, error: 'Budget or Categories sheet not found' };
    }
    
    // Get expense categories
    const categories = categoriesSheet.getRange('C3:C30').getValues()
      .flat()
      .filter(v => v !== '');
    
    if (categories.length === 0) {
      return { success: false, error: 'No categories found' };
    }
    
    // Sort alphabetically
    categories.sort((a, b) => a.localeCompare(b));
    
    // Get current budgets from Budget sheet
    const budgetData = budgetSheet.getRange('A6:B50').getValues();
    const budgets = {};
    
    budgetData.forEach(row => {
      if (row[0] && row[0] !== '' && row[0] !== 'TOTAL MONTHLY BUDGET') {
        budgets[row[0]] = parseFloat(row[1]) || 0;
      }
    });
    
    logDebug('getBudgetData', 'Budget data loaded', { 
      categoryCount: categories.length,
      budgetCount: Object.keys(budgets).length
    });
    
    return {
      success: true,
      categories: categories,
      budgets: budgets
    };
    
  } catch (error) {
    logError('getBudgetData', 'Failed to load budget data', error.message);
    return { success: false, error: error.message };
  }
}

/**
 * Saves budget data from the UI
 */
function saveBudgetData(budgetData) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const budgetSheet = ss.getSheetByName('Budget');
    
    if (!budgetSheet) {
      return { success: false, error: 'Budget sheet not found' };
    }
    
    // Get all categories from Budget sheet
    const budgetRange = budgetSheet.getRange('A6:B50').getValues();
    
    // Update budgets
    let updatedCount = 0;
    
    for (let i = 0; i < budgetRange.length; i++) {
      const category = budgetRange[i][0];
      
      if (!category || category === '' || category === 'TOTAL MONTHLY BUDGET') {
        continue;
      }
      
      if (budgetData.hasOwnProperty(category)) {
        const newBudget = parseFloat(budgetData[category]) || 0;
        budgetSheet.getRange(i + 6, 2).setValue(newBudget);
        updatedCount++;
      }
    }
    
    SpreadsheetApp.flush();
    
    logInfo('saveBudgetData', 'Budgets saved', { updatedCount: updatedCount });
    
    return { 
      success: true, 
      message: 'Budgets updated successfully!',
      updatedCount: updatedCount
    };
    
  } catch (error) {
    logError('saveBudgetData', 'Failed to save budgets', error.message);
    return { success: false, error: error.message };
  }
}

function testBudgetNamedRange() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const range = ss.getRangeByName('BudgetTotalRow');
  
  Logger.log('BudgetTotalRow exists: ' + (range ? 'YES' : 'NO'));
  
  if (range) {
    Logger.log('Points to: ' + range.getA1Notation());
    Logger.log('Value: ' + range.getValue());
  } else {
    Logger.log('Named range does not exist - Budget Health will show errors');
  }
  
  // Also check Budget sheet structure
  const budgetSheet = ss.getSheetByName('Budget');
  if (budgetSheet) {
    Logger.log('Budget sheet exists');
    const b3 = budgetSheet.getRange('B3').getValue();
    Logger.log('B3 (selected month): ' + b3);
    
    const f3 = budgetSheet.getRange('F3').getFormula();
    Logger.log('F3 (start date helper): ' + (f3 ? 'HAS FORMULA' : 'EMPTY'));
    
    const g3 = budgetSheet.getRange('G3').getFormula();
    Logger.log('G3 (end date helper): ' + (g3 ? 'HAS FORMULA' : 'EMPTY'));
  }
}