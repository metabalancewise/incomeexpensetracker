/**
 * ═══════════════════════════════════════════════════════════════════
 * DASHBOARD REFRESH FUNCTIONS
 * ═══════════════════════════════════════════════════════════════════
 */

/**
 * Refreshes the hidden helper columns with latest categories
 */
function refreshDashboardExpenseBreakdown() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const dashboardSheet = ss.getSheetByName('Dashboard');
    const categoriesSheet = ss.getSheetByName('Categories');
    
    if (!dashboardSheet || !categoriesSheet) {
      return { success: false, error: 'Sheets not found' };
    }
    
    // Find category header row (where "Category" is in column A)
    let categoryHeaderRow = -1;
    for (let i = 15; i <= 25; i++) {
      if (dashboardSheet.getRange(i, 1).getValue() === 'Category') {
        categoryHeaderRow = i;
        break;
      }
    }
    
    if (categoryHeaderRow === -1) {
      return { success: false, error: 'Could not find category section' };
    }
    
    // Get current categories
    const categories = categoriesSheet.getRange('C3:C30').getValues()
      .flat()
      .filter(v => v !== '')
      .sort((a, b) => a.localeCompare(b));
    
    if (categories.length === 0) {
      return { success: false, error: 'No categories found' };
    }
    
    // Update helper columns (N and O, columns 14 and 15)
    const helperStartCol = 14;
    const helperStartRow = categoryHeaderRow + 1;
    
    // Clear old helper data
    dashboardSheet.getRange(helperStartRow, helperStartCol, 20, 2).clearContent();
    
    // Write new categories and formulas
    for (let i = 0; i < categories.length && i < 20; i++) {
      const row = helperStartRow + i;
      
      // Category name
      dashboardSheet.getRange(row, helperStartCol).setValue(categories[i]);
      
      // Amount formula
      dashboardSheet.getRange(row, helperStartCol + 1)
        .setFormula(`=IFERROR(SUMIFS(Expenses!$F:$F,Expenses!$E:$E,${String.fromCharCode(64 + helperStartCol)}${row},Expenses!$B:$B,">="&$B$3,Expenses!$B:$B,"<="&$D$3),0)`)
        .setNumberFormat('$#,##0.00');
    }
    
    // Make sure helper columns are hidden
    dashboardSheet.hideColumns(helperStartCol, 2);
    
    SpreadsheetApp.flush();
    
    logInfo('refreshDashboardExpenseBreakdown', 'Helper columns updated', { 
      categoryCount: categories.length 
    });
    
    return { success: true };
    
  } catch (error) {
    logError('refreshDashboardExpenseBreakdown', 'Failed to refresh', error.message);
    return { success: false, error: error.message };
  }
}

/**
 * Refreshes all Dashboard formulas to fix ghost reference bug
 * ONLY refreshes cells with formulas, preserves text/labels
 */
function refreshDashboardFormulas() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const dashboard = ss.getSheetByName('Dashboard');
    
    if (!dashboard) {
      SpreadsheetApp.getUi().alert('❌ Dashboard sheet not found');
      return { success: false, error: 'Dashboard not found' };
    }
    
    // Get the data range
    const lastRow = dashboard.getLastRow();
    const lastCol = dashboard.getLastColumn();
    
    if (lastRow === 0 || lastCol === 0) {
      SpreadsheetApp.getUi().alert('❌ Dashboard appears to be empty');
      return { success: false, error: 'Dashboard is empty' };
    }
    
    // Get all formulas
    const range = dashboard.getRange(1, 1, lastRow, lastCol);
    const formulas = range.getFormulas();
    
    // ✅ ONLY refresh cells that actually have formulas
    let formulaCount = 0;
    for (let row = 0; row < formulas.length; row++) {
      for (let col = 0; col < formulas[row].length; col++) {
        const formula = formulas[row][col];
        
        // Only process cells with actual formulas (start with =)
        if (formula && formula.startsWith('=')) {
          // Refresh this individual cell
          const cellRange = dashboard.getRange(row + 1, col + 1);
          cellRange.setFormula(formula);
          formulaCount++;
        }
      }
    }
    
    if (formulaCount === 0) {
      SpreadsheetApp.getUi().alert('❌ No formulas found on Dashboard');
      return { success: false, error: 'No formulas found' };
    }
    
    // Force recalculation
    SpreadsheetApp.flush();
    
    SpreadsheetApp.getActiveSpreadsheet().toast(
      `✅ Refreshed ${formulaCount} formulas on Dashboard!`,
      'Success',
      3
    );
    
    logInfo('refreshDashboardFormulas', 'Dashboard formulas refreshed', { 
      formulaCount: formulaCount 
    });
    
    return { success: true, count: formulaCount };
    
  } catch (error) {
    logError('refreshDashboardFormulas', 'Failed to refresh formulas', error.message);
    SpreadsheetApp.getUi().alert('❌ Error refreshing formulas: ' + error.message);
    return { success: false, error: error.message };
  }
  /**
 * Refreshes ALL dashboard sections (called from menu)
 */
function refreshDashboard() {
  try {
    // Refresh expense categories
    const result = refreshDashboardExpenseBreakdown();
    
    if (result.success) {
      SpreadsheetApp.getActiveSpreadsheet().toast(
        '✅ Dashboard refreshed successfully!',
        'Success',
        3
      );
    } else {
      SpreadsheetApp.getUi().alert('❌ Error: ' + result.error);
    }
    
    return result;
    
  } catch (error) {
    logError('refreshDashboard', 'Failed to refresh dashboard', error.message);
    SpreadsheetApp.getUi().alert('❌ Error refreshing dashboard: ' + error.message);
    return { success: false, error: error.message };
  }
}
}