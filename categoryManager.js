/**
 * ═══════════════════════════════════════════════════════════════════
 * CATEGORY MANAGER - Manage Income and Expense Categories with Deductibility
 * ═══════════════════════════════════════════════════════════════════
 */

/**
 * Shows Category Manager sidebar
 */
function showCategoryManager() {
  const html = HtmlService.createTemplateFromFile('CategoryManager')
    .evaluate()
    .setTitle('Manage Categories')
    .setWidth(550);
  SpreadsheetApp.getUi().showSidebar(html);
  logDebug('showCategoryManager', 'Category Manager sidebar opened');
}

/**
 * Gets all categories with deductibility percentages
 */
function getAllCategories() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const categoriesSheet = ss.getSheetByName('Categories');
    
    if (!categoriesSheet) {
      return { success: false, error: 'Categories sheet not found' };
    }
    
    // Get income sources (column B)
    const incomeSources = categoriesSheet.getRange('B3:B20').getValues()
      .flat()
      .filter(v => v !== '');
    
    // Get expense categories WITH deductibility (columns C and D)
    const expenseData = categoriesSheet.getRange('C3:D20').getValues();
    const expenseCategories = [];
    
    expenseData.forEach(row => {
      const name = row[0];
      const deductibility = parseFloat(row[1]) || 100; // Default 100% if not set
      
      if (name && name !== '') {
        expenseCategories.push({
          name: name,
          deductibility: deductibility
        });
      }
    });
    
    return {
      success: true,
      incomeSources: incomeSources,
      expenseCategories: expenseCategories
    };
  } catch (error) {
    logError('getAllCategories', 'Failed to get categories', error.message);
    return { success: false, error: error.message };
  }
}

/**
 * Saves updated categories (AUTO-ALPHABETIZED + AUTO-REFRESHES DASHBOARD & BUDGET)
 */
function saveCategories(categoriesData) {
  try {
    logInfo('saveCategories', 'Saving categories');
    
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const categoriesSheet = ss.getSheetByName('Categories');
    
    if (!categoriesSheet) {
      return { success: false, error: 'Categories sheet not found' };
    }
    
    // Clear existing categories (keep headers)
    categoriesSheet.getRange('B3:B30').clearContent();
    categoriesSheet.getRange('C3:D30').clearContent();
    
    // Save income sources (ALPHABETIZED)
    if (categoriesData.incomeSources && categoriesData.incomeSources.length > 0) {
      const incomeData = categoriesData.incomeSources
        .filter(s => s.trim() !== '')
        .map(s => s.trim())
        .sort((a, b) => a.localeCompare(b)) // ALPHABETIZE
        .map(s => [s]);
      if (incomeData.length > 0) {
        categoriesSheet.getRange(3, 2, incomeData.length, 1).setValues(incomeData);
        
        // Format income column
        categoriesSheet.getRange(3, 2, incomeData.length, 1)
          .setBackground('#f0fdf4')
          .setFontWeight('bold');
      }
    }
    
    // Save expense categories WITH deductibility (ALPHABETIZED)
    if (categoriesData.expenseCategories && categoriesData.expenseCategories.length > 0) {
      const expenseData = categoriesData.expenseCategories
        .filter(c => c.name && c.name.trim() !== '')
        .map(c => ({
          name: c.name.trim(),
          deductibility: Math.min(100, Math.max(0, parseFloat(c.deductibility) || 100))
        }))
        .sort((a, b) => a.name.localeCompare(b.name)) // ALPHABETIZE
        .map(c => [c.name, c.deductibility]);
      
      if (expenseData.length > 0) {
        categoriesSheet.getRange(3, 3, expenseData.length, 2).setValues(expenseData);
        
        // Format category names (column C)
        categoriesSheet.getRange(3, 3, expenseData.length, 1)
          .setBackground('#fef2f2')
          .setFontWeight('bold');
        
        // Format deductibility percentages (column D)
        categoriesSheet.getRange(3, 4, expenseData.length, 1)
          .setNumberFormat('0"%"')
          .setHorizontalAlignment('center')
          .setFontWeight('bold')
          .setBackground('#fff7ed');
      }
    }
    
    SpreadsheetApp.flush();
    
    // ✅ AUTO-SYNC BUDGET CATEGORIES
    logInfo('saveCategories', 'Auto-syncing budget');
    refreshBudgetCategories();
    
    // ✅ AUTO-REFRESH DASHBOARD EXPENSE BREAKDOWN
    logInfo('saveCategories', 'Auto-refreshing dashboard');
    refreshDashboardExpenseBreakdown();
    
    logInfo('saveCategories', 'Categories saved, alphabetized, budget & dashboard synced', {
      incomeCount: categoriesData.incomeSources.length,
      expenseCount: categoriesData.expenseCategories.length
    });
    
    return {
      success: true,
      message: 'Categories saved! Budget & Dashboard updated automatically.'
    };
    
  } catch (error) {
    logError('saveCategories', 'Failed to save categories', error.message);
    return { success: false, error: 'System error: ' + error.message };
  }
}