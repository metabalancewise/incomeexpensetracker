/**
 * ═══════════════════════════════════════════════════════════════════
 * INCOME & EXPENSE TRACKER - MAIN SCRIPT (Code.gs)
 * Professional automated bookkeeping for solopreneurs
 * ═══════════════════════════════════════════════════════════════════
 * 
 * HOW TO INSTALL:
 * 1. Create a new Google Sheet
 * 2. Go to Extensions > Apps Script
 * 3. Create these files in order:
 *    - Code.gs (this file)
 *    - SheetSetup.gs (sheet creation)
 *    - QuickEntry.gs (single entry backend)
 *    - QuickEntry.html (single entry UI)
 *    - BulkEntry.gs (bulk entry backend)
 *    - BulkEntry.html (bulk entry UI)
 *    - ImportTemplate.gs (import backend)
 *    - ImportTemplate.html (import UI)
 * 4. Run initializeTracker() function
 * 5. Refresh your Google Sheet
 * 6. Use the custom menu!
 */

/**
 * TEMPLATE PREPARATION - Run this ONCE to create your shareable template
 * This sets up the welcome sheet so customers see it immediately
 */
function prepareTemplateForDistribution() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  
  // Delete all sheets except Sheet1
  const sheets = ss.getSheets();
  sheets.forEach(function(sheet) {
    if (sheet.getName() !== 'Sheet1') {
      try {
        ss.deleteSheet(sheet);
      } catch (e) {
        console.log('Could not delete: ' + sheet.getName());
      }
    }
  });
  
  // Create the welcome sheet on Sheet1
  createWelcomeSheet();
  
  // Flush to ensure everything is saved
  SpreadsheetApp.flush();
  
  // Success message
  SpreadsheetApp.getUi().alert(
    '✅ Template Ready!',
    'Your template is now ready for distribution.\n\n' +
    'The "🚀 START HERE" sheet is visible and ready.\n\n' +
    'Share this spreadsheet with customers and they will see the welcome instructions immediately.',
    SpreadsheetApp.getUi().ButtonSet.OK
  );
  
  logInfo('prepareTemplateForDistribution', 'Template prepared for distribution');
}

/**
 * Shows first-time setup screen (ONLY if licensed)
 */
function showFirstTimeSetup() {
  if (!checkLicenseOrPrompt()) return;
  
  const html = HtmlService.createTemplateFromFile('FirstTimeSetup')
    .evaluate()
    .setWidth(750)
    .setHeight(750);
  SpreadsheetApp.getUi().showModalDialog(html, 'Welcome to Your Income & Expense Tracker');
  logDebug('showFirstTimeSetup', 'First-time setup screen opened');
}

/**
 * Runs when user makes a copy or first opens the sheet
 */
function onInstall(e) {
  onOpen(e);
  
  // Also try to create welcome sheet directly
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheets = ss.getSheets();
    
    if (sheets.length === 1 && !ss.getSheetByName('Dashboard')) {
      createWelcomeSheet();
    }
  } catch (error) {
    console.log('onInstall error: ' + error.message);
  }
}

/**
 * Creates custom menu when spreadsheet opens (NO LICENSE CHECK - ETSY VERSION)
 */
function onOpen() {
  const ui = SpreadsheetApp.getUi();
  
  // Full menu - no license required for Etsy version
  ui.createMenu('💰 Tracker')
    .addItem('⚡ Quick Entry', 'showQuickEntryDialog')
    .addItem('📋 Bulk Entry', 'showBulkEntryDialog')
    .addItem('📁 Import Transactions', 'showImportDialog')
    .addSeparator()
    .addItem('📊 Change Dashboard Dates', 'showChangeDashboardDatesDialog')
    .addItem('💵 Set Budget', 'showSetBudgetDialog')
    .addSeparator()
    .addSubMenu(ui.createMenu('📈 Reports')
      .addItem('P&L Statement', 'showPLReportDialog')
      .addItem('Category Breakdown', 'showCategoryBreakdownDialog')
      .addItem('Transaction Details', 'showTransactionDetailsDialog')
      .addItem('Tax Summary', 'showTaxSummaryDialog'))
    .addSeparator()
    .addSubMenu(ui.createMenu('⚙️ Settings')
      .addItem('🏢 Business Information', 'showBusinessInfoDialog')
      .addItem('🏷️ Manage Categories', 'showCategoryManagerDialog')
      .addItem('🔄 Sync Budget Categories', 'refreshBudgetCategories')
      .addItem('📦 Archive Year', 'showArchiveDialog')
      .addItem('🎯 First-Time Setup', 'runFirstTimeSetup'))
    .addSeparator()
    .addItem('🔄 Refresh Dashboard Formulas', 'refreshDashboard')
    .addItem('🔄 Refresh Expense Categories', 'refreshDashboardExpenseBreakdown')
    .addToUi();
  
  logInfo('onOpen', 'Menu created (Etsy version - no license check)');
}



/**
 * Runs when the add-on/script is first installed
 * Shows setup menu immediately for new users
 */
function onInstall(e) {
  onOpen(e);
  // Show setup menu immediately for first-time users
  showFirstTimeSetup();
}

/**
 * Shows setup wizard for new users
 */
function showSetupWizard() {
  const html = HtmlService.createTemplateFromFile('SetupWizard')
    .evaluate()
    .setWidth(650)
    .setHeight(600);
  SpreadsheetApp.getUi().showModalDialog(html, 'Setup Your Tracker');
  logDebug('showSetupWizard', 'Setup wizard opened');
}

/**
 * Shows business settings dialog
 */
function showBusinessSettings() {
  const html = HtmlService.createHtmlOutputFromFile('BusinessSettings')
    .setWidth(500)
    .setHeight(600);
  SpreadsheetApp.getUi().showModalDialog(html, '🏢 Business Information');
  logDebug('showBusinessSettings', 'Business settings dialog opened');
}

/**
 * Shows category manager dialog
 */
function showCategoryManager() {
  const html = HtmlService.createHtmlOutputFromFile('CategoryManager')
    .setWidth(700)
    .setHeight(600);
  SpreadsheetApp.getUi().showModalDialog(html, '🏷️ Manage Categories');
  logDebug('showCategoryManager', 'Category manager dialog opened');
}

/**
 * Marks setup as complete
 */
function markSetupComplete() {
  try {
    const props = PropertiesService.getDocumentProperties();
    props.setProperty('setupComplete', 'true');
    logInfo('markSetupComplete', 'Setup marked as complete');
    return { success: true };
  } catch (error) {
    logError('markSetupComplete', 'Failed to mark setup complete', error.message);
    return { success: false, error: error.message };
  }
}

/**
 * Refreshes the dashboard
 */
function refreshDashboard() {
  updateDashboardStats();
  SpreadsheetApp.getActiveSpreadsheet().toast('✅ Dashboard refreshed', 'Success', 3);
  logDebug('refreshDashboard', 'Dashboard manually refreshed');
}

/**
 * Updates all dashboard statistics
 */
function updateDashboardStats() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const dashboard = ss.getSheetByName('Dashboard');
  
  if (!dashboard) {
    throw new Error('Dashboard sheet not found');
  }
  
  // Dashboard will auto-update via formulas
  // This function can trigger recalculation if needed
  SpreadsheetApp.flush();
  
  logDebug('updateDashboardStats', 'Dashboard stats updated');
}

/**
 * Gets categories for dropdown menus (CORRECTED - Skips headers)
 */
function getCategoriesForDropdown() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const categoriesSheet = ss.getSheetByName('Categories');
    
    if (!categoriesSheet) {
      return {
        success: true,
        incomeSources: ['Client Services', 'Product Sales', 'Consulting', 'Other'],
        expenseCategories: ['Software', 'Marketing', 'Office Supplies', 'Travel', 'Other'],
        incomeSourceNames: [],
        vendorNames: []
      };
    }
    
    // Read from ROW 3 onwards (skip row 1 = main header, row 2 = column headers)
    const incomeSources = categoriesSheet.getRange('B3:B50').getValues()
      .flat()
      .filter(v => v !== '' && v !== null);
    
    const expenseCategories = categoriesSheet.getRange('C3:C50').getValues()
      .flat()
      .filter(v => v !== '' && v !== null);
    
    // Get saved income source names and vendor names
    const incomeSourceNames = categoriesSheet.getRange('E3:E100').getValues()
      .flat()
      .filter(v => v !== '' && v !== null);
    
    const vendorNames = categoriesSheet.getRange('F3:F100').getValues()
      .flat()
      .filter(v => v !== '' && v !== null);
    
    logDebug('getCategoriesForDropdown', 'Categories retrieved', {
      incomeCount: incomeSources.length,
      expenseCount: expenseCategories.length
    });
    
    return {
      success: true,
      incomeSources: incomeSources.length > 0 ? incomeSources : ['Client Services'],
      expenseCategories: expenseCategories.length > 0 ? expenseCategories : ['Software'],
      incomeSourceNames: incomeSourceNames,
      vendorNames: vendorNames
    };
    
  } catch (error) {
    logError('getCategoriesForDropdown', 'Failed to get categories', error.message);
    return {
      success: true,
      incomeSources: ['Client Services', 'Product Sales'],
      expenseCategories: ['Software', 'Marketing', 'Office Supplies'],
      incomeSourceNames: [],
      vendorNames: []
    };
  }
}

/**
 * Saves a new source/vendor name to Categories sheet (AUTO-ALPHABETIZED)
 */
function saveSourceOrVendor(name, type) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const categoriesSheet = ss.getSheetByName('Categories');
    
    if (!categoriesSheet) {
      return { success: false, error: 'Categories sheet not found' };
    }
    
    const column = type === 'income' ? 4 : 5; // D for income, E for expenses
    const existingValues = categoriesSheet.getRange(3, column, 100, 1).getValues().flat().filter(v => v !== '');
    
    // Check if already exists
    if (existingValues.includes(name)) {
      return { success: true, message: 'Already exists' };
    }
    
    // Add to list and alphabetize
    existingValues.push(name);
    existingValues.sort((a, b) => a.localeCompare(b)); // ALPHABETIZE
    
    // Clear the column first (from row 3 down)
    categoriesSheet.getRange(3, column, 100, 1).clearContent();
    
    // Write back alphabetized list
    if (existingValues.length > 0) {
      const sortedData = existingValues.map(v => [v]);
      categoriesSheet.getRange(3, column, sortedData.length, 1).setValues(sortedData);
    }
    
    logDebug('saveSourceOrVendor', `Saved and alphabetized ${type} name: ${name}`);
    return { success: true, message: 'Saved and alphabetized' };
    
  } catch (error) {
    logError('saveSourceOrVendor', 'Failed to save source/vendor', error.message);
    return { success: false, error: error.message };
  }
}
/**
 * Validates transaction data
 */
function validateTransaction(data) {
  const errors = [];
  
  if (!data.date) {
    errors.push('Date is required');
  }
  
  if (!data.sourceName || data.sourceName.trim() === '') {
    errors.push('Source/Vendor name is required');
  }
  
  if (!data.amount || parseFloat(data.amount) <= 0) {
    errors.push('Amount must be greater than 0');
  }
  
  if (!data.category || data.category.trim() === '') {
    errors.push('Category is required');
  }
  
  if (!data.type || (data.type !== 'income' && data.type !== 'expense')) {
    errors.push('Type must be income or expense');
  }
  
  return {
    isValid: errors.length === 0,
    errors: errors
  };
}

/**
 * Formats date for display
 */
function formatDate(date) {
  if (typeof date === 'string') {
    date = new Date(date);
  }
  return Utilities.formatDate(date, Session.getScriptTimeZone(), 'MMMM yyyy');
}

/**
 * Gets current month/year for filtering
 */
function getCurrentMonthYear() {
  return formatDate(new Date());
}

// ═══════════════════════════════════════════════════════════════════
// LOGGING FUNCTIONS
// ═══════════════════════════════════════════════════════════════════

function logInfo(funcName, message, data = null) {
  console.info(`[INFO] ${funcName}: ${message}`, data || '');
}

function logDebug(funcName, message, data = null) {
  console.log(`[DEBUG] ${funcName}: ${message}`, data || '');
}

function logError(funcName, message, error = null) {
  console.error(`[ERROR] ${funcName}: ${message}`, error || '');
}

function logWarning(funcName, message, data = null) {
  console.warn(`[WARNING] ${funcName}: ${message}`, data || '');
}

// ═══════════════════════════════════════════════════════════════════
// UTILITY FUNCTIONS
// ═══════════════════════════════════════════════════════════════════

/**
 * Generates unique ID
 */
function generateUniqueId() {
  return Utilities.getUuid();
}

/**
 * Gets current user email
 */
function getCurrentUser() {
  return Session.getEffectiveUser().getEmail();
}

/**
 * Formats currency
 */
function formatCurrency(amount) {
  return '$' + parseFloat(amount).toFixed(2);
}

/**
 * Include HTML partials (for HTML files)
 */
function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}
/**
 * TEST FUNCTION - Add this to your Code.gs temporarily
 * This will help us debug the CSV parsing
 */
function testCSVParsing() {
  // Paste your actual CSV content here between the backticks
  const testCSV = `Date,Name,Amount,Notes
1/15/25,YouTube AdSense,-235.54,
2/20/25,Amazon Associates,88.43,
3/5/25,Canva Pro Subscription,-14.99,
3/17/25,Video Editor,-450,Project X editing`;
  
  const lines = testCSV.split('\n').filter(line => line.trim() !== '');
  
  Logger.log('Total lines: ' + lines.length);
  
  lines.forEach((line, index) => {
    Logger.log(`Line ${index}: ${line}`);
    
    if (index > 0) { // Skip header
      const values = parseCSVLine(line);
      Logger.log(`  Parsed into ${values.length} values: [${values.join(' | ')}]`);
    }
  });
  
  Logger.log('\n\nNow testing full import logic...\n');
  
  const result = processUploadedCSV(testCSV);
  
  Logger.log('Result: ' + JSON.stringify(result, null, 2));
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
function showCategoryBreakdown() {
  const html = HtmlService.createHtmlOutputFromFile('CategoryBreakdownSelector')  // ← NEW NAME
    .setWidth(450)
    .setHeight(400);
  SpreadsheetApp.getUi().showModalDialog(html, '📈 Category Breakdown Report');
  logDebug('showCategoryBreakdown', 'Category breakdown selector opened');
}

/**
 * Opens help dialog for creating dashboard buttons
 */
function showDashboardButtonHelp() {
  const html = HtmlService.createHtmlOutput(`
    <style>
      body { font-family: Arial; padding: 20px; }
      h2 { color: #4db8a8; }
      .step { margin: 15px 0; padding: 10px; background: #f0fdf4; border-left: 4px solid #4db8a8; }
      code { background: #e5e7eb; padding: 2px 6px; border-radius: 3px; }
    </style>
    <h2>How to Add Clickable Buttons to Dashboard</h2>
    
    <div class="step">
      <strong>Step 1:</strong> Go to your Dashboard tab
    </div>
    
    <div class="step">
      <strong>Step 2:</strong> Click <strong>Insert > Drawing > New</strong>
    </div>
    
    <div class="step">
      <strong>Step 3:</strong> Create a button shape:
      <ul>
        <li>Click the Shapes icon</li>
        <li>Choose a rectangle or rounded rectangle</li>
        <li>Add text (e.g., "Quick Entry")</li>
        <li>Style with colors</li>
        <li>Click "Save and Close"</li>
      </ul>
    </div>
    
    <div class="step">
      <strong>Step 4:</strong> Assign the script:
      <ul>
        <li>Click the drawing you just created</li>
        <li>Click the 3 dots (⋮) in top-right</li>
        <li>Select "Assign script"</li>
        <li>Enter one of these function names:</li>
      </ul>
      <ul style="margin-left: 20px;">
        <li><code>showQuickEntry</code> - Opens Quick Entry</li>
        <li><code>showBulkEntry</code> - Opens Bulk Entry</li>
        <li><code>showImportTemplate</code> - Opens Import</li>
        <li><code>showBusinessSettings</code> - Opens Settings</li>
        <li><code>showCategoryManager</code> - Opens Categories</li>
        <li><code>refreshDashboard</code> - Refreshes data</li>
      </ul>
    </div>
    
    <div class="step">
      <strong>Step 5:</strong> Click "OK" and test your button!
    </div>
    
    <p style="color: #6b7280; font-style: italic;">
      💡 Tip: Create multiple buttons and arrange them nicely in the Quick Actions area (E11:H15)
    </p>
  `).setWidth(500).setHeight(600);
  
  SpreadsheetApp.getUi().showModalDialog(html, '🎨 Dashboard Button Guide');
}
/**
 * Creates actual clickable buttons on Dashboard using Sheets API
 */
function createDashboardButtonsAdvanced() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const dashboard = ss.getSheetByName('Dashboard');
    
    if (!dashboard) {
      SpreadsheetApp.getUi().alert('Dashboard sheet not found. Please run Initial Setup first.');
      return;
    }
    
    // Get the sheet ID for API calls
    const sheetId = dashboard.getSheetId();
    
    // Brand colors
    const brandTeal = { red: 0.302, green: 0.722, blue: 0.659 }; // #4db8a8
    const brandOrange = { red: 0.969, green: 0.580, blue: 0.114 }; // #f7941d
    const neutralGray = { red: 0.420, green: 0.467, blue: 0.502 }; // #6b7280
    const white = { red: 1, green: 1, blue: 1 };
    
    // Clear existing buttons in the area
    dashboard.getRange('E11:H16').clearContent();
    
    // Style the button cells first
    styleButtonCell(dashboard, 'E11:F11', '➕ QUICK ENTRY', brandTeal, 45);
    styleButtonCell(dashboard, 'G11:H11', '📋 BULK ENTRY', brandTeal, 45);
    styleButtonCell(dashboard, 'E12:F12', '📥 IMPORT', brandOrange, 45);
    styleButtonCell(dashboard, 'G12:H12', '📊 REPORTS', brandOrange, 45);
    styleButtonCell(dashboard, 'E13:F13', '⚙️ SETTINGS', neutralGray, 45);
    styleButtonCell(dashboard, 'G13:H13', '🏷️ CATEGORIES', neutralGray, 45);
    
    // Add instruction
    dashboard.getRange('E15:H15').merge()
      .setValue('💡 TIP: Click the buttons above or use the 💰 Tracker menu')
      .setFontSize(10)
      .setFontStyle('italic')
      .setFontColor('#6b7280')
      .setHorizontalAlignment('center')
      .setBackground('#f9fafb')
      .setWrap(true);
    dashboard.setRowHeight(15, 30);
    
    // Create checkboxes as clickable triggers (workaround)
    createButtonCheckbox(dashboard, 'E11', 'showQuickEntry');
    createButtonCheckbox(dashboard, 'G11', 'showBulkEntry');
    createButtonCheckbox(dashboard, 'E12', 'showImportTemplate');
    createButtonCheckbox(dashboard, 'G12', 'showDashboardReportsMenu');
    createButtonCheckbox(dashboard, 'E13', 'showBusinessSettings');
    createButtonCheckbox(dashboard, 'G13', 'showCategoryManager');
    
    SpreadsheetApp.flush();
    
    logInfo('createDashboardButtonsAdvanced', 'Dashboard buttons created');
    
    SpreadsheetApp.getUi().alert(
      '✅ Dashboard Buttons Created!\n\n' +
      'Your dashboard now has 6 styled buttons:\n\n' +
      '• Quick Entry (Teal)\n' +
      '• Bulk Entry (Teal)\n' +
      '• Import (Orange)\n' +
      '• Reports (Orange)\n' +
      '• Settings (Gray)\n' +
      '• Categories (Gray)\n\n' +
      'Note: For true clickable buttons, you\'ll need to add drawings manually.\n' +
      'Use the 💰 Tracker menu for full functionality!'
    );
    
  } catch (error) {
    logError('createDashboardButtonsAdvanced', 'Failed to create buttons', error.message);
    SpreadsheetApp.getUi().alert('❌ Error: ' + error.message);
  }
}

/**
 * Helper: Styles a button cell
 */
function styleButtonCell(sheet, range, text, colorObj, height) {
  const cell = sheet.getRange(range);
  
  // Convert color object to hex if needed
  let bgColor;
  if (typeof colorObj === 'string') {
    bgColor = colorObj;
  } else {
    bgColor = rgbToHex(colorObj);
  }
  
  cell.merge()
    .setValue(text)
    .setBackground(bgColor)
    .setFontColor('#ffffff')
    .setFontWeight('bold')
    .setFontSize(13)
    .setHorizontalAlignment('center')
    .setVerticalAlignment('middle')
    .setBorder(true, true, true, true, false, false, bgColor, SpreadsheetApp.BorderStyle.SOLID_MEDIUM);
  
  // Set row height for first cell in range
  const row = cell.getRow();
  sheet.setRowHeight(row, height);
}

/**
 * Helper: Converts RGB object to hex
 */
function rgbToHex(rgb) {
  const r = Math.round(rgb.red * 255).toString(16).padStart(2, '0');
  const g = Math.round(rgb.green * 255).toString(16).padStart(2, '0');
  const b = Math.round(rgb.blue * 255).toString(16).padStart(2, '0');
  return '#' + r + g + b;
}

/**
 * Helper: Creates a hidden checkbox trigger (workaround for clickable cells)
 */
function createButtonCheckbox(sheet, cellAddress, functionName) {
  // This is a placeholder - Google Sheets doesn't support this via Apps Script
  // Users will need to use the menu or manually add drawings
  logDebug('createButtonCheckbox', `Button cell ${cellAddress} styled for ${functionName}`);
}

/**
 * Shows reports submenu from dashboard button
 */
function showDashboardReportsMenu() {
  const html = HtmlService.createHtmlOutput(`
    <style>
      body { 
        font-family: Arial, sans-serif; 
        margin: 0;
        padding: 20px;
        background: #f9fafb;
      }
      h2 {
        color: #4db8a8;
        margin-top: 0;
        text-align: center;
      }
      .button-container {
        display: flex;
        flex-direction: column;
        gap: 12px;
        margin-top: 20px;
      }
      button {
        padding: 16px;
        border: none;
        border-radius: 8px;
        font-size: 15px;
        font-weight: 600;
        cursor: pointer;
        transition: transform 0.2s;
        color: white;
      }
      button:hover {
        transform: translateY(-2px);
      }
      .btn-1 { background: linear-gradient(135deg, #4db8a8 0%, #3a9688 100%); }
      .btn-2 { background: linear-gradient(135deg, #f7941d 0%, #e68519 100%); }
      .btn-3 { background: linear-gradient(135deg, #667eea 0%, #764ba2 100%); }
      .btn-cancel { background: #e5e7eb; color: #374151; }
    </style>
    <h2>📊 Select a Report</h2>
    <div class="button-container">
      <button class="btn-1" onclick="runReport('pl')">💰 Profit & Loss Statement</button>
      <button class="btn-2" onclick="runReport('category')">📈 Category Breakdown</button>
      <button class="btn-3" onclick="runReport('detail')">📝 Transaction Details</button>
      <button class="btn-cancel" onclick="google.script.host.close()">Cancel</button>
    </div>
    <script>
      function runReport(type) {
        if (type === 'pl') {
          google.script.run.showProfitLossReport();
        } else if (type === 'category') {
          google.script.run.showCategoryBreakdown();
        } else if (type === 'detail') {
          google.script.run.showDetailReport();
        }
        google.script.host.close();
      }
    </script>
  `).setWidth(350).setHeight(300);
  
  SpreadsheetApp.getUi().showModalDialog(html, 'Reports Menu');
}
/**
 * Shows reports menu (for dashboard Reports button)
 */
function showReportsMenu() {
  const html = HtmlService.createHtmlOutput(`
    <style>
      body { 
        font-family: Arial, sans-serif; 
        margin: 0;
        padding: 20px;
        background: #f9fafb;
      }
      h2 {
        color: #4db8a8;
        margin: 0 0 20px 0;
        text-align: center;
      }
      .button-container {
        display: flex;
        flex-direction: column;
        gap: 12px;
      }
      button {
        padding: 18px;
        border: none;
        border-radius: 8px;
        font-size: 15px;
        font-weight: 600;
        cursor: pointer;
        transition: all 0.2s;
        color: white;
        box-shadow: 0 2px 4px rgba(0,0,0,0.1);
      }
      button:hover {
        transform: translateY(-2px);
        box-shadow: 0 4px 8px rgba(0,0,0,0.15);
      }
      .btn-1 { background: linear-gradient(135deg, #4db8a8 0%, #3a9688 100%); }
      .btn-2 { background: linear-gradient(135deg, #f7941d 0%, #e68519 100%); }
      .btn-3 { background: linear-gradient(135deg, #667eea 0%, #764ba2 100%); }
      .btn-cancel { 
        background: #e5e7eb; 
        color: #374151;
        margin-top: 10px;
      }
    </style>
    <h2>📊 Generate Report</h2>
    <div class="button-container">
      <button class="btn-1" onclick="runReport('pl')">💰 Profit & Loss Statement</button>
      <button class="btn-2" onclick="runReport('category')">📈 Category Breakdown</button>
      <button class="btn-3" onclick="runReport('detail')">📝 Transaction Details</button>
      <button class="btn-cancel" onclick="google.script.host.close()">Cancel</button>
    </div>
    <script>
      function runReport(type) {
        if (type === 'pl') {
          google.script.run.showProfitLossReport();
        } else if (type === 'category') {
          google.script.run.showCategoryBreakdown();
        } else if (type === 'detail') {
          google.script.run.showDetailReport();
        }
        google.script.host.close();
      }
    </script>
  `).setWidth(350).setHeight(320);
  
  SpreadsheetApp.getUi().showModalDialog(html, '📊 Reports Menu');
}
/**
 * Shows reports menu (for dashboard Reports button)
 */
function showReportsMenu() {
  const html = HtmlService.createHtmlOutput(`
    <style>
      body { 
        font-family: Arial, sans-serif; 
        margin: 0;
        padding: 20px;
        background: #f9fafb;
      }
      h2 {
        color: #4db8a8;
        margin: 0 0 20px 0;
        text-align: center;
      }
      .button-container {
        display: flex;
        flex-direction: column;
        gap: 12px;
      }
      button {
        padding: 18px;
        border: none;
        border-radius: 8px;
        font-size: 15px;
        font-weight: 600;
        cursor: pointer;
        transition: all 0.2s;
        color: white;
        box-shadow: 0 2px 4px rgba(0,0,0,0.1);
      }
      button:hover {
        transform: translateY(-2px);
        box-shadow: 0 4px 8px rgba(0,0,0,0.15);
      }
      .btn-1 { background: linear-gradient(135deg, #4db8a8 0%, #3a9688 100%); }
      .btn-2 { background: linear-gradient(135deg, #f7941d 0%, #e68519 100%); }
      .btn-3 { background: linear-gradient(135deg, #667eea 0%, #764ba2 100%); }
      .btn-cancel { 
        background: #e5e7eb; 
        color: #374151;
        margin-top: 10px;
      }
    </style>
    <h2>📊 Generate Report</h2>
    <div class="button-container">
      <button class="btn-1" onclick="runReport('pl')">💰 Profit & Loss Statement</button>
      <button class="btn-2" onclick="runReport('category')">📈 Category Breakdown</button>
      <button class="btn-3" onclick="runReport('detail')">📝 Transaction Details</button>
      <button class="btn-cancel" onclick="google.script.host.close()">Cancel</button>
    </div>
    <script>
      function runReport(type) {
        if (type === 'pl') {
          google.script.run.showProfitLossReport();
        } else if (type === 'category') {
          google.script.run.showCategoryBreakdown();
        } else if (type === 'detail') {
          google.script.run.showDetailReport();
        }
        google.script.host.close();
      }
    </script>
  `).setWidth(350).setHeight(320);
  
  SpreadsheetApp.getUi().showModalDialog(html, '📊 Reports Menu');
  logDebug('showReportsMenu', 'Reports menu opened');
}
/**
 * Shows date range selector for dashboard
 */
function showDashboardDateSelector() {
  const html = HtmlService.createHtmlOutputFromFile('DashboardDateSelector')
    .setWidth(400)
    .setHeight(550);
  SpreadsheetApp.getUi().showModalDialog(html, '📅 Dashboard Date Range');
  logDebug('showDashboardDateSelector', 'Date range selector opened');
}

/**
 * Updates the dashboard date range (FIXED for timezone issues)
 */
function setDashboardDateRange(startDate, endDate) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const dashboard = ss.getSheetByName('Dashboard');
    
    if (!dashboard) {
      return { success: false, error: 'Dashboard not found' };
    }
    
    // Parse dates correctly to avoid timezone issues
    // The dates come in as "YYYY-MM-DD" strings
    const startParts = startDate.split('-');
    const endParts = endDate.split('-');
    
    // Create dates at noon to avoid timezone shifting
    const start = new Date(
      parseInt(startParts[0]), 
      parseInt(startParts[1]) - 1, 
      parseInt(startParts[2]),
      12, 0, 0 // Set to noon to avoid timezone issues
    );
    
    const end = new Date(
      parseInt(endParts[0]), 
      parseInt(endParts[1]) - 1, 
      parseInt(endParts[2]),
      12, 0, 0 // Set to noon to avoid timezone issues
    );
    
    // Update cells B3 (start date) and D3 (end date)
    dashboard.getRange('B3').setValue(start);
    dashboard.getRange('D3').setValue(end);
    
    // Refresh dashboard
    SpreadsheetApp.flush();
    
    const startStr = Utilities.formatDate(start, Session.getScriptTimeZone(), 'MM/dd/yyyy');
    const endStr = Utilities.formatDate(end, Session.getScriptTimeZone(), 'MM/dd/yyyy');
    
    SpreadsheetApp.getActiveSpreadsheet().toast('✅ Dashboard updated: ' + startStr + ' to ' + endStr, 'Success', 3);
    
    logInfo('setDashboardDateRange', 'Dashboard date range updated', { startDate: startStr, endDate: endStr });
    return { success: true };
    
  } catch (error) {
    logError('setDashboardDateRange', 'Failed to update date range', error.message);
    return { success: false, error: error.message };
  }
}

/**
 * Updates the dashboard month value
 */
function setDashboardMonth(monthYear) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const dashboard = ss.getSheetByName('Dashboard');
    
    if (!dashboard) {
      return { success: false, error: 'Dashboard not found' };
    }
    
    // Update cell B3 with selected month
    dashboard.getRange('B3').setValue(monthYear);
    
    // Refresh dashboard
    SpreadsheetApp.flush();
    
    SpreadsheetApp.getActiveSpreadsheet().toast('✅ Dashboard updated to ' + monthYear, 'Success', 3);
    
    logInfo('setDashboardMonth', 'Dashboard month updated', { month: monthYear });
    return { success: true };
    
  } catch (error) {
    logError('setDashboardMonth', 'Failed to update month', error.message);
    return { success: false, error: error.message };
  }
}

/**
 * Updates the dashboard month value
 */
function setDashboardMonth(monthYear) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const dashboard = ss.getSheetByName('Dashboard');
    
    if (!dashboard) {
      return { success: false, error: 'Dashboard not found' };
    }
    
    // Update cell B3 with selected month
    dashboard.getRange('B3').setValue(monthYear);
    
    // Refresh dashboard
    SpreadsheetApp.flush();
    
    SpreadsheetApp.getActiveSpreadsheet().toast('✅ Dashboard updated to ' + monthYear, 'Success', 3);
    
    logInfo('setDashboardMonth', 'Dashboard month updated', { month: monthYear });
    return { success: true };
    
  } catch (error) {
    logError('setDashboardMonth', 'Failed to update month', error.message);
    return { success: false, error: error.message };
  }
}
/**
 * Shows setup menu
 */
function showSetupMenu() {
  const html = HtmlService.createTemplateFromFile('SetupMenu')
    .evaluate()
    .setWidth(650)
    .setHeight(700);
  SpreadsheetApp.getUi().showModalDialog(html, '🚀 Setup & Configuration');
  logDebug('showSetupMenu', 'Setup menu opened');
}

/**
 * Sets up an individual sheet
 */
function setupIndividualSheet(sheetName) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    
    logInfo('setupIndividualSheet', 'Setting up individual sheet', { sheet: sheetName });
    
    switch(sheetName) {
      case 'Dashboard':
        createDashboardSheet(ss);
        break;
      case 'Categories':
        createCategoriesSheet(ss);
        break;
      case 'Income':
        createIncomeSheet(ss);
        break;
      case 'Expenses':
        createExpensesSheet(ss);
        break;
      case 'Monthly Summary':
        createMonthlySummarySheet(ss);
        break;
      default:
        return { success: false, error: 'Unknown sheet name: ' + sheetName };
    }
    
    SpreadsheetApp.flush();
    
    logInfo('setupIndividualSheet', 'Sheet setup completed', { sheet: sheetName });
    
    return {
      success: true,
      message: sheetName + ' sheet created successfully!'
    };
    
  } catch (error) {
    logError('setupIndividualSheet', 'Failed to setup sheet', error.message);
    return { success: false, error: error.message };
  }
}

/**
 * Refreshes all formulas without recreating sheets
 */
function refreshAllFormulas() {
  try {
    updateDashboardStats();
    SpreadsheetApp.flush();
    
    logInfo('refreshAllFormulas', 'All formulas refreshed');
    
    return {
      success: true,
      message: 'All formulas refreshed successfully!'
    };
    
  } catch (error) {
    logError('refreshAllFormulas', 'Failed to refresh formulas', error.message);
    return { success: false, error: error.message };
  }
}

function initializeTracker() {
  try {
    logInfo('initializeTracker', 'Starting initialization');
    
    // Create all sheets and clean up extras
    setupAllSheets();
    
    // Additional flush to be safe
    SpreadsheetApp.flush();
    Utilities.sleep(1000); // Give Google Sheets a moment to settle
    
    logInfo('initializeTracker', 'Sheets created, showing business settings');
    
    // Show business settings for configuration
    try {
      showBusinessSettings();
    } catch (e) {
      logWarning('initializeTracker', 'Could not show business settings: ' + e.message);
    }
    
    // Recreate menu
    try {
      onOpen();
    } catch (e) {
      logWarning('initializeTracker', 'Could not recreate menu: ' + e.message);
    }
    
    logInfo('initializeTracker', 'System initialized successfully');
    
    return { success: true, message: 'Setup completed successfully!' };
    
  } catch (error) {
    logError('initializeTracker', 'Setup failed', error.message);
    
    const errorMsg = 'Setup Error: ' + error.message + '\n\nThe sheets may have been created. Please refresh the page and check.';
    
    try {
      SpreadsheetApp.getUi().alert('❌ ' + errorMsg);
    } catch (e) {
      logError('initializeTracker', 'Could not show error alert', e.message);
    }
    
    return { success: false, error: error.message };
  }
}




/**
 * Generates a Category Breakdown report sheet
 */
function generateCategoryBreakdownSheet(startDate, endDate, type) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    
    // Get data
    const data = getCategoryBreakdown(startDate, endDate, type);
    
    // Create new sheet with timestamp
    const timestamp = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'MM-dd-yyyy HH:mm');
    const sheetName = 'Category Breakdown ' + timestamp;
    let reportSheet = ss.insertSheet(sheetName);
    
    // Brand colors
    const brandTeal = '#4db8a8';
    const incomeOrange = '#f7941d';
    const expenseRed = '#ef4444';
    
    let currentRow = 1;
    
    // Header
    reportSheet.getRange(currentRow, 1, 1, 3).merge()
      .setValue('📈 CATEGORY BREAKDOWN REPORT')
      .setBackground(brandTeal)
      .setFontColor('#ffffff')
      .setFontSize(18)
      .setFontWeight('bold')
      .setHorizontalAlignment('center')
      .setVerticalAlignment('middle');
    reportSheet.setRowHeight(currentRow, 50);
    currentRow++;
    
    // Date range
    const startStr = Utilities.formatDate(new Date(startDate), Session.getScriptTimeZone(), 'MM/dd/yyyy');
    const endStr = Utilities.formatDate(new Date(endDate), Session.getScriptTimeZone(), 'MM/dd/yyyy');
    
    reportSheet.getRange(currentRow, 1, 1, 3).merge()
      .setValue(startStr + ' to ' + endStr)
      .setFontSize(12)
      .setFontStyle('italic')
      .setHorizontalAlignment('center')
      .setFontColor('#6b7280');
    reportSheet.setRowHeight(currentRow, 25);
    currentRow++;
    
    // Blank row
    currentRow++;
    
    // Income Section
    if ((type === 'income' || type === 'both') && data.income.length > 0) {
      reportSheet.getRange(currentRow, 1, 1, 3).merge()
        .setValue('💰 INCOME BY SOURCE')
        .setBackground(incomeOrange)
        .setFontColor('#ffffff')
        .setFontSize(14)
        .setFontWeight('bold')
        .setHorizontalAlignment('center');
      reportSheet.setRowHeight(currentRow, 35);
      currentRow++;
      
      // Headers
      reportSheet.getRange(currentRow, 1).setValue('Source');
      reportSheet.getRange(currentRow, 2).setValue('Amount');
      reportSheet.getRange(currentRow, 3).setValue('% of Total');
      reportSheet.getRange(currentRow, 1, 1, 3)
        .setBackground('#fff7ed')
        .setFontWeight('bold')
        .setHorizontalAlignment('center');
      currentRow++;
      
      // Data
      let incomeTotal = 0;
      data.income.sort((a, b) => b.amount - a.amount);
      
      data.income.forEach(item => {
        if (item.amount > 0) {
          reportSheet.getRange(currentRow, 1).setValue(item.name);
          reportSheet.getRange(currentRow, 2).setValue(item.amount).setNumberFormat('$#,##0.00');
          reportSheet.getRange(currentRow, 3).setValue(item.percent / 100).setNumberFormat('0.0%');
          incomeTotal += item.amount;
          currentRow++;
        }
      });
      
      // Total
      reportSheet.getRange(currentRow, 1).setValue('TOTAL INCOME').setFontWeight('bold');
      reportSheet.getRange(currentRow, 2).setValue(incomeTotal).setNumberFormat('$#,##0.00').setFontWeight('bold');
      reportSheet.getRange(currentRow, 3).setValue('100.0%').setFontWeight('bold');
      reportSheet.getRange(currentRow, 1, 1, 3).setBackground('#fff7ed');
      currentRow++;
      
      currentRow++; // Blank row
    }
    
    // Expense Section
    if ((type === 'expense' || type === 'both') && data.expense.length > 0) {
      reportSheet.getRange(currentRow, 1, 1, 3).merge()
        .setValue('💳 EXPENSES BY CATEGORY')
        .setBackground(expenseRed)
        .setFontColor('#ffffff')
        .setFontSize(14)
        .setFontWeight('bold')
        .setHorizontalAlignment('center');
      reportSheet.setRowHeight(currentRow, 35);
      currentRow++;
      
      // Headers
      reportSheet.getRange(currentRow, 1).setValue('Category');
      reportSheet.getRange(currentRow, 2).setValue('Amount');
      reportSheet.getRange(currentRow, 3).setValue('% of Total');
      reportSheet.getRange(currentRow, 1, 1, 3)
        .setBackground('#fef2f2')
        .setFontWeight('bold')
        .setHorizontalAlignment('center');
      currentRow++;
      
      // Data
      let expenseTotal = 0;
      data.expense.sort((a, b) => b.amount - a.amount);
      
      data.expense.forEach(item => {
        if (item.amount > 0) {
          reportSheet.getRange(currentRow, 1).setValue(item.name);
          reportSheet.getRange(currentRow, 2).setValue(item.amount).setNumberFormat('$#,##0.00');
          reportSheet.getRange(currentRow, 3).setValue(item.percent / 100).setNumberFormat('0.0%');
          expenseTotal += item.amount;
          currentRow++;
        }
      });
      
      // Total
      reportSheet.getRange(currentRow, 1).setValue('TOTAL EXPENSES').setFontWeight('bold');
      reportSheet.getRange(currentRow, 2).setValue(expenseTotal).setNumberFormat('$#,##0.00').setFontWeight('bold');
      reportSheet.getRange(currentRow, 3).setValue('100.0%').setFontWeight('bold');
      reportSheet.getRange(currentRow, 1, 1, 3).setBackground('#fef2f2');
      currentRow++;
      
      currentRow++; // Blank row
    }
    
    // Net Profit (if both)
    if (type === 'both' && data.income.length > 0 && data.expense.length > 0) {
      const incomeTotal = data.income.reduce((sum, item) => sum + item.amount, 0);
      const expenseTotal = data.expense.reduce((sum, item) => sum + item.amount, 0);
      const netProfit = incomeTotal - expenseTotal;
      
      reportSheet.getRange(currentRow, 1, 1, 3).merge()
        .setValue('NET PROFIT')
        .setBackground(brandTeal)
        .setFontColor('#ffffff')
        .setFontSize(14)
        .setFontWeight('bold')
        .setHorizontalAlignment('center');
      currentRow++;
      
      reportSheet.getRange(currentRow, 1, 1, 3).merge()
        .setValue(netProfit)
        .setNumberFormat('$#,##0.00')
        .setFontSize(18)
        .setFontWeight('bold')
        .setHorizontalAlignment('center')
        .setBackground('#ecfdf5');
      currentRow++;
    }
    
    // Format columns
    reportSheet.setColumnWidth(1, 250);
    reportSheet.setColumnWidth(2, 150);
    reportSheet.setColumnWidth(3, 120);
    
    // Activate the new sheet
    ss.setActiveSheet(reportSheet);
    
    SpreadsheetApp.getActiveSpreadsheet().toast('✅ Category breakdown report generated!', 'Success', 3);
    
    logInfo('generateCategoryBreakdownSheet', 'Category breakdown sheet generated', { type, startDate, endDate });
    
    return { success: true, message: 'Report generated successfully!' };
    
  } catch (error) {
    logError('generateCategoryBreakdownSheet', 'Failed to generate report', error.message);
    return { success: false, error: error.message };
  }
}
/**
 * Gets category breakdown data for date range (income, expense, or both)
 */
function getCategoryBreakdown(startDate, endDate, type) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const result = {
      income: [],
      expense: []
    };
    
    // Convert dates
    const start = new Date(startDate);
    const end = new Date(endDate);
    
    // Get Income data if requested
    if (type === 'income' || type === 'both') {
      const incomeSheet = ss.getSheetByName('Income');
      if (incomeSheet) {
        const data = incomeSheet.getDataRange().getValues();
        const headers = data[0];
        
        const dateCol = headers.indexOf('Date');
        const sourceCol = headers.indexOf('Source');
        const amountCol = headers.indexOf('Amount');
        
        if (dateCol !== -1 && sourceCol !== -1 && amountCol !== -1) {
          const sourceTotals = {};
          let grandTotal = 0;
          
          for (let i = 1; i < data.length; i++) {
            const row = data[i];
            const rowDate = new Date(row[dateCol]);
            const source = row[sourceCol];
            const amount = parseFloat(row[amountCol]) || 0;
            
            if (rowDate >= start && rowDate <= end && amount > 0) {
              if (!sourceTotals[source]) {
                sourceTotals[source] = 0;
              }
              sourceTotals[source] += amount;
              grandTotal += amount;
            }
          }
          
          // Format results
          for (const source in sourceTotals) {
            result.income.push({
              name: source,
              amount: sourceTotals[source],
              percent: grandTotal > 0 ? (sourceTotals[source] / grandTotal) * 100 : 0
            });
          }
        }
      }
    }
    
    // Get Expense data if requested
    if (type === 'expense' || type === 'both') {
      const expensesSheet = ss.getSheetByName('Expenses');
      if (expensesSheet) {
        const data = expensesSheet.getDataRange().getValues();
        const headers = data[0];
        
        const dateCol = headers.indexOf('Date');
        const categoryCol = headers.indexOf('Category');
        const amountCol = headers.indexOf('Amount');
        
        if (dateCol !== -1 && categoryCol !== -1 && amountCol !== -1) {
          const categoryTotals = {};
          let grandTotal = 0;
          
          for (let i = 1; i < data.length; i++) {
            const row = data[i];
            const rowDate = new Date(row[dateCol]);
            const category = row[categoryCol];
            const amount = parseFloat(row[amountCol]) || 0;
            
            if (rowDate >= start && rowDate <= end && amount > 0) {
              if (!categoryTotals[category]) {
                categoryTotals[category] = 0;
              }
              categoryTotals[category] += amount;
              grandTotal += amount;
            }
          }
          
          // Format results
          for (const category in categoryTotals) {
            result.expense.push({
              name: category,
              amount: categoryTotals[category],
              percent: grandTotal > 0 ? (categoryTotals[category] / grandTotal) * 100 : 0
            });
          }
        }
      }
    }
    
    return result;
    
  } catch (error) {
    logError('getCategoryBreakdown', 'Failed to get breakdown', error.message);
    return { income: [], expense: [] };
  }
}
/**
 * Shows the first-time setup wizard dialog
 */
function runFirstTimeSetup() {
  try {
    // Load the HTML template
    const html = HtmlService.createHtmlOutputFromFile('SetupWizard')
      .setWidth(750)
      .setHeight(700);
    
    // Show as modal dialog
    SpreadsheetApp.getUi().showModalDialog(html, '🚀 Tracker Setup');
    
  } catch (error) {
    logError('runFirstTimeSetup', 'Failed to show setup wizard', error.message);
    
    // Fallback to simple alert if HTML fails
    SpreadsheetApp.getUi().alert(
      '❌ Setup Error',
      'Could not load setup wizard.\n\n' +
      'Error: ' + error.message + '\n\n' +
      'Please contact support@balancewisebooks.com',
      SpreadsheetApp.getUi().ButtonSet.OK
    );
  }
}