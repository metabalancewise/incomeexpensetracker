/**
 * ═══════════════════════════════════════════════════════════════════
 * CONSTANTS - Centralized Configuration
 * All hard-coded values, column references, and magic numbers
 * ═══════════════════════════════════════════════════════════════════
 */

/**
 * SHEET NAMES
 * Centralized sheet name constants to avoid typos and facilitate refactoring
 */
const SHEET_NAMES = {
  DASHBOARD: 'Dashboard',
  INCOME: 'Income',
  EXPENSES: 'Expenses',
  CATEGORIES: 'Categories',
  BUDGET: 'Budget',
  MONTHLY_SUMMARY: 'Monthly Summary',
  YEAR_SUMMARY: 'Year Summary',
  WELCOME: '🚀 START HERE',
  USER_GUIDE: '📖 Help & FAQ',

  // Separator sheets
  SEPARATOR_TRANSACTIONS: '→ TRANSACTIONS',
  SEPARATOR_SUMMARIES: '→ SUMMARIES',
  SEPARATOR_ARCHIVES: '→ ARCHIVES'
};

/**
 * TRANSACTION COLUMNS
 * Column positions for Income and Expenses sheets
 */
const TRANSACTION_COLUMNS = {
  TRANSACTION_ID: { letter: 'A', index: 0, name: 'TransactionID' },
  DATE: { letter: 'B', index: 1, name: 'Date' },
  MONTH_YEAR: { letter: 'C', index: 2, name: 'Month/Year' },
  SOURCE_VENDOR: { letter: 'D', index: 3, name: 'Source/Vendor' },
  CATEGORY: { letter: 'E', index: 4, name: 'Category' },
  AMOUNT: { letter: 'F', index: 5, name: 'Amount' },
  NOTES: { letter: 'G', index: 6, name: 'Notes' }
};

/**
 * CATEGORY SHEET COLUMNS
 */
const CATEGORY_COLUMNS = {
  REFERENCE: { letter: 'A', index: 0 },
  INCOME_SOURCES: { letter: 'B', index: 1 },
  EXPENSE_CATEGORIES: { letter: 'C', index: 2 },
  DEDUCTIBILITY: { letter: 'D', index: 3 },
  INCOME_SOURCE_NAMES: { letter: 'E', index: 4 },
  VENDOR_NAMES: { letter: 'F', index: 5 }
};

/**
 * DASHBOARD LAYOUT
 * Dashboard cell references and layout constants
 */
const DASHBOARD_LAYOUT = {
  DATE_START: 'B3',
  DATE_END: 'C3',
  SELECTED_MONTH: 'B3', // For month selection mode

  // Key metrics section
  TOTAL_INCOME: 'B5',
  TOTAL_EXPENSES: 'B7',
  NET_PROFIT: 'B9',

  // Budget section
  BUDGET_VS_ACTUAL_START_ROW: 11,

  // Top expenses section
  TOP_EXPENSES_START_ROW: 17,
  TOP_EXPENSES_END_ROW: 30,
  TOP_EXPENSES_HELPER_COL_START: 14, // Column N
  TOP_EXPENSES_HELPER_COL_END: 15    // Column O
};

/**
 * COLUMN WIDTHS
 * Standard column widths for consistency across sheets
 */
const COLUMN_WIDTHS = {
  TRANSACTION_ID: 200,
  DATE: 120,
  MONTH_YEAR: 120,
  SOURCE_VENDOR: 200,
  CATEGORY: 180,
  AMOUNT: 120,
  NOTES: 300,

  // Dashboard widths
  DASHBOARD_LABEL: 200,
  DASHBOARD_VALUE: 150,

  // Category sheet widths
  CATEGORY_NAME: 200,
  DEDUCTIBILITY: 120
};

/**
 * ROW HEIGHTS
 * Standard row heights
 */
const ROW_HEIGHTS = {
  HEADER: 35,
  DATA: 21,
  SECTION_SPACING: 30,
  TITLE: 50
};

/**
 * COLORS
 * Brand colors and UI color scheme
 */
const COLORS = {
  // Brand primary
  PRIMARY: '#4db8a8',
  PRIMARY_DARK: '#3a9688',

  // UI colors
  HEADER_BG: '#4db8a8',
  HEADER_TEXT: '#ffffff',
  ROW_ALT_BG: '#f9fafb',
  BORDER: '#e5e7eb',

  // Status colors
  SUCCESS: '#10b981',
  WARNING: '#f59e0b',
  ERROR: '#ef4444',
  INFO: '#3b82f6',

  // Separator tab colors
  SEPARATOR_TRANSACTIONS: '#667eea',
  SEPARATOR_SUMMARIES: '#f7941d',
  SEPARATOR_ARCHIVES: '#9ca3af',

  // Sheet tab colors
  TAB_DASHBOARD: '#4db8a8',
  TAB_INCOME: '#10b981',
  TAB_EXPENSES: '#ef4444',
  TAB_CATEGORIES: '#f59e0b',
  TAB_BUDGET: '#8b5cf6',
  TAB_SUMMARY: '#3b82f6',
  TAB_WELCOME: '#ec4899',
  TAB_HELP: '#6366f1',

  // Gradient colors (for buttons/UI)
  GRADIENT_PRIMARY_START: '#4db8a8',
  GRADIENT_PRIMARY_END: '#3a9688',
  GRADIENT_SECONDARY_START: '#f7941d',
  GRADIENT_SECONDARY_END: '#e68519',
  GRADIENT_ACCENT_START: '#667eea',
  GRADIENT_ACCENT_END: '#764ba2'
};

/**
 * NUMBER FORMATS
 * Standard number and date formats
 */
const FORMATS = {
  CURRENCY: '$#,##0.00',
  DATE: 'mm/dd/yyyy',
  MONTH_YEAR: 'mmmm yyyy',
  PERCENTAGE: '0%',
  WHOLE_NUMBER: '#,##0'
};

/**
 * DATA VALIDATION RULES
 * Constants for validation limits and patterns
 */
const VALIDATION = {
  // Amount limits
  MIN_AMOUNT: 0.01,
  MAX_AMOUNT: 999999999.99,

  // Date limits
  MIN_YEAR: 2000,
  MAX_YEAR: 2100,

  // String lengths
  MAX_CATEGORY_LENGTH: 100,
  MAX_SOURCE_VENDOR_LENGTH: 200,
  MAX_NOTES_LENGTH: 1000,

  // Transaction ID format (UUID v4)
  TRANSACTION_ID_PATTERN: /^[0-9a-f]{8}-[0-9a-f]{4}-4[0-9a-f]{3}-[89ab][0-9a-f]{3}-[0-9a-f]{12}$/i
};

/**
 * UI DIMENSIONS
 * Dialog and modal dimensions
 */
const UI_DIMENSIONS = {
  // Dialog sizes
  QUICK_ENTRY_WIDTH: 500,
  QUICK_ENTRY_HEIGHT: 650,

  BULK_ENTRY_WIDTH: 600,
  BULK_ENTRY_HEIGHT: 650,

  IMPORT_WIDTH: 550,
  IMPORT_HEIGHT: 500,

  CATEGORY_MANAGER_WIDTH: 700,
  CATEGORY_MANAGER_HEIGHT: 600,

  BUDGET_SETTINGS_WIDTH: 800,
  BUDGET_SETTINGS_HEIGHT: 700,

  REPORT_SELECTOR_WIDTH: 400,
  REPORT_SELECTOR_HEIGHT: 550,

  MENU_SMALL_WIDTH: 350,
  MENU_SMALL_HEIGHT: 300,

  SETUP_WIZARD_WIDTH: 750,
  SETUP_WIZARD_HEIGHT: 750
};

/**
 * DATE/TIME SETTINGS
 */
const DATE_SETTINGS = {
  // Default timezone (should match appsscript.json)
  DEFAULT_TIMEZONE: 'America/Los_Angeles',

  // Date parsing formats
  SUPPORTED_DATE_FORMATS: [
    'YYYY-MM-DD',
    'MM/DD/YYYY',
    'DD/MM/YYYY',
    'YYYY/MM/DD'
  ],

  // Fiscal year start (1 = January, 7 = July, etc.)
  FISCAL_YEAR_START_MONTH: 1
};

/**
 * DEFAULT CATEGORIES
 * Default income sources and expense categories for new setups
 */
const DEFAULT_CATEGORIES = {
  INCOME_SOURCES: [
    'Client Services',
    'Product Sales',
    'Consulting',
    'Affiliate Income',
    'Interest Income',
    'Other Income'
  ],

  EXPENSE_CATEGORIES: [
    'Advertising & Marketing',
    'Office Supplies',
    'Software & Subscriptions',
    'Professional Services',
    'Travel & Meals',
    'Utilities',
    'Insurance',
    'Taxes & Licenses',
    'Bank Fees',
    'Other Expenses'
  ],

  // Default tax deductibility percentages (0-100)
  DEFAULT_DEDUCTIBILITY: {
    'Advertising & Marketing': 100,
    'Office Supplies': 100,
    'Software & Subscriptions': 100,
    'Professional Services': 100,
    'Travel & Meals': 50,  // Typically 50% for meals
    'Utilities': 100,
    'Insurance': 100,
    'Taxes & Licenses': 100,
    'Bank Fees': 100,
    'Other Expenses': 0
  }
};

/**
 * PERFORMANCE SETTINGS
 * Settings for optimization and performance
 */
const PERFORMANCE = {
  // Batch operation sizes
  MAX_BULK_ENTRY_ROWS: 100,
  MAX_CSV_IMPORT_ROWS: 10000,

  // Cache durations (milliseconds)
  CATEGORY_CACHE_DURATION: 300000, // 5 minutes

  // Query limits
  DEFAULT_REPORT_ROW_LIMIT: 50,
  MAX_DASHBOARD_TOP_CATEGORIES: 10
};

/**
 * ERROR MESSAGES
 * Standardized error messages
 */
const ERROR_MESSAGES = {
  // Sheet errors
  SHEET_NOT_FOUND: 'Required sheet not found. Please run setup first.',
  DASHBOARD_NOT_FOUND: 'Dashboard sheet not found.',

  // Validation errors
  INVALID_AMOUNT: 'Amount must be a positive number.',
  INVALID_DATE: 'Invalid date format. Use MM/DD/YYYY.',
  INVALID_CATEGORY: 'Please select a valid category.',
  MISSING_REQUIRED_FIELD: 'All required fields must be filled.',

  // Data errors
  DUPLICATE_TRANSACTION: 'This transaction may be a duplicate.',
  NO_DATA_FOUND: 'No data found for the selected date range.',

  // System errors
  OPERATION_FAILED: 'Operation failed. Please try again.',
  PERMISSION_DENIED: 'You do not have permission to perform this action.'
};

/**
 * SUCCESS MESSAGES
 * Standardized success messages
 */
const SUCCESS_MESSAGES = {
  TRANSACTION_SAVED: '✅ Transaction saved successfully!',
  TRANSACTIONS_IMPORTED: '✅ Transactions imported successfully!',
  CATEGORY_UPDATED: '✅ Category updated successfully!',
  BUDGET_SAVED: '✅ Budget settings saved!',
  SETUP_COMPLETE: '✅ Setup complete!',
  ARCHIVE_CREATED: '✅ Archive created successfully!'
};

/**
 * LOGGING LEVELS
 */
const LOG_LEVELS = {
  DEBUG: 'DEBUG',
  INFO: 'INFO',
  WARNING: 'WARNING',
  ERROR: 'ERROR'
};

/**
 * HELPER FUNCTIONS
 * Utility functions for working with constants
 */

/**
 * Gets column letter from transaction column constant
 * @param {Object} columnDef - Column definition object
 * @return {string} Column letter
 */
function getColumnLetter(columnDef) {
  return columnDef.letter;
}

/**
 * Gets column index from transaction column constant (0-based)
 * @param {Object} columnDef - Column definition object
 * @return {number} Column index
 */
function getColumnIndex(columnDef) {
  return columnDef.index;
}

/**
 * Gets full range reference for a column in a sheet
 * @param {Object} columnDef - Column definition object
 * @param {number} startRow - Starting row (default 1)
 * @param {number} endRow - Ending row (optional)
 * @return {string} Range reference (e.g., 'B2:B100')
 */
function getColumnRange(columnDef, startRow = 1, endRow = null) {
  const letter = columnDef.letter;
  if (endRow) {
    return `${letter}${startRow}:${letter}${endRow}`;
  }
  return `${letter}${startRow}:${letter}`;
}

/**
 * Validates if a value exists in a constant object
 * @param {Object} constantObj - The constant object to search
 * @param {string} value - The value to find
 * @return {boolean} True if value exists
 */
function isValidConstant(constantObj, value) {
  return Object.values(constantObj).includes(value);
}
