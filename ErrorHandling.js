/**
 * ═══════════════════════════════════════════════════════════════════
 * ERROR HANDLING - Standardized Error Management
 * Consistent error handling, logging, and user feedback
 * ═══════════════════════════════════════════════════════════════════
 */

/**
 * Standard response object structure
 * @typedef {Object} Response
 * @property {boolean} success - Whether operation succeeded
 * @property {*} data - Response data (if successful)
 * @property {string} error - Error message (if failed)
 * @property {string} errorCode - Error code for programmatic handling
 * @property {Object} metadata - Additional metadata
 */

/**
 * Creates a success response
 * @param {*} data - Response data
 * @param {string} message - Optional success message
 * @param {Object} metadata - Optional metadata
 * @return {Response} Success response object
 */
function createSuccessResponse(data, message = null, metadata = {}) {
  return {
    success: true,
    data: data,
    message: message,
    metadata: metadata
  };
}

/**
 * Creates an error response
 * @param {string} errorMessage - Error message for user
 * @param {string} errorCode - Error code for programmatic handling
 * @param {Object} metadata - Optional error metadata
 * @return {Response} Error response object
 */
function createErrorResponse(errorMessage, errorCode = 'OPERATION_FAILED', metadata = {}) {
  return {
    success: false,
    error: errorMessage,
    errorCode: errorCode,
    metadata: metadata
  };
}

/**
 * Handles errors consistently with logging and user feedback
 * @param {string} functionName - Name of the function where error occurred
 * @param {Error|string} error - Error object or message
 * @param {Object} options - Error handling options
 * @param {boolean} options.showAlert - Show alert dialog to user (default: false)
 * @param {boolean} options.showToast - Show toast notification (default: false)
 * @param {string} options.toastTitle - Toast title (default: 'Error')
 * @param {string} options.userMessage - Custom user-friendly message
 * @param {string} options.errorCode - Error code
 * @param {Object} options.context - Additional context for logging
 * @return {Response} Error response object
 */
function handleError(functionName, error, options = {}) {
  // Extract error message
  const errorMessage = error instanceof Error ? error.message : String(error);

  // Default options
  const opts = {
    showAlert: false,
    showToast: false,
    toastTitle: 'Error',
    userMessage: null,
    errorCode: 'OPERATION_FAILED',
    context: {},
    ...options
  };

  // User-facing message
  const userMessage = opts.userMessage || errorMessage || ERROR_MESSAGES.OPERATION_FAILED;

  // Log the error
  logError(functionName, errorMessage, opts.context);

  // Show feedback to user
  if (opts.showAlert) {
    showErrorAlert(userMessage, opts.toastTitle);
  } else if (opts.showToast) {
    showErrorToast(userMessage, opts.toastTitle);
  }

  // Return standardized error response
  return createErrorResponse(userMessage, opts.errorCode, {
    functionName: functionName,
    ...opts.context
  });
}

/**
 * Shows an error alert dialog
 * @param {string} message - Error message
 * @param {string} title - Dialog title (default: 'Error')
 */
function showErrorAlert(message, title = 'Error') {
  try {
    const ui = SpreadsheetApp.getUi();
    ui.alert(
      `❌ ${title}`,
      message,
      ui.ButtonSet.OK
    );
  } catch (error) {
    console.error('Could not show alert:', error);
  }
}

/**
 * Shows an error toast notification
 * @param {string} message - Error message
 * @param {string} title - Toast title (default: 'Error')
 * @param {number} duration - Duration in seconds (default: 5)
 */
function showErrorToast(message, title = 'Error', duration = 5) {
  try {
    SpreadsheetApp.getActiveSpreadsheet().toast(
      message,
      `❌ ${title}`,
      duration
    );
  } catch (error) {
    console.error('Could not show toast:', error);
  }
}

/**
 * Shows a success alert dialog
 * @param {string} message - Success message
 * @param {string} title - Dialog title (default: 'Success')
 */
function showSuccessAlert(message, title = 'Success') {
  try {
    const ui = SpreadsheetApp.getUi();
    ui.alert(
      `✅ ${title}`,
      message,
      ui.ButtonSet.OK
    );
  } catch (error) {
    console.error('Could not show alert:', error);
  }
}

/**
 * Shows a success toast notification
 * @param {string} message - Success message
 * @param {string} title - Toast title (default: 'Success')
 * @param {number} duration - Duration in seconds (default: 3)
 */
function showSuccessToast(message, title = 'Success', duration = 3) {
  try {
    SpreadsheetApp.getActiveSpreadsheet().toast(
      message,
      `✅ ${title}`,
      duration
    );
  } catch (error) {
    console.error('Could not show toast:', error);
  }
}

/**
 * Shows a warning alert dialog
 * @param {string} message - Warning message
 * @param {string} title - Dialog title (default: 'Warning')
 */
function showWarningAlert(message, title = 'Warning') {
  try {
    const ui = SpreadsheetApp.getUi();
    ui.alert(
      `⚠️ ${title}`,
      message,
      ui.ButtonSet.OK
    );
  } catch (error) {
    console.error('Could not show alert:', error);
  }
}

/**
 * Shows a warning toast notification
 * @param {string} message - Warning message
 * @param {string} title - Toast title (default: 'Warning')
 * @param {number} duration - Duration in seconds (default: 4)
 */
function showWarningToast(message, title = 'Warning', duration = 4) {
  try {
    SpreadsheetApp.getActiveSpreadsheet().toast(
      message,
      `⚠️ ${title}`,
      duration
    );
  } catch (error) {
    console.error('Could not show toast:', error);
  }
}

/**
 * Shows a confirmation dialog
 * @param {string} message - Confirmation message
 * @param {string} title - Dialog title (default: 'Confirm')
 * @return {boolean} True if user clicked 'Yes', false otherwise
 */
function showConfirmDialog(message, title = 'Confirm') {
  try {
    const ui = SpreadsheetApp.getUi();
    const response = ui.alert(
      title,
      message,
      ui.ButtonSet.YES_NO
    );
    return response === ui.Button.YES;
  } catch (error) {
    console.error('Could not show confirmation:', error);
    return false;
  }
}

/**
 * Validates required sheet exists
 * @param {string} sheetName - Name of sheet to check
 * @return {Object} {exists: boolean, sheet: Sheet|null, error: string|null}
 */
function validateSheetExists(sheetName) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName(sheetName);

    if (!sheet) {
      return {
        exists: false,
        sheet: null,
        error: `Sheet "${sheetName}" not found. Please run setup first.`
      };
    }

    return {
      exists: true,
      sheet: sheet,
      error: null
    };
  } catch (error) {
    return {
      exists: false,
      sheet: null,
      error: `Error accessing sheet "${sheetName}": ${error.message}`
    };
  }
}

/**
 * Wraps a function with standard error handling
 * @param {Function} fn - Function to wrap
 * @param {string} functionName - Name of function for logging
 * @param {Object} errorOptions - Error handling options
 * @return {Function} Wrapped function that returns Response object
 */
function withErrorHandling(fn, functionName, errorOptions = {}) {
  return function(...args) {
    try {
      const result = fn.apply(this, args);

      // If function already returns a Response object, use it
      if (result && typeof result === 'object' && 'success' in result) {
        return result;
      }

      // Otherwise wrap in success response
      return createSuccessResponse(result);

    } catch (error) {
      return handleError(functionName, error, errorOptions);
    }
  };
}

/**
 * Wraps an async function with standard error handling
 * @param {Function} fn - Async function to wrap
 * @param {string} functionName - Name of function for logging
 * @param {Object} errorOptions - Error handling options
 * @return {Function} Wrapped async function that returns Response object
 */
function withErrorHandlingAsync(fn, functionName, errorOptions = {}) {
  return async function(...args) {
    try {
      const result = await fn.apply(this, args);

      if (result && typeof result === 'object' && 'success' in result) {
        return result;
      }

      return createSuccessResponse(result);

    } catch (error) {
      return handleError(functionName, error, errorOptions);
    }
  };
}

/**
 * Retries a function call with exponential backoff
 * @param {Function} fn - Function to retry
 * @param {Object} options - Retry options
 * @param {number} options.maxRetries - Maximum number of retries (default: 3)
 * @param {number} options.initialDelay - Initial delay in ms (default: 1000)
 * @param {number} options.maxDelay - Maximum delay in ms (default: 10000)
 * @param {Function} options.shouldRetry - Function to determine if should retry (default: always retry)
 * @return {*} Result of function call
 */
function retryWithBackoff(fn, options = {}) {
  const opts = {
    maxRetries: 3,
    initialDelay: 1000,
    maxDelay: 10000,
    shouldRetry: () => true,
    ...options
  };

  let lastError;
  for (let attempt = 0; attempt <= opts.maxRetries; attempt++) {
    try {
      return fn();
    } catch (error) {
      lastError = error;

      // Check if we should retry
      if (attempt === opts.maxRetries || !opts.shouldRetry(error)) {
        throw error;
      }

      // Calculate delay with exponential backoff
      const delay = Math.min(
        opts.initialDelay * Math.pow(2, attempt),
        opts.maxDelay
      );

      // Wait before retry
      Utilities.sleep(delay);

      logWarning(
        'retryWithBackoff',
        `Retry attempt ${attempt + 1}/${opts.maxRetries}`,
        { error: error.message, delay: delay }
      );
    }
  }

  throw lastError;
}

/**
 * Error codes enum for programmatic error handling
 */
const ERROR_CODES = {
  // General errors
  OPERATION_FAILED: 'OPERATION_FAILED',
  PERMISSION_DENIED: 'PERMISSION_DENIED',
  INVALID_INPUT: 'INVALID_INPUT',

  // Sheet errors
  SHEET_NOT_FOUND: 'SHEET_NOT_FOUND',
  SHEET_ACCESS_DENIED: 'SHEET_ACCESS_DENIED',
  SHEET_OPERATION_FAILED: 'SHEET_OPERATION_FAILED',

  // Data errors
  VALIDATION_FAILED: 'VALIDATION_FAILED',
  DUPLICATE_TRANSACTION: 'DUPLICATE_TRANSACTION',
  NO_DATA_FOUND: 'NO_DATA_FOUND',
  DATA_CORRUPT: 'DATA_CORRUPT',

  // Transaction errors
  TRANSACTION_NOT_FOUND: 'TRANSACTION_NOT_FOUND',
  TRANSACTION_SAVE_FAILED: 'TRANSACTION_SAVE_FAILED',

  // Category errors
  CATEGORY_NOT_FOUND: 'CATEGORY_NOT_FOUND',
  CATEGORY_IN_USE: 'CATEGORY_IN_USE',

  // Budget errors
  BUDGET_SAVE_FAILED: 'BUDGET_SAVE_FAILED',
  BUDGET_LOAD_FAILED: 'BUDGET_LOAD_FAILED',

  // Report errors
  REPORT_GENERATION_FAILED: 'REPORT_GENERATION_FAILED',
  DATE_RANGE_INVALID: 'DATE_RANGE_INVALID',

  // Import/Export errors
  IMPORT_FAILED: 'IMPORT_FAILED',
  EXPORT_FAILED: 'EXPORT_FAILED',
  CSV_PARSE_ERROR: 'CSV_PARSE_ERROR',

  // Archive errors
  ARCHIVE_FAILED: 'ARCHIVE_FAILED',
  ARCHIVE_NOT_FOUND: 'ARCHIVE_NOT_FOUND'
};

/**
 * Checks if an error code indicates a retryable error
 * @param {string} errorCode - Error code to check
 * @return {boolean} True if error is retryable
 */
function isRetryableError(errorCode) {
  const retryableCodes = [
    ERROR_CODES.SHEET_OPERATION_FAILED,
    ERROR_CODES.OPERATION_FAILED
  ];
  return retryableCodes.includes(errorCode);
}

/**
 * Gets user-friendly message for an error code
 * @param {string} errorCode - Error code
 * @return {string} User-friendly error message
 */
function getUserFriendlyMessage(errorCode) {
  const messages = {
    [ERROR_CODES.OPERATION_FAILED]: 'The operation failed. Please try again.',
    [ERROR_CODES.PERMISSION_DENIED]: 'You do not have permission to perform this action.',
    [ERROR_CODES.INVALID_INPUT]: 'The information provided is invalid. Please check and try again.',
    [ERROR_CODES.SHEET_NOT_FOUND]: 'Required sheet not found. Please run setup first.',
    [ERROR_CODES.VALIDATION_FAILED]: 'Please correct the highlighted errors and try again.',
    [ERROR_CODES.DUPLICATE_TRANSACTION]: 'This transaction may already exist. Please verify before continuing.',
    [ERROR_CODES.NO_DATA_FOUND]: 'No data found for the selected criteria.',
    [ERROR_CODES.TRANSACTION_SAVE_FAILED]: 'Failed to save transaction. Please try again.',
    [ERROR_CODES.CATEGORY_NOT_FOUND]: 'The selected category was not found.',
    [ERROR_CODES.REPORT_GENERATION_FAILED]: 'Failed to generate report. Please try again.',
    [ERROR_CODES.IMPORT_FAILED]: 'Failed to import data. Please check your file format.',
    [ERROR_CODES.CSV_PARSE_ERROR]: 'Unable to parse CSV file. Please check the file format.',
    [ERROR_CODES.ARCHIVE_FAILED]: 'Failed to create archive. Please try again.'
  };

  return messages[errorCode] || ERROR_MESSAGES.OPERATION_FAILED;
}

/**
 * Logs an error with context
 * Already defined in Code.js, but included here for reference
 * @param {string} functionName - Function where error occurred
 * @param {string} message - Error message
 * @param {*} error - Error object or additional context
 */
function logError(functionName, message, error = null) {
  const errorMsg = error instanceof Error ? error.message : String(error || '');
  console.error(`[ERROR] ${functionName}: ${message}`, errorMsg);
}

/**
 * Logs a warning with context
 * Already defined in Code.js, but included here for reference
 * @param {string} functionName - Function name
 * @param {string} message - Warning message
 * @param {*} context - Additional context
 */
function logWarning(functionName, message, context = null) {
  console.warn(`[WARNING] ${functionName}: ${message}`, context || '');
}

/**
 * Logs info with context
 * Already defined in Code.js, but included here for reference
 * @param {string} functionName - Function name
 * @param {string} message - Info message
 * @param {*} context - Additional context
 */
function logInfo(functionName, message, context = null) {
  console.log(`[INFO] ${functionName}: ${message}`, context || '');
}

/**
 * Logs debug info with context
 * Already defined in Code.js, but included here for reference
 * @param {string} functionName - Function name
 * @param {string} message - Debug message
 * @param {*} context - Additional context
 */
function logDebug(functionName, message, context = null) {
  console.log(`[DEBUG] ${functionName}: ${message}`, context || '');
}
