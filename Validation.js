/**
 * ═══════════════════════════════════════════════════════════════════
 * VALIDATION - Input Validation Layer
 * Centralized validation for all user inputs
 * ═══════════════════════════════════════════════════════════════════
 */

/**
 * Validation result object structure
 * @typedef {Object} ValidationResult
 * @property {boolean} isValid - Whether validation passed
 * @property {string[]} errors - Array of error messages
 * @property {Object} sanitized - Sanitized/normalized data
 */

/**
 * Validates a complete transaction object
 * @param {Object} transaction - Transaction data to validate
 * @param {string} transaction.type - 'income' or 'expense'
 * @param {string} transaction.date - Date string
 * @param {string} transaction.sourceOrVendor - Source/vendor name
 * @param {string} transaction.category - Category name
 * @param {number|string} transaction.amount - Transaction amount
 * @param {string} transaction.notes - Optional notes
 * @return {ValidationResult} Validation result
 */
function validateTransaction(transaction) {
  const errors = [];
  const sanitized = {};

  // Validate type
  const typeResult = validateTransactionType(transaction.type);
  if (!typeResult.isValid) {
    errors.push(...typeResult.errors);
  } else {
    sanitized.type = typeResult.sanitized;
  }

  // Validate date
  const dateResult = validateDate(transaction.date);
  if (!dateResult.isValid) {
    errors.push(...dateResult.errors);
  } else {
    sanitized.date = dateResult.sanitized;
  }

  // Validate amount
  const amountResult = validateAmount(transaction.amount);
  if (!amountResult.isValid) {
    errors.push(...amountResult.errors);
  } else {
    sanitized.amount = amountResult.sanitized;
  }

  // Validate source/vendor
  const sourceResult = validateSourceOrVendor(transaction.sourceOrVendor);
  if (!sourceResult.isValid) {
    errors.push(...sourceResult.errors);
  } else {
    sanitized.sourceOrVendor = sourceResult.sanitized;
  }

  // Validate category
  const categoryResult = validateCategory(transaction.category, transaction.type);
  if (!categoryResult.isValid) {
    errors.push(...categoryResult.errors);
  } else {
    sanitized.category = categoryResult.sanitized;
  }

  // Validate notes (optional)
  const notesResult = validateNotes(transaction.notes);
  if (!notesResult.isValid) {
    errors.push(...notesResult.errors);
  } else {
    sanitized.notes = notesResult.sanitized;
  }

  return {
    isValid: errors.length === 0,
    errors: errors,
    sanitized: sanitized
  };
}

/**
 * Validates transaction type
 * @param {string} type - Transaction type ('income' or 'expense')
 * @return {ValidationResult} Validation result
 */
function validateTransactionType(type) {
  const errors = [];

  if (!type) {
    errors.push('Transaction type is required.');
    return { isValid: false, errors: errors, sanitized: null };
  }

  const normalized = String(type).toLowerCase().trim();

  if (normalized !== 'income' && normalized !== 'expense') {
    errors.push('Transaction type must be either "income" or "expense".');
    return { isValid: false, errors: errors, sanitized: null };
  }

  return {
    isValid: true,
    errors: [],
    sanitized: normalized
  };
}

/**
 * Validates and parses a date string
 * @param {string|Date} dateInput - Date to validate
 * @return {ValidationResult} Validation result with Date object
 */
function validateDate(dateInput) {
  const errors = [];

  if (!dateInput) {
    errors.push('Date is required.');
    return { isValid: false, errors: errors, sanitized: null };
  }

  let dateObj;

  // If already a Date object
  if (dateInput instanceof Date) {
    dateObj = dateInput;
  } else {
    // Try to parse the date string
    const dateStr = String(dateInput).trim();

    // Try common formats
    // YYYY-MM-DD
    const isoMatch = dateStr.match(/^(\d{4})-(\d{2})-(\d{2})$/);
    if (isoMatch) {
      const year = parseInt(isoMatch[1]);
      const month = parseInt(isoMatch[2]) - 1;
      const day = parseInt(isoMatch[3]);
      dateObj = new Date(year, month, day, 12, 0, 0);
    }

    // MM/DD/YYYY
    const usMatch = dateStr.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
    if (usMatch && !isoMatch) {
      const month = parseInt(usMatch[1]) - 1;
      const day = parseInt(usMatch[2]);
      const year = parseInt(usMatch[3]);
      dateObj = new Date(year, month, day, 12, 0, 0);
    }

    // If still no match, try generic Date parsing
    if (!dateObj) {
      dateObj = new Date(dateStr);
    }
  }

  // Check if date is valid
  if (isNaN(dateObj.getTime())) {
    errors.push('Invalid date format. Use MM/DD/YYYY or YYYY-MM-DD.');
    return { isValid: false, errors: errors, sanitized: null };
  }

  // Check year range
  const year = dateObj.getFullYear();
  if (year < VALIDATION.MIN_YEAR || year > VALIDATION.MAX_YEAR) {
    errors.push(`Date year must be between ${VALIDATION.MIN_YEAR} and ${VALIDATION.MAX_YEAR}.`);
    return { isValid: false, errors: errors, sanitized: null };
  }

  // Check if date is not in the future
  const today = new Date();
  today.setHours(23, 59, 59, 999);
  if (dateObj > today) {
    errors.push('Date cannot be in the future.');
    return { isValid: false, errors: errors, sanitized: null };
  }

  return {
    isValid: true,
    errors: [],
    sanitized: dateObj
  };
}

/**
 * Validates transaction amount
 * @param {number|string} amount - Amount to validate
 * @return {ValidationResult} Validation result with number
 */
function validateAmount(amount) {
  const errors = [];

  if (amount === null || amount === undefined || amount === '') {
    errors.push('Amount is required.');
    return { isValid: false, errors: errors, sanitized: null };
  }

  // Convert to number
  let numAmount;
  if (typeof amount === 'string') {
    // Remove currency symbols and commas
    const cleanAmount = amount.replace(/[$,\s]/g, '');
    numAmount = parseFloat(cleanAmount);
  } else {
    numAmount = Number(amount);
  }

  // Check if valid number
  if (isNaN(numAmount)) {
    errors.push('Amount must be a valid number.');
    return { isValid: false, errors: errors, sanitized: null };
  }

  // Check if positive
  if (numAmount <= 0) {
    errors.push('Amount must be greater than zero.');
    return { isValid: false, errors: errors, sanitized: null };
  }

  // Check range
  if (numAmount < VALIDATION.MIN_AMOUNT) {
    errors.push(`Amount must be at least $${VALIDATION.MIN_AMOUNT}.`);
    return { isValid: false, errors: errors, sanitized: null };
  }

  if (numAmount > VALIDATION.MAX_AMOUNT) {
    errors.push(`Amount cannot exceed $${VALIDATION.MAX_AMOUNT.toLocaleString()}.`);
    return { isValid: false, errors: errors, sanitized: null };
  }

  // Round to 2 decimal places
  numAmount = Math.round(numAmount * 100) / 100;

  return {
    isValid: true,
    errors: [],
    sanitized: numAmount
  };
}

/**
 * Validates source or vendor name
 * @param {string} sourceOrVendor - Source/vendor name
 * @return {ValidationResult} Validation result
 */
function validateSourceOrVendor(sourceOrVendor) {
  const errors = [];

  if (!sourceOrVendor || String(sourceOrVendor).trim() === '') {
    errors.push('Source/Vendor name is required.');
    return { isValid: false, errors: errors, sanitized: null };
  }

  const sanitized = String(sourceOrVendor).trim();

  // Check length
  if (sanitized.length > VALIDATION.MAX_SOURCE_VENDOR_LENGTH) {
    errors.push(`Source/Vendor name cannot exceed ${VALIDATION.MAX_SOURCE_VENDOR_LENGTH} characters.`);
    return { isValid: false, errors: errors, sanitized: null };
  }

  // Check for valid characters (allow most characters but not control characters)
  if (/[\x00-\x1F\x7F]/.test(sanitized)) {
    errors.push('Source/Vendor name contains invalid characters.');
    return { isValid: false, errors: errors, sanitized: null };
  }

  return {
    isValid: true,
    errors: [],
    sanitized: sanitized
  };
}

/**
 * Validates category
 * @param {string} category - Category name
 * @param {string} type - Transaction type ('income' or 'expense')
 * @return {ValidationResult} Validation result
 */
function validateCategory(category, type) {
  const errors = [];

  if (!category || String(category).trim() === '') {
    errors.push('Category is required.');
    return { isValid: false, errors: errors, sanitized: null };
  }

  const sanitized = String(category).trim();

  // Check length
  if (sanitized.length > VALIDATION.MAX_CATEGORY_LENGTH) {
    errors.push(`Category name cannot exceed ${VALIDATION.MAX_CATEGORY_LENGTH} characters.`);
    return { isValid: false, errors: errors, sanitized: null };
  }

  // Optional: Verify category exists in Categories sheet
  // This could be expensive, so make it optional
  if (type) {
    try {
      const validCategories = type === 'income'
        ? getIncomeSources()
        : getExpenseCategories();

      if (validCategories && !validCategories.includes(sanitized)) {
        errors.push(`"${sanitized}" is not a valid ${type} category.`);
        return { isValid: false, errors: errors, sanitized: null };
      }
    } catch (error) {
      // If we can't fetch categories, just allow any category
      logWarning('validateCategory', 'Could not verify category against sheet', error.message);
    }
  }

  return {
    isValid: true,
    errors: [],
    sanitized: sanitized
  };
}

/**
 * Validates notes field
 * @param {string} notes - Notes text (optional)
 * @return {ValidationResult} Validation result
 */
function validateNotes(notes) {
  const errors = [];

  // Notes are optional
  if (!notes) {
    return {
      isValid: true,
      errors: [],
      sanitized: ''
    };
  }

  const sanitized = String(notes).trim();

  // Check length
  if (sanitized.length > VALIDATION.MAX_NOTES_LENGTH) {
    errors.push(`Notes cannot exceed ${VALIDATION.MAX_NOTES_LENGTH} characters.`);
    return { isValid: false, errors: errors, sanitized: null };
  }

  // Check for control characters
  if (/[\x00-\x08\x0B\x0C\x0E-\x1F\x7F]/.test(sanitized)) {
    errors.push('Notes contain invalid characters.');
    return { isValid: false, errors: errors, sanitized: null };
  }

  return {
    isValid: true,
    errors: [],
    sanitized: sanitized
  };
}

/**
 * Validates a transaction ID (UUID format)
 * @param {string} transactionId - Transaction ID to validate
 * @return {ValidationResult} Validation result
 */
function validateTransactionId(transactionId) {
  const errors = [];

  if (!transactionId) {
    errors.push('Transaction ID is required.');
    return { isValid: false, errors: errors, sanitized: null };
  }

  const sanitized = String(transactionId).trim().toLowerCase();

  if (!VALIDATION.TRANSACTION_ID_PATTERN.test(sanitized)) {
    errors.push('Transaction ID must be a valid UUID format.');
    return { isValid: false, errors: errors, sanitized: null };
  }

  return {
    isValid: true,
    errors: [],
    sanitized: sanitized
  };
}

/**
 * Validates date range for reports
 * @param {string|Date} startDate - Start date
 * @param {string|Date} endDate - End date
 * @return {ValidationResult} Validation result with {start, end} Date objects
 */
function validateDateRange(startDate, endDate) {
  const errors = [];
  const sanitized = {};

  // Validate start date
  const startResult = validateDate(startDate);
  if (!startResult.isValid) {
    errors.push('Start date: ' + startResult.errors.join(' '));
  } else {
    sanitized.start = startResult.sanitized;
  }

  // Validate end date
  const endResult = validateDate(endDate);
  if (!endResult.isValid) {
    errors.push('End date: ' + endResult.errors.join(' '));
  } else {
    sanitized.end = endResult.sanitized;
  }

  // Check that start <= end
  if (startResult.isValid && endResult.isValid) {
    if (sanitized.start > sanitized.end) {
      errors.push('Start date must be before or equal to end date.');
    }
  }

  return {
    isValid: errors.length === 0,
    errors: errors,
    sanitized: errors.length === 0 ? sanitized : null
  };
}

/**
 * Validates budget amount
 * @param {number|string} amount - Budget amount
 * @return {ValidationResult} Validation result
 */
function validateBudgetAmount(amount) {
  const errors = [];

  // Budget can be 0 (unlike transaction amount)
  if (amount === null || amount === undefined || amount === '') {
    return {
      isValid: true,
      errors: [],
      sanitized: 0
    };
  }

  // Convert to number
  let numAmount;
  if (typeof amount === 'string') {
    const cleanAmount = amount.replace(/[$,\s]/g, '');
    numAmount = parseFloat(cleanAmount);
  } else {
    numAmount = Number(amount);
  }

  // Check if valid number
  if (isNaN(numAmount)) {
    errors.push('Budget amount must be a valid number.');
    return { isValid: false, errors: errors, sanitized: null };
  }

  // Budget can be 0 or positive
  if (numAmount < 0) {
    errors.push('Budget amount cannot be negative.');
    return { isValid: false, errors: errors, sanitized: null };
  }

  // Check max range
  if (numAmount > VALIDATION.MAX_AMOUNT) {
    errors.push(`Budget amount cannot exceed $${VALIDATION.MAX_AMOUNT.toLocaleString()}.`);
    return { isValid: false, errors: errors, sanitized: null };
  }

  // Round to 2 decimal places
  numAmount = Math.round(numAmount * 100) / 100;

  return {
    isValid: true,
    errors: [],
    sanitized: numAmount
  };
}

/**
 * Validates tax deductibility percentage
 * @param {number|string} percentage - Deductibility percentage (0-100)
 * @return {ValidationResult} Validation result
 */
function validateDeductibilityPercentage(percentage) {
  const errors = [];

  if (percentage === null || percentage === undefined || percentage === '') {
    return {
      isValid: true,
      errors: [],
      sanitized: 0
    };
  }

  let numPercentage = Number(percentage);

  if (isNaN(numPercentage)) {
    errors.push('Deductibility percentage must be a number.');
    return { isValid: false, errors: errors, sanitized: null };
  }

  if (numPercentage < 0 || numPercentage > 100) {
    errors.push('Deductibility percentage must be between 0 and 100.');
    return { isValid: false, errors: errors, sanitized: null };
  }

  // Round to whole number
  numPercentage = Math.round(numPercentage);

  return {
    isValid: true,
    errors: [],
    sanitized: numPercentage
  };
}

/**
 * Sanitizes string input (removes leading/trailing whitespace, normalizes)
 * @param {string} input - Input string
 * @return {string} Sanitized string
 */
function sanitizeString(input) {
  if (!input) return '';
  return String(input).trim();
}

/**
 * Escapes HTML special characters to prevent injection
 * @param {string} unsafe - Unsafe string
 * @return {string} HTML-escaped string
 */
function escapeHtml(unsafe) {
  if (!unsafe) return '';
  return String(unsafe)
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#039;');
}

/**
 * Checks if a transaction might be a duplicate
 * @param {Object} transaction - Transaction to check
 * @param {string} sheetName - Sheet name to check against
 * @return {Object} {isDuplicate: boolean, matchCount: number}
 */
function checkDuplicateTransaction(transaction, sheetName) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName(sheetName);

    if (!sheet) {
      return { isDuplicate: false, matchCount: 0 };
    }

    const data = sheet.getDataRange().getValues();

    // Skip header row
    let matchCount = 0;
    for (let i = 1; i < data.length; i++) {
      const row = data[i];
      const rowDate = row[TRANSACTION_COLUMNS.DATE.index];
      const rowAmount = row[TRANSACTION_COLUMNS.AMOUNT.index];
      const rowSource = row[TRANSACTION_COLUMNS.SOURCE_VENDOR.index];

      // Check if date, amount, and source match
      if (rowDate && rowAmount && rowSource) {
        const dateMatch = new Date(rowDate).getTime() === transaction.date.getTime();
        const amountMatch = Math.abs(rowAmount - transaction.amount) < 0.01;
        const sourceMatch = String(rowSource).toLowerCase() === String(transaction.sourceOrVendor).toLowerCase();

        if (dateMatch && amountMatch && sourceMatch) {
          matchCount++;
        }
      }
    }

    return {
      isDuplicate: matchCount > 0,
      matchCount: matchCount
    };

  } catch (error) {
    logWarning('checkDuplicateTransaction', 'Could not check for duplicates', error.message);
    return { isDuplicate: false, matchCount: 0 };
  }
}

/**
 * Formats validation errors for display to user
 * @param {string[]} errors - Array of error messages
 * @return {string} Formatted error message
 */
function formatValidationErrors(errors) {
  if (!errors || errors.length === 0) {
    return '';
  }

  if (errors.length === 1) {
    return errors[0];
  }

  return 'Please fix the following errors:\n\n' + errors.map((e, i) => `${i + 1}. ${e}`).join('\n');
}
