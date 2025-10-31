/**
 * Creates the permanent User Guide & FAQ sheet (stays after setup)
 */
/**
 * Creates the permanent User Guide & FAQ sheet (separate from Welcome sheet)
 */
function createUserGuideSheet(ss) {
  const sheetName = '📖 Help & FAQ';
  
  // Check if it already exists
  let sheet = ss.getSheetByName(sheetName);
  
  if (sheet) {
    // If it exists, delete it first
    ss.deleteSheet(sheet);
    SpreadsheetApp.flush();
  }
  
  // Create a brand new sheet with this name
  sheet = ss.insertSheet(sheetName);
  
  // Hide gridlines for cleaner look
  sheet.setHiddenGridlines(true);
  
  // Brand colors
  const brandTeal = '#4db8a8';
  const brandOrange = '#f7941d';
  const lightBlue = '#dbeafe';
  const lightYellow = '#fef3c7';
  const lightGreen = '#d1fae5';
  const lightRed = '#fee2e2';
  const headerGray = '#374151';
  
  // Two-column layout
  sheet.setColumnWidth(1, 50);   // Left margin
  sheet.setColumnWidth(2, 800);  // Main content
  sheet.setColumnWidth(3, 50);   // Right margin
  
  let currentRow = 1;
  
  // Top spacing
  sheet.setRowHeight(currentRow, 20);
  currentRow++;
  
  // ============================================
  // MAIN HEADER
  // ============================================
  
  sheet.getRange(currentRow, 2)
    .setValue('📖 USER GUIDE & FAQ')
    .setBackground(brandTeal)
    .setFontColor('#ffffff')
    .setFontSize(28)
    .setFontWeight('bold')
    .setHorizontalAlignment('center')
    .setVerticalAlignment('middle');
  sheet.setRowHeight(currentRow, 60);
  currentRow++;
  
  sheet.getRange(currentRow, 2)
    .setValue('Quick reference guide for your expense tracker')
    .setBackground('#3a9688')
    .setFontColor('#ffffff')
    .setFontSize(14)
    .setFontStyle('italic')
    .setHorizontalAlignment('center');
  sheet.setRowHeight(currentRow, 35);
  currentRow++;
  
  // Spacing
  sheet.setRowHeight(currentRow, 25);
  currentRow++;
  
  // ============================================
  // HOW TO USE SECTION
  // ============================================
  
  sheet.getRange(currentRow, 2)
    .setValue('🎯 HOW TO USE YOUR TRACKER')
    .setBackground(headerGray)
    .setFontColor('#ffffff')
    .setFontSize(18)
    .setFontWeight('bold')
    .setHorizontalAlignment('center');
  sheet.setRowHeight(currentRow, 45);
  currentRow++;
  
  const howToItems = [
    {
      title: '➕ Adding Transactions',
      content: 
        'Quick Entry: Click 💰 Tracker → Quick Entry\n' +
        '  • Add one transaction at a time\n' +
        '  • Choose income or expense\n' +
        '  • Fill in date, amount, category, and notes\n\n' +
        'Bulk Entry: Click 💰 Tracker → Bulk Entry\n' +
        '  • Add multiple transactions at once\n' +
        '  • Perfect for weekly expense logging\n\n' +
        'CSV Import: Click 💰 Tracker → Import Transactions\n' +
        '  • Upload bank statements or credit card exports\n' +
        '  • Map columns to match your data\n' +
        '  • Import hundreds of transactions instantly'
    },
    {
      title: '📊 Viewing Your Dashboard',
      content:
        'The Dashboard tab shows your financial overview:\n' +
        '  • Total Income, Expenses, and Net Profit\n' +
        '  • Budget vs Actual comparison\n' +
        '  • TOP 10 spending categories\n\n' +
        'Change Date Range: Click 💰 Tracker → Change Dashboard Dates\n' +
        '  • View this week, this month, this quarter, or custom dates\n' +
        '  • All metrics update automatically'
    },
    {
      title: '💵 Setting Your Budget',
      content:
        'Click 💰 Tracker → Set Budget\n' +
        '  • Enter monthly budget amounts for each expense category\n' +
        '  • Set an optional monthly income goal\n' +
        '  • Budget sheet shows monthly and yearly totals\n\n' +
        'The Budget tab also shows:\n' +
        '  • Current spending vs budget for selected month\n' +
        '  • How much budget remains\n' +
        '  • Percentage of budget used'
    },
    {
      title: '📋 Generating Reports',
      content:
        'Click 💰 Tracker → Reports and choose:\n\n' +
        'P&L Statement: Shows income and expenses by category\n' +
        'Category Breakdown: Detailed spending analysis with percentages\n' +
        'Transaction Details: Complete list of all transactions\n' +
        'Tax Summary: Quarterly tax estimates with deductibility\n\n' +
        'All reports are created as new tabs in the Reports section'
    },
    {
      title: '🏷️ Managing Categories',
      content:
        'Click 💰 Tracker → Settings → Manage Categories\n' +
        '  • Add, edit, or remove income sources\n' +
        '  • Add, edit, or remove expense categories\n' +
        '  • Set tax deductibility % for each expense category\n' +
        '  • Categories automatically alphabetize\n' +
        '  • Budget and Dashboard update automatically'
    },
    {
      title: '📦 Archiving Old Years',
      content:
        'Click 💰 Tracker → Settings → Archive Year\n' +
        '  • Move old years to separate archive sheets\n' +
        '  • Keeps your main Income/Expenses sheets fast\n' +
        '  • Archives are read-only to preserve history\n' +
        '  • You cannot archive the current year'
    }
  ];
  
  howToItems.forEach(item => {
    sheet.getRange(currentRow, 2)
      .setValue(item.title)
      .setFontSize(15)
      .setFontWeight('bold')
      .setBackground(lightGreen)
      .setFontColor('#047857');
    sheet.setRowHeight(currentRow, 35);
    currentRow++;
    
    sheet.getRange(currentRow, 2)
      .setValue(item.content)
      .setFontSize(12)
      .setBackground('#f0fdf4')
      .setWrap(true)
      .setVerticalAlignment('top');
    sheet.setRowHeight(currentRow, 180);
    currentRow++;
    
    sheet.setRowHeight(currentRow, 15);
    currentRow++;
  });
  
  // Spacing
  sheet.setRowHeight(currentRow, 25);
  currentRow++;
  
  // ============================================
  // FAQ SECTION
  // ============================================
  
  sheet.getRange(currentRow, 2)
    .setValue('❓ FREQUENTLY ASKED QUESTIONS')
    .setBackground(headerGray)
    .setFontColor('#ffffff')
    .setFontSize(18)
    .setFontWeight('bold')
    .setHorizontalAlignment('center');
  sheet.setRowHeight(currentRow, 45);
  currentRow++;
  
  const faqs = [
    {
      q: 'How do I edit or delete a transaction?',
      a: 'Go to the Income or Expenses tab and edit the row directly. To delete, right-click the row number and select "Delete row". Monthly and Year summaries update automatically.'
    },
    {
      q: 'Why does my Dashboard show zeros or blanks?',
      a: 'This is a Google Sheets bug that sometimes happens when copying templates. Fix: Click 💰 Tracker → Refresh Dashboard Formulas. This re-links all the formulas and your data will appear.'
    },
    {
      q: 'Can I customize the categories?',
      a: 'Yes! Click 💰 Tracker → Settings → Manage Categories. Add, remove, or rename any category. Your Budget and Dashboard will update automatically.'
    },
    {
      q: 'What does "deductibility" mean?',
      a: 'Tax deductibility is the percentage of an expense you can deduct on your taxes. Example: Business meals are typically 50% deductible. Most business expenses are 100% deductible. Adjust these in the Category Manager to match IRS rules for your situation.'
    },
    {
      q: 'How do quarterly estimated taxes work?',
      a: 'Generate a Tax Summary report for the FULL YEAR (Jan 1 - Dec 31). The report calculates your estimated quarterly payment. You pay the SAME amount 4 times per year on the IRS due dates (April, June, September, January).'
    },
    {
      q: 'Why aren\'t my new categories showing on the Dashboard?',
      a: 'The TOP 10 section only shows categories where you\'ve actually spent money. Add some transactions in that category, and it will appear automatically (sorted by spending amount).'
    },
    {
      q: 'Can I use this for multiple businesses?',
      a: 'Each copy of this tracker is designed for one business. Make a separate copy (File → Make a copy) for each business you want to track separately.'
    },
    {
      q: 'How do I change the Dashboard date range?',
      a: 'Click 💰 Tracker → Change Dashboard Dates. Choose a preset (This Month, This Quarter, etc.) or enter custom dates. All Dashboard sections update instantly.'
    },
    {
      q: 'Where do my reports go?',
      a: 'All generated reports appear as new tabs in the Reports section (look for purple tabs after → REPORTS). Each report is a separate sheet you can rename, print, or export.'
    },
    {
      q: 'Why isn\'t my Budget updating?',
      a: 'If you added new categories, click 💰 Tracker → Settings → Sync Budget Categories to refresh the Budget sheet with your latest categories.'
    }
  ];
  
  faqs.forEach(faq => {
    sheet.getRange(currentRow, 2)
      .setValue('Q: ' + faq.q)
      .setFontSize(13)
      .setFontWeight('bold')
      .setBackground(lightBlue)
      .setFontColor('#1e40af')
      .setWrap(true);
    sheet.setRowHeight(currentRow, 35);
    currentRow++;
    
    sheet.getRange(currentRow, 2)
      .setValue('A: ' + faq.a)
      .setFontSize(12)
      .setBackground('#f0f9ff')
      .setWrap(true)
      .setVerticalAlignment('top');
    sheet.setRowHeight(currentRow, 65);
    currentRow++;
    
    sheet.setRowHeight(currentRow, 10);
    currentRow++;
  });
  
  // Spacing
  sheet.setRowHeight(currentRow, 25);
  currentRow++;
  
  // ============================================
  // TROUBLESHOOTING SECTION
  // ============================================
  
  sheet.getRange(currentRow, 2)
    .setValue('🔧 TROUBLESHOOTING TIPS')
    .setBackground('#dc2626')
    .setFontColor('#ffffff')
    .setFontSize(18)
    .setFontWeight('bold')
    .setHorizontalAlignment('center');
  sheet.setRowHeight(currentRow, 45);
  currentRow++;
  
  const troubleshooting = [
    {
      problem: '⚠️ Dashboard shows blanks or zeros',
      solution: 'Click 💰 Tracker → Refresh Dashboard Formulas\n\nThis fixes the Google Sheets "ghost reference" bug that sometimes occurs when copying templates. Your data is there - the formulas just need to be refreshed.'
    },
    {
      problem: '⚠️ Key Metrics disappeared after adding categories',
      solution: 'Click 💰 Tracker → Refresh Dashboard Formulas\n\nThis restores all Dashboard formulas including income, expenses, and profit totals.'
    },
    {
      problem: '⚠️ Budget not showing my categories',
      solution: 'Click 💰 Tracker → Settings → Sync Budget Categories\n\nThis updates the Budget sheet with any categories you\'ve added or changed.'
    },
    {
      problem: '⚠️ TOP 10 categories not updating',
      solution: 'The TOP 10 section shows the highest spending categories. If you added a new category but haven\'t spent anything in it yet, it won\'t appear until you add transactions.'
    },
    {
      problem: '⚠️ Reports not generating',
      solution: 'Make sure you have transactions in the date range you selected. If your Income or Expenses sheets are empty, reports will have no data to show.'
    },
    {
      problem: '⚠️ Budget Health showing wrong numbers',
      solution: '1. Make sure you\'ve set a monthly budget (💰 Tracker → Set Budget)\n2. Check that the Dashboard date range is correct\n3. The Budget Health section prorates your monthly budget based on the selected date range'
    },
    {
      problem: '⚠️ CSV import not working',
      solution: 'Your CSV must have columns for Date, Description, and Amount (at minimum). The import wizard helps you map your bank\'s column names to the tracker\'s fields.'
    },
    {
      problem: '⚠️ Menu not appearing at the top',
      solution: 'Close the spreadsheet completely and reopen it. If that doesn\'t work, click Extensions → Apps Script, then close the script editor and reopen the spreadsheet.'
    }
  ];
  
  troubleshooting.forEach(item => {
    sheet.getRange(currentRow, 2)
      .setValue(item.problem)
      .setFontSize(13)
      .setFontWeight('bold')
      .setBackground(lightYellow)
      .setFontColor('#92400e')
      .setWrap(true);
    sheet.setRowHeight(currentRow, 32);
    currentRow++;
    
    sheet.getRange(currentRow, 2)
      .setValue(item.solution)
      .setFontSize(12)
      .setBackground('#fffbeb')
      .setWrap(true)
      .setVerticalAlignment('top');
    sheet.setRowHeight(currentRow, 75);
    currentRow++;
    
    sheet.setRowHeight(currentRow, 10);
    currentRow++;
  });
  
  // Spacing
  sheet.setRowHeight(currentRow, 25);
  currentRow++;
  
  // ============================================
  // PRO TIPS SECTION
  // ============================================
  
  sheet.getRange(currentRow, 2)
    .setValue('💡 PRO TIPS FOR SUCCESS')
    .setBackground(brandOrange)
    .setFontColor('#ffffff')
    .setFontSize(18)
    .setFontWeight('bold')
    .setHorizontalAlignment('center');
  sheet.setRowHeight(currentRow, 45);
  currentRow++;
  
  const tips = [
    '✓  Add transactions weekly to stay current and avoid backlog',
    '✓  Use descriptive notes so you remember what each transaction was for at tax time',
    '✓  Review your Dashboard monthly to spot spending trends',
    '✓  Set realistic budgets based on your actual spending patterns',
    '✓  Archive old years annually to keep your tracker running fast',
    '✓  Run the Tax Summary report quarterly to stay prepared for estimated taxes',
    '✓  Keep receipts for transactions over $75 (IRS requirement)',
    '✓  Export reports to PDF when sharing with your accountant or bookkeeper',
    '✓  Categorize consistently - don\'t mix personal and business expenses',
    '✓  Back up your tracker periodically (File → Make a copy with date in name)'
  ];
  
  tips.forEach(tip => {
    sheet.getRange(currentRow, 2)
      .setValue(tip)
      .setFontSize(12)
      .setBackground('#fff7ed')
      .setWrap(true);
    sheet.setRowHeight(currentRow, 28);
    currentRow++;
  });
  
  // Spacing
  sheet.setRowHeight(currentRow, 25);
  currentRow++;
  
  // ============================================
  // NEED MORE HELP
  // ============================================
  
  sheet.getRange(currentRow, 2)
    .setValue('📧 NEED MORE HELP?')
    .setBackground(brandTeal)
    .setFontColor('#ffffff')
    .setFontSize(16)
    .setFontWeight('bold')
    .setHorizontalAlignment('center');
  sheet.setRowHeight(currentRow, 40);
  currentRow++;
  
  sheet.getRange(currentRow, 2)
    .setValue(
      'If you have questions not covered here:\n\n' +
      '• Visit: www.balancewisebooks.com/support\n' +
      '• Email: support@balancewisebooks.com\n\n' +
      'We\'re here to help you succeed!'
    )
    .setFontSize(12)
    .setBackground('#ecfdf5')
    .setHorizontalAlignment('center')
    .setWrap(true);
  sheet.setRowHeight(currentRow, 90);
  currentRow++;
  
  // Bottom spacing
  sheet.setRowHeight(currentRow, 30);
  
  logInfo('createUserGuideSheet', 'Help & FAQ sheet created as separate tab');
}