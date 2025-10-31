/**
 * ═══════════════════════════════════════════════════════════════════
 * BUSINESS SETTINGS - Manage Business Information
 * ═══════════════════════════════════════════════════════════════════
 */

/**
 * Shows Business Settings sidebar
 */
function showBusinessSettings() {
  const html = HtmlService.createTemplateFromFile('BusinessSettings')
    .evaluate()
    .setTitle('Business Information')
    .setWidth(450);
  SpreadsheetApp.getUi().showSidebar(html);
  logDebug('showBusinessSettings', 'Business Settings sidebar opened');
}

/**
 * Gets current business information
 */
function getBusinessInfo() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const props = PropertiesService.getDocumentProperties();
    
    return {
      success: true,
      data: {
        businessName: props.getProperty('businessName') || '',
        ownerName: props.getProperty('ownerName') || '',
        email: props.getProperty('email') || Session.getEffectiveUser().getEmail(),
        phone: props.getProperty('phone') || '',
        address: props.getProperty('address') || '',
        taxId: props.getProperty('taxId') || '',
        fiscalYearStart: props.getProperty('fiscalYearStart') || 'January'
      }
    };
  } catch (error) {
    logError('getBusinessInfo', 'Failed to get business info', error.message);
    return { success: false, error: error.message };
  }
}

/**
 * Saves business information
 */
function saveBusinessInfo(businessData) {
  try {
    logInfo('saveBusinessInfo', 'Saving business information');
    
    const props = PropertiesService.getDocumentProperties();
    
    props.setProperty('businessName', businessData.businessName || '');
    props.setProperty('ownerName', businessData.ownerName || '');
    props.setProperty('email', businessData.email || '');
    props.setProperty('phone', businessData.phone || '');
    props.setProperty('address', businessData.address || '');
    props.setProperty('taxId', businessData.taxId || '');
    props.setProperty('fiscalYearStart', businessData.fiscalYearStart || 'January');
    
    logInfo('saveBusinessInfo', 'Business information saved successfully');
    
    return {
      success: true,
      message: 'Business information saved successfully!'
    };
    
  } catch (error) {
    logError('saveBusinessInfo', 'Failed to save business info', error.message);
    return { success: false, error: 'System error: ' + error.message };
  }
}