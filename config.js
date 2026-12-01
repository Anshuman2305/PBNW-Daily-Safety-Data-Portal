/**
 * PBNW Daily Safety Data Portal — Site Configuration
 *
 * After deploying google-apps-script/Code.gs as a Google Apps Script Web App:
 * Paste your Web App URL (ending in /exec) below and commit to GitHub.
 * All users opening your GitHub Pages website will automatically connect to
 * the shared Google Sheet database without needing any manual setup.
 *
 * You can also configure or override this URL at any time from the portal UI
 * via the "Google Sheet Sync" button in the top navigation bar.
 */
window.PBNW_CONFIG = {
  PROJECT_NAME: 'PBNW',
  // Example: 'https://script.google.com/macros/s/AKfycbx.../exec'
  APPS_SCRIPT_URL: 'https://script.google.com/macros/s/AKfycbzHEzPDnBezIMpkBjnHIcYCdSH9r83dMbQkN6cSbqmtVSj7AlPX2YXDorXex6VUvTGV/exec',
  // Optional: only needed if you set CONFIG.API_TOKEN in google-apps-script/Code.gs
  API_TOKEN: ''
};
