// App settings. Safe to publish: nothing here is secret or personal.
window.APP_CONFIG = {
  version: '1.0.1',

  // Application (client) ID from the Microsoft Entra app registration.
  // Leave empty to run in demo mode with sample data.
  clientId: '2453da8d-bbe3-4160-ab69-03b91aa4e38a',
  authority: 'https://login.microsoftonline.com/common',

  // Least privilege: OneDrive files only. No mail, contacts or calendar.
  scopes: ['Files.ReadWrite'],

  // The spreadsheet itself is picked in the app after sign-in.
  // This is the tab it opens by default.
  sheetName: 'OVERALL PROGRESS',
};
