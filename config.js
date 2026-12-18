// Settings for the Harmony House app. See SETUP.md.
window.CONFIG = {
  // Application (client) ID of the Microsoft app registration. This is the HH Ledger's registration;
  // the app's address must be added to it as a redirect URI first (SETUP.md, step 2).
  CLIENT_ID: '1f7292cb-c413-48e3-b150-31ebd576ad28',

  // Where the workbook is inside the OneDrive, with folders separated by /.
  // If the file isn't there, the app creates it the first time an admin sets it up.
  FILE_PATH: 'Harmony House/Harmony House.xlsx',

  // A folder next to the workbook that gets one backup copy on each day changes are saved.
  // Set to '' to turn daily backups off.
  BACKUP_FOLDER: 'Backups',

  // Microsoft endpoints for personal accounts (Microsoft 365 Family). Leave as they are.
  AUTHORITY: 'https://login.microsoftonline.com/consumers/oauth2/v2.0',
  GRAPH: 'https://graph.microsoft.com/v1.0',
};
