/*
  Copy this file to msal-config.js and fill in values.
  DO NOT commit client secrets here. This is client-side only and uses delegated auth.
*/
const msalConfig = {
  auth: {
    clientId: 'YOUR_CLIENT_APP_ID',
    authority: 'https://login.microsoftonline.com/YOUR_TENANT_ID',
    redirectUri: window.location.origin
  }
};

// The site id for your SharePoint site (use /sites endpoint to resolve if needed)
const graphSiteId = 'YOUR_SHAREPOINT_SITE_ID';
const graphFolderPath = 'Mediscribe';

// Scopes required for upload
const msalLoginRequest = {
  scopes: ['User.Read', 'Sites.ReadWrite.All']
};
