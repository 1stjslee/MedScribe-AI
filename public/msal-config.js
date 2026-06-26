/*
  Copy this file to msal-config.js and fill in values.
  DO NOT commit client secrets here. This is client-side only and uses delegated auth.
*/
window.msalConfig = {
  auth: {
    clientId: '80e6ac51-e941-4a07-843b-5215d29f7be4',
    authority: 'https://login.microsoftonline.com/94d246d3-c001-4a4a-b084-53b9691b04ff',
    redirectUri: window.location.origin
  }
};

// The site id for your SharePoint site (use /sites endpoint to resolve if needed)
window.graphSiteId = '6e5b447c-3153-4766-804c-4dbb616314a2';
window.graphFolderPath = 'Mediscribe';

// Scopes required for upload
window.msalLoginRequest = {
  scopes: ['User.Read', 'Sites.ReadWrite.All']
};
