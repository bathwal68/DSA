// Copy this file to config.js and fill in your Azure App Registration details.
// This config is used by onedrive.js (MSAL + Microsoft Graph)

window.OneDriveConfig = {
  msal: {
    clientId: "YOUR_AZURE_APP_CLIENT_ID",
    authority: "https://login.microsoftonline.com/common", // or your tenant ID
    redirectUri: window.location.origin + (window.location.pathname.endsWith('/') ? window.location.pathname : window.location.pathname.replace(/[^/]+$/, ''))
  },
  scopes: ["User.Read", "Files.ReadWrite.AppFolder"],
  appFolderName: "Ln", // default subfolder name
  // File name to store inside the chosen folder
  dataFileName: "requests.json",
  // Optional: point to a SHARED FOLDER in YOUR OneDrive (owner’s), so everyone reads/writes there.
  // Steps: Create a folder in your OneDrive, click Share -> create a link that allows edit (prefer sign-in required),
  // paste that URL here. If set, the app will use this folder instead of AppFolder.
  // Example: "https://1drv.ms/f/s!AbCdEFGH..."  (leave empty to use AppFolder per-user)
  sharedLinkUrl: ""
};
