# LabourNet Housing - Cloud Sync (OneDrive)

This app is a static site (works on GitHub Pages). It stores data locally in your browser by default. To enable cloud sync so your whole team can share, you can connect it to OneDrive using Microsoft Graph (no Firebase needed).

## What you'll get
- Sign in with Microsoft account (work or personal)
- Save/Load a JSON file to your OneDrive App Folder
- Minimal permissions: `User.Read` and `Files.ReadWrite.AppFolder`

## How it works
- The site uses MSAL (Microsoft Authentication Library) in the browser to sign users in.
- It reads/writes a single JSON file (default: `requests.json`) inside the App's special OneDrive App Folder.
- Everyone signs in with their own Microsoft account; you can share the file by signing in on a common account or by building a simple sharer later.

## Set up (Azure App Registration)
1. Go to Azure Portal → Azure Active Directory → App registrations → New registration.
2. Name: "Ln Housing" (any).
3. Supported account types: Choose what you need. For most teams: "Accounts in any organizational directory and personal Microsoft accounts".
4. Redirect URI (Web): add your GitHub Pages URL, e.g. `https://<your-username>.github.io/<repo>/`.
   - For local testing, also add `http://localhost:5500/` if you use a simple local server.
5. After creation, copy the Application (client) ID.
6. API permissions → Add a permission → Microsoft Graph → Delegated permissions → add:
   - `User.Read`
   - `Files.ReadWrite.AppFolder`
   Grant admin consent if your tenant requires it.

## Configure the app
1. Copy `config.example.js` to `config.js` in the project root.
2. Fill the values:
   - `clientId`: your Application (client) ID
   - `authority`: usually leave as `https://login.microsoftonline.com/common` or set your tenant ID
   - `redirectUri`: must match the page URL you added in Azure (use the exact path for your GitHub Pages site)
   - Optional: change `appFolderName` or `dataFileName`

## Use it
- Deploy to GitHub Pages (Settings → Pages → serve from default branch).
- Open the page and click Sign In.
- Use Cloud Save to push your current data to OneDrive.
- Use Cloud Load to pull the latest shared data.

Notes:
- The App Folder is private per app. To collaborate, either use a single Microsoft account for the team or extend this to save under a normal OneDrive folder that you share (requires broader `Files.ReadWrite` permissions and slightly different API path).
- The service worker caches static assets. Cloud read/write always goes to network.

## Alternative without Microsoft/OneDrive
If OneDrive is not an option, consider:
- Supabase (Postgres + REST) — generous free tier, simple auth; works on GitHub Pages
- Appwrite — self-host or cloud, database + storage
- Google Drive (via Google Picker + Drive API) — similar sign-in and file model

If you want, we can wire Supabase next as a fully hosted database path (no Firebase).
