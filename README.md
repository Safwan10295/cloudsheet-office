# Cloudsheet Office

[VibeOffice](https://github.com/tcchen2026/VibeOffice) (spreadsheet, documents, slides; Apache-2.0, by TC Chen) in a Mac app, with OneDrive sign-in added. The files in `public/` are VibeOffice's, unchanged.

## Install on a MacBook

1. Open the repository's **Releases** page and download the `.dmg` (one file for Apple and Intel Macs).
2. Open it and drag **Cloudsheet Office** into **Applications**.
3. Open the app. macOS blocks it the first time (it is not signed with a paid Apple developer account): go to System Settings > Privacy & Security and click **Open Anyway**.

To build a new installer: Actions > Mac installer > Run workflow.

## OneDrive

**Without setup:** install Microsoft's OneDrive app, sign in, and open and save files in the OneDrive folder.

**Signing in inside the app** needs an ID from Microsoft, once:

1. https://entra.microsoft.com > App registrations > New registration (Microsoft may ask for a free Azure account).
2. Choose the account type that includes personal Microsoft accounts.
3. Authentication > Add a platform > **Mobile and desktop applications**, redirect URI `http://localhost`.
4. Copy the **Application (client) ID**. In the app: Go > OneDrive, paste it, Sign in.

Then: click a file in the OneDrive window to open it, Save uploads it, and Save As asks "This computer or OneDrive". If the file changed on OneDrive meanwhile, you are asked before anything is replaced.

## Limits

- Macros are kept but never run. Power Query and Power Pivot are kept but not executed. PivotTables you create are static summaries.
- No live co-authoring. Saving needs an internet connection for OneDrive files.
- Recovery copies of unsaved work are under Go > Show Recovery Folder.
- Full list of spreadsheet limits: https://github.com/tcchen2026/VibeOffice/blob/main/docs/ledger.md

## Development

`npm start` runs it. `npm test` drives it with a stand-in OneDrive.
