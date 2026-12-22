# Working on this app

## Apps Script backend: always version-stamp it
Keith pastes the Google Apps Script backend by hand, so every backend file you give him must make the version obvious:

1. The very first lines of the file are a header with a version number and the date and time (Central):
   ```
   // ============================================================
   // MASLINFLIX BACKEND · vN.N · YYYY-MM-DD HH:MM CT
   // (one line on what changed)
   // ============================================================
   var SCRIPT_VERSION = 'vN.N · YYYY-MM-DD HH:MM';
   ```
2. Bump the number and time on every change, however small.
3. Put the version in the file name you send (e.g. `..._backend_v5.5.gs`).
4. The script returns `SCRIPT_VERSION` in its responses (as `script`), and the app shows it in Settings or the footer, so Keith can confirm which version is actually deployed (not just pasted). If the script doesn't report one, the app says "v? (older script)".
5. Keep the current backend source committed in this repo under `backend/` (no secrets in it: passwords and API keys live in Script Properties), so it's never lost between chats.
6. Remind him that pasting isn't enough: Deploy → Manage deployments → edit → Version: New version → Deploy.
