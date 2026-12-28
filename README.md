# Restore GLP-1s Advocate Profile (action version)

A short, tap-based form that advocates fill out on their own as an action. Each
submission is saved to the "Advocate Profile Action Responses" Google Sheet, and
the advocate is emailed a one-page Advocate Profile PDF.

- `index.html`: the form (served by GitHub Pages)
- `apps-script/Code.gs`: the Sheet script that saves responses and emails the profile

## Setup

1. Open the "Advocate Profile Action Responses" Sheet, then **Extensions > Apps Script**.
2. Replace the code with `apps-script/Code.gs` and click **Save**.
3. Choose **testProfileEmail** in the function menu and click **Run**. Approve the permissions.
   A sample profile arrives in your inbox.
4. **Deploy > New deployment**, type **Web app**, Execute as **Me**, Who has access **Anyone**.
   Copy the web app URL (it ends in `/exec`).
5. Paste that URL into `SCRIPT_URL` near the top of the script in `index.html`.

After changing `Code.gs` later: **Deploy > Manage deployments > Edit (pencil) > Version: New version > Deploy**.
The URL stays the same.
