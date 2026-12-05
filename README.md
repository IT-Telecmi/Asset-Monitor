# TeleCMI Asset Portal - Google Apps Script version

The site runs on Google Apps Script. Excel files, saved copies and logins are kept in your Google Drive.
GitHub only keeps a copy of the code. **Never upload Excel files or portal-db.json to GitHub.**

## Before you start
- Use a company Google account approved for this data (the Excel files hold sensitive information).
- Test with a sheet of made-up data first.

## Setup (once)
1. Open https://script.google.com and click **New project**. Name it `TeleCMI Asset Portal`.
2. Open `Code.gs`, delete what is there, paste all of this repository's `Code.gs`, and save.
3. Click **+** next to Files, choose **HTML**, name it exactly `Index`. Delete what is there,
   paste all of `Index.html`, and save. It is a large file, so use "Copy raw file" on GitHub.
4. At the top choose the function **setup** and click **Run**. Allow the Google Drive permission it asks for.
5. The **Execution log** shows username `superadmin` and a temporary password.
6. Click **Deploy > New deployment**, choose type **Web app**.
   - Execute as: **Me**
   - Who has access: **Anyone**
7. Click **Deploy** and copy the **Web app URL** (ends with `/exec`).
8. Open the URL, log in, then go to **Logins > Reset password** and set your own Super Admin password.
9. Create the other logins and upload your Excel files.

"Anyone" means anyone with the link can see the login page. Data needs a portal username and password.
If your account does not offer "Anyone", your Google Workspace administrator has restricted it.

## Updating the code later
Paste the new files, then **Deploy > Manage deployments > Edit > Version: New version > Deploy**.
The URL stays the same. (A "New deployment" would give a different URL.)

## Important
- Files are saved in the Drive folder **TeleCMI Asset Portal Data**. Do not share, rename its files or delete it.
- Anyone who can edit the Apps Script project or open that Drive folder can read everything.
- Forgot the Super Admin password: run **resetSuperAdminPassword** in the editor.
- Sessions end after 6 hours without use. Others' changes show within about 20 seconds.
- Screen rule: Admin-only editing limits are enforced on screen; any login can download the whole Excel file.
- Data in the old Python portal is not moved automatically. Export the latest Excel there and upload it here.
