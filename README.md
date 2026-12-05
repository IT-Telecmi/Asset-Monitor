# TeleCMI Asset Portal

Shared asset monitor for the asset workbook. Needs only Python 3.9+.

**Never add Excel files, the `data` folder or passwords to this repository.** Keep the repository **Private**.

## Run in GitHub Codespaces
1. Open this repository > **Code** > **Codespaces** > **Create codespace on main**.
2. In the terminal run: `python3 server.py`
3. First time only: type the Admin username and password.
4. Open the **Ports** tab and open port **8000** in the browser (not the preview pane).
5. Leave the port visibility **Private**. A Public port lets anyone with the link reach the login page.

Notes
- A Private port works only for the person who created the codespace.
- The codespace stops when idle. Open it again and run `python3 server.py`; data is kept.
- Accounts and saved files are in `/workspaces/asset-portal-data`, outside the repository.
  **Deleting the codespace deletes them**, and GitHub deletes unused codespaces automatically.
  Export the Excel after important changes.

## Run on an office computer (for team use)
Install Python, double-click `start-portal.bat`, open http://localhost:8000 and create the Admin.
Other users open the network address shown in the window. Back up the `data` folder.
Keep it on the office network only.
