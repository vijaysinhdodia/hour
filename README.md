# Cash Counter Report - setup

1. Google Sheet: new Sheet > Extensions > Apps Script > paste google/Code.gs >
   Deploy > New deployment > Web app (Execute as: Me, Access: Anyone) > copy the URL (ends with /exec).
   Delete any old "Hourly" and "Daily" tabs. After any code change: Manage deployments > pencil > New version > Deploy.
2. GitHub: upload all files (including .github/workflows/build-apk.yml and .gitignore).
   Settings > Secrets and variables > Actions > New secret: name SHEET_URL, value = the /exec URL.
3. Actions > Build APK > Run workflow. Download CashCounter-APK from Artifacts, unzip, install app-debug.apk.
4. In the app, tap the status line in the green header to re-check the connection.

Rules: Entry = this hour only (total = sum). Bills = running total till now;
hourly Bills = typed total - total of previous hours' bills (never negative). S/P = hourly Bills x 10 / CC, rounded down.
