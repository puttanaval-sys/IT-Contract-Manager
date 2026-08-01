# IT Contract & Expiry Manager V2

## Features
Admin login, password change, Excel bulk import/export, search/filter, vendor-wise reports, document attachments, database backup download, and configurable email reminders.

## Default login
Username: admin
Password: Admin@123

**Change this immediately after first login.**

You can set a different initial password before first run with the Windows environment variable `ADMIN_PASSWORD`.

## Install
1. Install Python 3.10+.
2. Extract to `C:\ITContractManagerV2`.
3. Open Command Prompt:
   `cd C:\ITContractManagerV2`
4. Create environment:
   `python -m venv .venv`
5. Activate:
   `.venv\Scripts\activate`
6. Install:
   `pip install -r requirements.txt`
7. Set SMTP variables (Microsoft 365 example):
   `set SMTP_HOST=smtp.office365.com`
   `set SMTP_PORT=587`
   `set SMTP_USER=it@yourcompany.com`
   `set SMTP_PASSWORD=YOUR_SMTP_PASSWORD_OR_APP_PASSWORD`
   `set SMTP_FROM=it@yourcompany.com`
   `set SECRET_KEY=USE-A-LONG-RANDOM-VALUE`
8. Start:
   `python app.py`
9. Open `http://localhost:5000`

## Excel import for 100 records
Go to **Excel Import > Download Excel Template**. Fill one row per item. Required columns:
Name, Category, Expiry Date.
Other columns are optional. Dates should preferably be `YYYY-MM-DD`.

## Automatic email reminders
The application sends mail when today's days-left value matches the record's Reminder Days, default:
90,60,30,15,7,1

For daily automation, use Windows Task Scheduler:
Program:
`C:\ITContractManagerV2\.venv\Scripts\python.exe`
Arguments:
`C:\ITContractManagerV2\reminder_job.py`
Start in:
`C:\ITContractManagerV2`

The Flask application must be running.

## Backup
Use the **Backup** button after login. It creates a ZIP containing the application database and uploads. Store the backup outside the server too.

## Security
This is an internal starter system. Do not expose it directly to the internet. Use HTTPS/reverse proxy and proper authentication/authorization if deployed beyond a trusted LAN. Protect SMTP credentials and backups.
