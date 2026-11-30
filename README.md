# Assin Nsuta SHS — 2V/A 1 Attendance Management System

A Google Apps Script (HTML Service) web application backed by Google Sheets for managing daily attendance, holiday blocks, audit logs, absenteeism rankings, and printable/CSV reports for Class **2V/A 1** at **Assin Nsuta Senior High School**.

## Files in This Repository
- `Code.gs` — Backend Google Apps Script logic, authentication, sheet initialization, holiday checks, and reporting.
- `Index.html` — Frontend user interface and client-side report/roster views.
- `logo.png` — School crest asset.

## Deployment in Google Apps Script
1. Open your target Google Sheet and go to **Extensions > Apps Script**.
2. Add the backend code to `Code.gs` and create an HTML file named `Index` with the contents of `Index.html`.
3. Under **Project Settings > Script Properties**, set `INITIAL_ADMIN_PASSWORD` (at least 12 characters) and optionally `PASSWORD_PEPPER`.
4. Run `initializeSystem()` once from the Apps Script editor.
5. Deploy as a **Web app** (**Execute as: Me**) with appropriate Google account access, then sign in as `admin` and change the temporary password.