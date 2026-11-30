# Assin Nsuta SHS — 2V/A 1 Attendance Management System

A Google Apps Script (HTML Service) attendance application backed by Google Sheets for Class **2V/A 1** at **Assin Nsuta Senior High School**.

## Features
- Salted and peppered SHA-256 authentication with session caching and forced password change on first login
- Daily attendance register for the 47-student class roster (`Present`, `Absent`, `Late`) with search and validation
- School holiday blocking so attendance cannot be submitted on registered holidays
- Audit trail (`AttendanceAudit`), student history, absenteeism ranking, attendance performance bands, and CSV/print reports
- Backup-first term reset (`resetAttendanceForNewTerm()`) that creates an `AttendanceBackup_*` sheet before clearing class rows

## Repository Files
- `Code.gs` — Google Apps Script backend, sheet initialization, authentication, holiday rules, reporting, and term reset
- `index.html` — Frontend interface (create as `Index` in the Google Apps Script HTML editor)
- `logo.png` — School crest image

## Setup in Google Apps Script
1. Open your target Google Sheet and select **Extensions > Apps Script**.
2. Paste `Code.gs` into the script editor and create an HTML file named `Index` with the contents of `index.html`.
3. Under **Project Settings > Script Properties**, add `INITIAL_ADMIN_PASSWORD` (at least 12 characters) and optionally `PASSWORD_PEPPER`.
4. Run `initializeSystem()` once from the Apps Script editor and authorize permissions.
5. Deploy as a **Web app** (**Execute as: Me**), open the generated `/exec` Web App URL, sign in as `admin`, and set a permanent password.