# Aira-Tracker

This repository contains:

## `backend/` — WISER Goals app (backend + frontend)

A full backend for the **WISER Goals** app — an identity-driven goal tracker
built on the **W·I·S·E·R** chain (Who · Inspiration · Strategy · Execution ·
Review). It ships a zero-dependency Node.js REST API with SQLite persistence,
plus the React prototype it powers, served as static files.

```bash
cd backend
npm run seed   # create schema + demo data
npm start      # http://localhost:4000
```

See **[backend/README.md](backend/README.md)** for the full architecture, API
reference, data model, and testing guide.

## Google Apps Script utilities (root)

`OnlineAttendance.gs` and `AttendWksht.gs` are standalone Google Apps Script
files for an online-service attendance / confirmation-email workflow. They run
inside Google Sheets and are unrelated to the WISER backend above.
