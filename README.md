# ALWAFA TAIF · Duty Schedule Tool

A mobile-first, static duty schedule generator. No login, PIN, database, or schedule persistence.

## Features
- Seven prefilled staff records
- Exact shift-code lookup from `shifts.json` (converted from the supplied `SHIFT_MASTER.xlsx`)
- One-shift schedules and Off Day support
- Editable remarks
- Excel and PNG export (browser libraries loaded from CDN)
- Date and weekday header

## Deploy to Vercel
1. Create a new GitHub repository.
2. Upload all files and folders from this project (keep `index.html` and `shifts.json` together).
3. In Vercel, choose **Add New → Project**, import the GitHub repository, and deploy.
4. No framework preset or build command is required; use the static site defaults.

No GitHub Actions workflow is used. Vercel performs its own deployment when connected to GitHub.
