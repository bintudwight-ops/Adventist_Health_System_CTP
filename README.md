# Adventist Health System SL – Computer Training Program

## Folder
index.html · manifest.json · sw.js
css/ (style.css, modern.css) · js/ (config.js, app.js, reports.js, extras.js) · backend/Code.gs
assets/images (including app icons) · assets/vendor (PDF and picture utilities, kept inside the app)

## Setup or update
1. Make a copy of your Google Sheet first (File > Make a copy).
2. Extensions > Apps Script > replace everything with `backend/Code.gs`.
3. First time only: run `setup()` once and authorise. If you have old records without a year, set `LEGACY_YEAR` first.
4. Deploy > Manage deployments > Edit > **New version** > Deploy (first time: New deployment > Web app > Execute as **Me**, access **Anyone**). The address goes in `js/config.js` (`API_URL`).
5. Upload the whole folder to an HTTPS host (Netlify, GitHub Pages, Vercel). Delete the old files there first.
6. Open the site online once, close it, and open it again. On phones with the old app installed, remove it and install again to get the new icon and splash screen.

If the USERS sheet has no row with the **Main Admin** role, the next person to register becomes Main Admin, even when other user rows are already present.

If the app says Apps Script does not recognize an action, deploy the current `backend/Code.gs` as a **New version** and confirm `API_URL` points to that web app deployment.

**When you change any website file later, raise the version `V` in `sw.js`** or installed phones may keep the old copy.

## Install
* **Android phones/tablets (Chrome):** open the HTTPS site > Install app, or use the browser menu.
* **iPhone / iPad (Safari):** Share > Add to Home Screen.
* **Windows, macOS and Linux computers:** use Install in Chrome/Edge, or the browser's install option when available.
* **Tablets and other supported browsers:** use the browser's Install or Add to Home Screen option. Installation requires a secure HTTPS site (localhost is supported for development).
The app opens on the splash screen. A phone may show a plain launch image for a moment first.

## Features
* Landing page with separate Staff Login, Student Portal and registration entry points; students check results using Student ID + year.
* Seven programs, automatic grading, reference exams, pass mark 50 in every program.
* Certificates (10 designs) and statements of result with three academic-year signatories.
* Main Admin grade entry covers all seven programs in one form; scores below 50 reveal the reference-exam field.
* Best performance awards: 1st only, 1st–2nd or 1st–3rd.
* Reports: findings, grade distribution, program analysis, top students, students needing attention, year-by-year comparison; print or PDF.
* Exports: performance PDF and picture, CSV, all statements, all certificates.
* Control panel: open/close grading, tutor grade approval (off by default), responsibilities, password reset, recycle bin (30 days).

## Roles
* **Main Admin** – everything. The first person to register when the USERS sheet has no Main Admin.
* **Admin** – enters and deletes grades when given *Enter Grades* and the portal is open.
* **Tutor** – enters grades when given *Enter Grades*; cannot delete.

## Good to know
* Anyone who knows a Student ID and year can view that result. This is how the student check works.
* A new Google Sheet tab is created for the recycle bin and for grades awaiting approval.
