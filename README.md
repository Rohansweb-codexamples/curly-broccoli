# Rohans Web App Store

Public app catalogue, admin dashboard and Google Apps Script storage backend.

## Files
- index.html: public store
- admin.html: private admin dashboard
- config.js: shared Apps Script endpoint setting
- Code.gs: Apps Script backend

## Connect Google Apps Script
1. Create a new project at https://script.google.com/.
2. Paste this repository's Code.gs into the Apps Script editor and save.
3. Run setup() once and approve the Google Sheets permissions.
4. Open the execution log and copy the generated ADMIN PASSWORD. Keep it private.
5. Deploy > New deployment > Web app. Choose Execute as: Me and Who has access: Anyone. Deploy and copy the URL ending in /exec.
6. Edit config.js in GitHub and set window.ROHANS_STORE_API to the /exec URL. Commit.
7. Open admin.html on your GitHub Pages site and sign in with the generated password.

The setup function creates a Google Sheet to store app records and seeds it with the existing Rohans Web projects (Games Hub, Christmas World, NatureRace, Three Seeds Resources, Sprout and Galaxy Explorer) on first setup. Only Published apps appear on the public index page. Admin listing, editing and deletion require the generated password. Run resetAdminPassword() if you need a new password.

## GitHub Pages
Enable Pages in repository Settings, deploying from main / root.
