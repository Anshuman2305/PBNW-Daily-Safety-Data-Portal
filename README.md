# PBNW Daily Safety Data Portal

Daily safety data portal for **PBNW** (ISO, NML HQ) with a **Google Sheets** backend (via Google Apps Script), A4 PDF export, archive, and monthly statistics dashboard.

## Files
- [`index.html`](index.html) — Main portal app (GitHub Pages entry point)
- [`config.js`](config.js) — Google Apps Script Web App URL & optional token
- [`google-apps-script/Code.gs`](google-apps-script/Code.gs) — Google Sheets API script (`Daily_Reports` & `Safety_Data_Register`)
- [`.github/workflows/deploy-pages.yml`](.github/workflows/deploy-pages.yml) — GitHub Pages deployment workflow

## Setup

### 1. Google Sheet Backend
1. Create a Google Sheet and open **Extensions → Apps Script**.
2. Paste [`google-apps-script/Code.gs`](google-apps-script/Code.gs) and save.
3. Click **Deploy → New deployment → Web app**:
   - **Execute as:** `Me`
   - **Who has access:** `Anyone`
4. Copy the `/exec` Web App URL. *(If updating `Code.gs` later, deploy a **New version** under **Manage deployments**.)*

### 2. Connect Frontend
Paste your `/exec` URL into [`config.js`](config.js):
```js
window.PBNW_CONFIG = {
  PROJECT_NAME: 'PBNW',
  APPS_SCRIPT_URL: 'https://script.google.com/macros/s/YOUR_DEPLOYMENT_ID/exec',
  API_TOKEN: ''
};
```

### 3. Deploy to GitHub Pages
1. Push this repo to the `main` branch on GitHub.
2. In **Settings → Pages**, set **Source** to **GitHub Actions** (or **Deploy from a branch** → `main` / `/ (root)`).
