# Cool Empire — AC Service Center Website

Website, custom service request form (backed by Google Forms), permanent spreadsheet storage, and built-in **`Ctrl+A` Admin Panel** for **Cool Empire** (Authorized Daikin AC Service Centre, Gandhi Nagar, Elamkulam, Kochi).

Supports **both** automatic **Vercel Serverless deployment** (no CMD or double-clicking needed!) and local Windows execution via `start.bat` + `responses.xlsx`.

---

## Features

- **Modern, responsive website** ([`index.html`](index.html)) with clear first-time visitor flow, 3-step booking guide, services grid, FAQ accordion, live IST open/closed status, crisp 2D vector logo ([`logo-mark.svg`](logo-mark.svg)), and mobile call/book bar.
- **Free open-source interactive map** powered by **OpenFreeMap + MapLibre GL JS** (no API key required) with automatic fallback to **Leaflet + Esri World Street Map**. Centered on **ENRWA/82, Chemmath Rd, Gandhi Nagar, Elamkulam, Kochi 682020** (`9.979273, 76.295413`).
- **Custom service request form** ([`form.html`](form.html)) styled as a bespoke Cool Empire form that submits directly to your real **Google Form** in the background.
- **Automatic Vercel Serverless API** ([`api/`](api/)):
  - `GET /api/health` — checks backend status & mode
  - `GET /api/submissions` — lists submissions for the `Ctrl+A` Admin Panel
  - `POST /api/submissions` — forwards submissions to your real Google Form (and permanently logs to Google Sheets when connected)
  - `PATCH /api/submissions/[id]` — updates request status (`New` / `In Progress` / `Completed`)
  - `DELETE /api/submissions/[id]` — deletes a submission
  - `GET /api/submissions/excel` — generates & downloads a styled **`responses.xlsx`** Excel file in memory
- **Built-in Admin Panel** inside [`index.html`](index.html) opened with **`Ctrl+A`** (outside text inputs).
- **Compact Tawk.to live chat** — closed and minimized by default; opens only when clicked.

---

## Option 1: Deploy to Vercel (Automatic — No CMD or Double-Clicking!)

Vercel runs the static site and all `/api/*` Serverless Functions automatically whenever someone visits your URL.

### Step 1: Deploy the project to Vercel
1. Push this folder to a **GitHub** repository (or install Vercel CLI with `npm i -g vercel`).
   - `.vercelignore` automatically excludes `start.bat`, `server.js`, and your private local `responses.xlsx`.
2. Go to [vercel.com](https://vercel.com) → **Add New → Project** → import your repo.
3. Keep settings simple:
   - **Framework Preset:** `Other`
   - **Build Command:** *(leave empty)*
   - **Output Directory:** `.`
4. Click **Deploy**.

Your website, custom form (submitting straight to your live **Google Form**), map, logo, and chat work automatically on Vercel immediately!

### Step 2: Connect Permanent Google Sheets Storage for the Live `Ctrl+A` Admin Panel *(1 minute, $0 forever)*
Because Vercel's filesystem is read-only and temporary, a local `responses.xlsx` file **cannot** persist on Vercel. Linking a free **Google Sheet** gives you permanent storage with **no database** and live **`.xlsx` download** inside the `Ctrl+A` Admin Panel:

1. Open your Google Form → **Responses** → **Link to Sheets** (create or select a sheet).
2. Inside that Google Sheet, click **Extensions → Apps Script**.
3. Copy the entire contents of [`google-apps-script.js`](google-apps-script.js) and paste it into `Code.gs` (replacing existing code).
4. Click **Deploy → New deployment → Web app**:
   - **Execute as:** `Me`
   - **Who has access:** `Anyone`
5. Click **Deploy**, authorize once, and copy the Web App URL (ends in `/exec`).
6. In **Vercel → Project Settings → Environment Variables**, add:
   - **Name:** `GOOGLE_SHEET_WEBHOOK_URL`
   - **Value:** *(paste the `/exec` URL)*
   - *(Optional)* Set `SHARED_SECRET` inside `google-apps-script.js` and add a matching `GOOGLE_SHEET_SECRET` env var in Vercel.
7. Click **Redeploy** on Vercel.

Now pressing **`Ctrl+A`** on your live Vercel site shows live rows, status edits, deletes, and one-click **`responses.xlsx`** Excel downloads!

---

## Option 2: Run Locally on Windows (With Local `responses.xlsx`)

If you want to run locally on your PC using the on-disk [`responses.xlsx`](responses.xlsx) file:

1. Double-click **`start.bat`** (or run `npm run local` / `node server.js`).
2. Your browser automatically opens **`http://localhost:3000`** once the server is ready.
3. Submissions save immediately and permanently to `responses.xlsx` and sync to your Google Form in the background.

| Page | Local URL |
| --- | --- |
| Main Website | `http://localhost:3000` |
| Service Request Form | `http://localhost:3000/form.html` |
| Admin Panel | Press **`Ctrl+A`** on the homepage |

> Close `responses.xlsx` in Microsoft Excel before submitting new forms locally so Windows doesn't lock the file.

---

## Project Structure

```text
coolnew/
├── index.html                 # Main website, interactive map, Ctrl+A Admin Panel
├── form.html                  # Bespoke service request form (Google Form backend)
├── api/                       # Vercel Serverless Functions (runs automatically on Vercel)
│   ├── _lib/
│   │   ├── excel.js           # In-memory styled responses.xlsx generator (exceljs)
│   │   └── google.js          # Google Form forwarder + Google Sheet Apps Script client
│   ├── health.js              # GET /api/health
│   └── submissions/
│       ├── index.js           # GET & POST /api/submissions
│       ├── [id].js            # PATCH & DELETE /api/submissions/[id]
│       └── excel.js           # GET /api/submissions/excel
├── vercel.json                # Vercel configuration
├── .vercelignore              # Excludes local-only files & responses.xlsx from Vercel
├── google-apps-script.js      # Free Google Sheets backend script (paste into Apps Script)
├── logo.svg                   # Full stacked 2D vector logo
├── logo-mark.svg              # Compact CE monogram + crown (header & favicon)
├── logo-mark-light.svg        # Light variant for dark backgrounds (footer & admin)
├── hero-service.jpg           # Hero AC service photograph
├── ac-repairing-service.jpg   # About section technician photograph
├── package.json               # Dependencies (exceljs) & start/test scripts
├── server.js                  # Optional local Node.js server (uses responses.xlsx on disk)
├── start.bat                  # Optional Windows local launcher
├── responses.xlsx             # Local-only Excel file (ignored by Vercel)
└── README.md                  # This guide
```

---

## Security Note

For public production sites where customer phone numbers and emails are visible in the `Ctrl+A` Admin Panel, consider adding an `ADMIN_PASSWORD` check in `api/submissions/index.js`, `api/submissions/[id].js`, and `api/submissions/excel.js` (and a password prompt inside the Admin Panel) before sharing the live URL publicly.
