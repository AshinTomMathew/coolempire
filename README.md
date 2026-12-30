# Cool Empire — AC Service Center Website

Website, service request form, permanent Excel storage, and built-in admin panel for **Cool Empire** (Authorized Daikin AC Service Centre, Gandhi Nagar, Elamkulam, Kochi).

---

## Features

- **Modern, responsive website** ([`index.html`](index.html)) designed for first-time visitors with clear navigation, 3-step booking flow, services grid, FAQ accordion, live IST open/closed status indicator, and mobile call/book action bar.
- **Free open-source interactive map** powered by **OpenFreeMap + MapLibre GL JS** (no API key required), with automatic fallback to **Leaflet + Esri World Street Map** if WebGL is unavailable. Centered on **ENRWA/82, Chemmath Rd, Gandhi Nagar, Elamkulam, Kochi 682020** (`9.979273, 76.295413`) with Street/Minimal toggle, recenter, and directions links.
- **Custom service request form** ([`form.html`](form.html)) that matches the website design and submits directly to your real **Google Form** in the background (zero Google branding shown to visitors).
- **Permanent Excel storage** ([`responses.xlsx`](responses.xlsx)) managed directly by [`server.js`](server.js) — **no database, no `localStorage`, and no temporary storage**. Every submission is saved permanently to `responses.xlsx` and forwarded once to Google Forms.
- **Built-in Admin Panel** inside [`index.html`](index.html) opened by pressing **`Ctrl+A`** (outside text inputs). Lets you view, search, filter, update status (`New` / `In Progress` / `Completed`), delete rows, and download `responses.xlsx` directly.
- **Live chat** preserved via Tawk.to on both pages.

---

## Requirements

- **Node.js** (already installed; v18+ recommended)
- **Internet connection** (for map tiles, fonts, icons, Google Form sync, and Tawk.to live chat)

If you ever move this folder to another computer, install dependencies once inside the project folder:

```bash
npm install
```

---

## How to Run

### Option 1: Double-Click (Windows — Easiest)

1. Open the `coolnew` folder.
2. Double-click **`start.bat`**.
3. Wait a second — a terminal window will start the server and your browser will automatically open **`http://localhost:3000`**.

> Keep the terminal window open while using the website, form, or admin panel. Close it (or press `Ctrl+C`) to stop the server.

### Option 2: Terminal / Command Prompt

```bash
cd c:\Users\Ashin\Downloads\coolnew
node server.js
```

Then open:

| Page | URL |
| --- | --- |
| Main Website | `http://localhost:3000` |
| Service Request Form | `http://localhost:3000/form.html` |
| Admin Panel | Press **`Ctrl+A`** anywhere on the homepage |

To run on a different port:

```bash
set PORT=4000 && node server.js
```

*(Note: if you change the port, open `http://localhost:4000` directly.)*

---

## Using the Admin Panel

1. Open **`http://localhost:3000`** in your browser.
2. Press **`Ctrl+A`** (`Cmd+A` on macOS) anywhere outside a text box.
3. From the Admin Panel you can:
   - View live totals (Total, New, In Progress, Completed, Google Form Synced)
   - Search by ID, name, phone, email, subject, or message
   - Filter by status (`New`, `In Progress`, `Completed`)
   - Change any request's **Status** (saved straight into `responses.xlsx`)
   - Delete a request from `responses.xlsx`
   - Click **Refresh** to reload the latest rows from disk
   - Click **Download Excel** to download a copy of `responses.xlsx`
4. Press **`Esc`** or click **Close** to return to the website.

> **Offline mode:** If you open `index.html` directly without running `start.bat`, the Admin Panel displays an **Open `responses.xlsx`** button so you can still inspect the Excel file in read-only mode.

---

## How Form Submissions & Excel Work

When a visitor submits [`form.html`](form.html):

1. Inputs are validated in the browser and again in [`server.js`](server.js).
2. `server.js` forwards the submission to the live **Google Form** (`formResponse` endpoint) using its exact entry IDs:
   - `entry.2005620554` → Name
   - `entry.1166974658` → Phone Number
   - `entry.254392567` → Email
   - `entry.839337160` → Subject / Service Needed
   - `entry.1877787984` → Message
3. `server.js` permanently appends a styled row to **`responses.xlsx`** (sheet: `Service Requests`) with columns:
   - `ID` (auto-numbered, e.g. `CE-0001`)
   - `Submitted At (IST)`
   - `Name`
   - `Phone`
   - `Email`
   - `Subject`
   - `Message`
   - `Status` (`New` / `In Progress` / `Completed`)
   - `Google Form Sync` (`Synced` / `Failed`)

If `form.html` is ever hosted statically without `server.js` (e.g. Netlify), it automatically falls back to submitting directly to Google Forms.

---

## Project Structure

```text
coolnew/
├── index.html                # Main website, interactive map, and Ctrl+A Admin Panel
├── form.html                 # Custom service request form (Google Form + Excel backend)
├── server.js                 # Node.js server (static files, Excel API, Google Form forwarder)
├── responses.xlsx            # Permanent Excel file storing all form responses
├── start.bat                 # Windows one-click launcher
├── hero-service.jpg          # Hero section AC service photograph
├── ac-repairing-service.jpg  # About section technician photograph
├── package.json              # Project metadata & exceljs dependency
├── package-lock.json
└── README.md                 # This guide
```

Direct HTTP access to `server.js`, `package.json`, `package-lock.json`, `start.bat`, and `responses.xlsx` is blocked (`403 Forbidden`) by `server.js`.

---

## Troubleshooting

- **"responses.xlsx is currently open in Microsoft Excel"**  
  Close `responses.xlsx` in Microsoft Excel before submitting a new form or changing a status in the Admin Panel, then try again. Microsoft Excel locks open files on Windows.

- **Admin Panel shows "Offline — Open File Mode"**  
  Start the server using `start.bat` or `node server.js`, then click **Refresh** (or open `http://localhost:3000`).

- **Port 3000 is already in use**  
  Close any previously opened `start.bat` / Node.js terminal window and run it again.

- **Map tiles don't load**  
  Check your internet connection. If WebGL is disabled in your browser, the map automatically falls back to Leaflet + Esri World Street Map.

- **Google Form Sync shows `Failed`**  
  The submission is **still saved permanently in `responses.xlsx`** so no inquiry is lost. Check your internet connection or verify that the Google Form is still accepting responses.

---

## Note for Public Deployment

This setup is built for running locally with `server.js` and `responses.xlsx`. Before deploying publicly on the internet, add server-side authentication (username/password) to the `/api/submissions*` endpoints so customer submissions cannot be accessed without logging in.

