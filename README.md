# LocationGrasper — Single-File Visitor Analytics & Click Tracking

A self-contained, framework-free visitor analytics and click-tracking website in a **single `index.html` file** (for **GitHub Pages**), backed by **Google Sheets** via **Google Apps Script**.

## Project Files

- `index.html` — Complete landing page, privacy/consent disclosure banner, live session telemetry, and built-in Analytics Dashboard (all HTML, CSS, and vanilla JS in one file).
- `gas/Code.gs` — Google Apps Script backend (`setupSheets`, `doGet`, `doPost`) that auto-creates `Visitors`, `Visits`, and `Clicks` sheets with headers. (Paste this into Google Apps Script; GitHub Pages only serves `index.html`.)

---

## 1. Google Sheets & Apps Script Setup

1. Create a new Google Sheet at [sheets.new](https://sheets.new).
2. Open **Extensions → Apps Script**.
3. Replace the default `Code.gs` contents with [`gas/Code.gs`](gas/Code.gs) and save.
4. *(Optional)* Select `setupSheets` and click **Run** to pre-create the `Visitors`, `Visits`, and `Clicks` tabs (it also runs automatically on the first request).
5. Click **Deploy → New deployment**:
   - **Select type:** Web app
   - **Execute as:** Me
   - **Who has access:** Anyone
6. Copy the **Web app URL** (`https://script.google.com/macros/s/.../exec`).

---

## 2. Host on GitHub Pages

1. Push `index.html` (and `README.md` / `gas/Code.gs` if desired) to your GitHub repository.
2. Go to **Settings → Pages** in your GitHub repo, select your branch (e.g. `main`) and `/ (root)` folder, and save.
3. Open your GitHub Pages URL, switch to **Analytics Dashboard → Google Sheets & IP Endpoint Configuration**, paste your `/exec` URL, and click **Save & Sync** (or hardcode it in `DEFAULT_CONFIG.gasWebAppUrl` inside `index.html`).

> **Note on IP & Geo:** GitHub Pages only serves static files, so it cannot run server-side code. By default, `index.html` queries `https://ipwho.is/` over HTTPS for IP, approximate city/state/country, and ISP. If you later deploy an external server-side IP endpoint (e.g. on Cloudflare Workers or Vercel), you can paste its URL in the dashboard config.
