# Ulink Viewer (Web Application)

A multi-account **Ulinc & Calendly** web workspace that imports an Excel/CSV sheet of client logins (`Name, Email, Code, Calendar`), signs every account into [`https://ulinc.co/login`](https://ulinc.co/login) using isolated server-side session cookie jars, and opens a **2/3 Ulinc + 1/3 Calendly** split workspace directly in your browser.

---

## Key Features

- **Isolated Multi-Account Browser Tabs:** A Node.js reverse proxy (`/u/:accountId/p/...`) keeps an isolated upstream cookie jar (`ulinc-session` + Laravel CSRF `_token`) for every uploaded user, so 20+ accounts stay signed into `ulinc.co` simultaneously in one Chrome tab without overwriting cookies.
- **Google Sign-In & Cloud Roster Sync:** Sign in with Google to persist your account roster, pod filters, split ratio, and outreach snippets across devices.
- **Drag-and-Drop Excel/CSV + Smart Spreadsheet Paste:**
  - Upload `.xlsx`, `.xls`, `.csv`, or `.tsv` spreadsheets.
  - Or highlight cells directly in **Google Sheets / Excel** and press `Cmd/Ctrl + V` (with or without headers).
- **Anti-429 Login Pacing & Auto-Recovery:** Sequential `3.2s` pacing between fresh Ulinc sign-ins, instant fast-pass for cached sessions, and automatic cooldown countdown + retry if `ulinc.co` returns `429 | Too Many Requests`.
- **2/3 Ulinc + 1/3 Calendly Split Workspace:**
  - Resizable `66.67% / 33.33%` split divider (double-click divider or click **`2:1`** to snap back) + collapsible Calendly drawer (`Cmd/Ctrl + B`).
  - **Prospect Quick-Fill Bar:** Paste `Name <email>` or type a prospect's details above Calendly to pre-populate the booking form (`?name=...&email=...`) or 1-click **Copy Link** (`Cmd/Ctrl + Shift + C`).
- **Native Text Blaze & Per-Tab `/cal` Slash Snippets:**
  - Because Ulink Viewer runs in Chrome, both **Text Blaze Chrome Extension** and **Text Blaze Desktop** work natively inside every Ulinc tab.
  - Built-in `/cal`, `/fu`, `/intro` slash shortcuts dynamically expand each tab's `{calendly}` link and `{prospect_first_name}`.

---

## Local Development

```bash
npm install
npm run build
npm start
```

Open `http://localhost:8080` in Chrome.