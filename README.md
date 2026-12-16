# Ulink Viewer

A desktop multi-account workspace built with **Electron** that imports an Excel/CSV roster of Ulinc users (`Name, Email, Code, Calendar`), opens each account in its own **isolated browser session** (`<webview>` cookie partition), automatically signs everyone into [`https://ulinc.co/login`](https://ulinc.co/login), and locks into a **2/3 Ulinc + 1/3 Calendly** side-by-side workspace.

---

## Key Features

- **100% Isolated Multi-Account Sessions:** Every account tab runs in a dedicated Chromium storage partition (`persist:ulinc-<hash>`), so 20+ users stay simultaneously signed into `ulinc.co` without overwriting each other's cookies.
- **Persistent Roster Grid + Smart Import:**
  - **Drag & drop** `.xlsx`, `.xls`, `.csv`, or `.tsv` spreadsheets.
  - **Copy & paste directly from Excel or Google Sheets (`Cmd/Ctrl + V`)** — works with or without a header row and auto-detects `Name, Email, Code, Calendar` (plus optional `Tag` / `Pod`).
  - **Encrypted Local Persistence:** Accounts and login codes are saved locally via Electron `safeStorage` (macOS Keychain / Windows DPAPI / Linux Secret Service) so you don't have to re-upload your Excel sheet every session.
- **Staggered Loop-Safe Auto-Login:** Automatically fills `email` + `password` while preserving Ulinc's Laravel CSRF `_token`, staggers multi-tab sign-ins (`650ms` apart) to avoid IP rate-limiting, and halts cleanly with an alert banner if an account's password is invalid.
- **2/3 Ulinc + 1/3 Calendly Split Workspace:**
  - Defaults to **66.67% Ulinc** on the left and **33.33% Calendly** auto-opened on the right.
  - Smooth draggable split divider (double-click divider or click **`2:1`** to snap back to exact `2/3 : 1/3`) + collapsible Calendly drawer (`Cmd/Ctrl + B`).
  - **Prospect Quick-Fill Bar:** Enter (or paste `Name <email>`) above Calendly to pre-populate the booking form (`?name=...&email=...`) or 1-click **Copy Link** (`Cmd/Ctrl + Shift + C`).
- **Text Blaze & Per-Tab Slash Snippets (`/cal`):**
  - **Text Blaze Desktop** (macOS/Windows) works inside all Ulinc tabs automatically, and the **Snippets** modal can also auto-detect and load the **Text Blaze Chrome Extension** into user partitions.
  - Includes built-in per-tab `/cal`, `/fu`, `/intro` slash shortcuts that dynamically inject *that specific tab's* `{calendly}` link and `{prospect_first_name}`.

---

## Spreadsheet Format

| Name | Email | Code | Calendar | Tag *(optional)* |
| :--- | :--- | :--- | :--- | :--- |
| Sarah Jenkins | `sarah@agency.io` | `YourUlincPassword` | `https://calendly.com/sarah/30min` | `Pod A` |
| Marcus Vance | `marcus@company.com` | `AnotherPassword` | `https://calendly.com/marcus/intro` | `Pod A` |

> Missing `https://` on `calendly.com/...` links is normalized automatically, and column headers such as `Full Name`, `Login`, `Password`, or `Calendly Link` are recognized automatically.

---

## Quick Start (Local Desktop App)

```bash
git clone https://github.com/ImSerdar/Ulink_Viewer.git
cd Ulink_Viewer
npm install
npm start
```

### Build Standalone Desktop Installer (`.dmg` / `.exe` / `.AppImage`)

```bash
npm run dist:mac     # macOS (.dmg & .zip)
npm run dist:win     # Windows (.exe installer & portable)
npm run dist:linux   # Linux (.AppImage & .deb)
```

### Keyboard Shortcuts

| Shortcut | Action |
| :--- | :--- |
| `Cmd/Ctrl + K` | Fuzzy-search & jump to any user tab |
| `Ctrl + Tab` / `Ctrl + Shift + Tab` | Cycle forward / backward through open tabs |
| `Alt + 1..9` | Jump directly to tab 1–9 |
| `Cmd/Ctrl + B` | Collapse or expand the 1/3 Calendly panel |
| `Cmd/Ctrl + Shift + C` | Copy the active tab's Calendly booking URL |