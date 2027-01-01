# Archive Tracker Viewer

A static, zero-build, privacy-first web viewer for multi-tab Google Sheets archive trackers.

- **No spreadsheet URL, ID, or data is stored in this repository.**
- Search engines are blocked via `robots.txt` and `noindex, nofollow, noarchive, nosnippet` meta tags.
- On load, the viewer shows a **Protected Tracker** gate asking for the **Google Sheet URL or Spreadsheet ID** as the key.

## Features

- **Dynamic multi-tab parsing** — discovers tabs, headers, section banners (such as `LOST MEDIA` / `WANTED MEDIA`), multi-tag content types, notice banners, and invite tabs automatically.
- **Rich-text Devkit content status** — reads inline Excel text colors inside `Content` cells and renders color-coded **Archived / Incomplete / Missing / Not Relevant** checklists.
- **Smart auto-extraction** — infers platform/console, year, file extension (`.rar`, `.zip`, etc.), and game/title tags from archive names and descriptions.
- **Streamlined interface** — Overview (with archive statistics & Top Content Types), full-width scrollable Full Database (no pagination, compact toolbar with collapsible `Filters` drawer, `Content Type` & sort dropdowns, table/cards, CSV/JSON export), Info, and a collapsible `Content Types` sidebar menu.

## Deploy on GitHub Pages

1. Push all files in this folder (`index.html`, `styles.css`, `parser.js`, `app.js`, `robots.txt`, `.nojekyll`) to a new GitHub repository.
2. Go to **Settings → Pages** → **Deploy from a branch** → select your branch and **`/ (root)`** → **Save**.
3. Open `https://<username>.github.io/<repo>/` and unlock with your Google Sheet URL or ID (or bookmark `#key=<sheet-id>`).
