# Daily Paper Swipe

A lightweight, Tinder-style mobile Progressive Web App (PWA) paired with a serverless Google Apps Script backend for daily academic literature triage. Pulls new publications across a multi-year lookback window from OpenAlex (plus optional Gmail / Google Scholar alerts), summarizes abstracts via Gemini, lets you swipe left/right on your phone, and saves selected papers straight into Google Sheets.

**Live Web App (PWA):** https://vnqduy.github.io/daily-paper-swipe/  
*(Your Apps Script Web App URL and personal PIN stay strictly in your own browser's `localStorage` and are never sent to GitHub or any third party.)*

---

## Features

- **100% Serverless & Free:** Runs on your own Google Apps Script + Google Sheet; frontend is a static PWA you can open directly on GitHub Pages or self-host anywhere.
- **Sheet-Controlled Journal Queue (`Journal_List` & `Block_List`):** Toggle journals on/off with checkboxes, add a `Keyword_Filter` per high-volume journal (e.g., *Nature*, *Science*, *PNAS*), and add new journal names — the backend resolves OpenAlex Source IDs (`S...`) automatically.
- **Multi-Year Date-Matched Lookback:** Scans publications matching the current queue month/day across the past `N` years (default `5` years) from OpenAlex, plus optional Gmail (`label:Paper`) or Google Scholar Alerts.
- **AI Summaries with Graceful Fallback:** Summarizes abstracts in 1–2 crisp sentences via the Gemini Interactions API (`GEMINI_API_KEY`), automatically falling back to abstract excerpts if no key is set or quota is hit. Cards that have a full OpenAlex abstract also show an expandable **`▸ Xem full abstract`** toggle (shortcut `A` on desktop).
- **Random Shuffle & Source Spreading:** Shuffles articles and avoids clustering the same journal back-to-back, plus a live `🔀 Trộn ngẫu nhiên` button mid-deck.
- **Mid-Session Cloud Save & Resume:** Every swipe auto-saves locally (`localStorage`); tap `💾 Lưu giữa chừng` to save progress to a hidden `Session_Draft` tab (for switching devices) or flush selected papers early to `Daily_Papers`.
- **Safe Queue Locking & Dual Deduplication:**
  - Locks the **Scan** button whenever an unfinished draft exists (local or cloud) so you never accidentally overwrite a half-swiped day.
  - Deduplicates `Daily_Papers` against both `paper_id` (column A) and normalized article title (column B) so the same paper is never appended twice.

---

## Quick Start

### 1. Prepare Google Sheet & Apps Script Backend
1. Create a new Google Sheet (or open an existing one).
2. Open **Extensions → Apps Script**.
3. Replace the starter `Code.gs` with [`apps-script/Code.gs`](apps-script/Code.gs) and save (`Ctrl+S` / `Cmd+S`).
4. In the Apps Script editor, select the function **`setupSheets`** from the toolbar dropdown and click **Run** once (authorize permissions when prompted). This creates the required tabs (`Daily_Papers`, `Journal_List`, `Block_List`, `Queue_State`, and hidden `Session_Draft`) without touching any existing sheets.
5. Add your journals in the `Journal_List` tab (tick `Active = TRUE`, fill `Journal_Name`, and optionally `Keyword_Filter` — `OpenAlex_Source_ID` will auto-fill on your first scan).
6. Go to **Project Settings (⚙) → Script Properties** and add:
   - `APP_PIN` *(required)*: a personal PIN code to protect your Web App endpoint.
   - `GEMINI_API_KEY` *(optional)*: free key from [Google AI Studio](https://aistudio.google.com/apikey).
   - `OPENALEX_API_KEY` *(optional, recommended)*: free key from [OpenAlex](https://openalex.org/settings/api) to avoid shared Apps Script IP rate limits.
   - `TIMEZONE` *(optional, default `Asia/Tokyo`)*: e.g. `Asia/Ho_Chi_Minh`, `America/New_York`, `UTC`.
   - `SPREADSHEET_ID` *(only needed if you created a standalone Apps Script project rather than opening it from your Sheet)*.
7. Click **Deploy → New deployment → Web app**:
   - **Execute as:** `Me`
   - **Who has access:** `Anyone`
   - Copy the **Web app URL** (ending in `/exec`).

### 2. Connect the Mobile PWA
1. Open **https://vnqduy.github.io/daily-paper-swipe/** on your phone (or host the [`pwa/`](pwa/) folder on Netlify Drop / Cloudflare Pages / your own GitHub Pages fork).
2. Tap **⚙ Cài đặt**, paste your **Web App URL (`/exec`)** and **APP_PIN**, then tap **Lưu & Kiểm tra kết nối**.
3. Use your browser menu → **Add to Home screen** to install it as a standalone app.

For a detailed step-by-step guide in Vietnamese, see [`SETUP_GUIDE_VI.md`](SETUP_GUIDE_VI.md).

---

## Repository Structure

```text
daily-paper-swipe/
├── apps-script/
│   └── Code.gs              # Google Apps Script JSON-RPC backend & sheet setup
├── pwa/
│   ├── index.html           # Single-file mobile Tinder-style swipe PWA
│   ├── manifest.json        # PWA manifest
│   └── icon.svg             # App icon
├── .github/workflows/
│   └── pages.yml            # Auto-deploy pwa/ to GitHub Pages
├── SETUP_GUIDE_VI.md        # Detailed Vietnamese setup & update guide
├── LICENSE                  # MIT License
└── README.md
```

---

## Data Attribution & License

- Bibliographic metadata and abstracts are fetched via the [OpenAlex API](https://help.openalex.org/). Please review OpenAlex's terms and individual article licenses when reusing metadata or abstracts.
- Released under the [MIT License](LICENSE).
