# the tamiko house

Invite-only entry experience for tamiko.club: neon tunnel, 3D lounge with the curved screen,
request early access (name + number), early access (game or Tamikian code) or waitlist, members' card + WhatsApp share.

## Files
- `index.html` — the whole site (Three.js from jsDelivr)
- `audio/house.mp3` — "Where Beauty Becomes Discovery"
- `apps-script.gs` — Google Apps Script backend: Google Sheet with two tabs (Early access, Waitlist), card images in Drive

## Turn on the data (one time)
1. Open script.google.com in the priyanshu@tamiko.club account → New project → paste `apps-script.gs` → Save.
2. Run `setup()` once and allow permissions (links the sheet below + makes the Drive folder for card images).
3. Deploy → New deployment → Web app → Execute as: Me → Who has access: Anyone → copy the URL.
4. In `index.html`, set `endpoint: 'PASTE_URL_HERE'` inside `CFG`, commit.
5. Excel: open the sheet → File → Download → Microsoft Excel (.xlsx).

Sheet: https://docs.google.com/spreadsheets/d/1DhYH3RwKf_g19Nc52d6f09-dPDgUQYnrHoI6K2MT1_s/edit

Until step 4 is done, entries are kept only in the visitor's own browser.

## Song sections (seconds) — edit `SONG` in index.html
suspense 0–12.8 · tamiko stanza 60.6–87.6 · first stanza 12.8–60.6
