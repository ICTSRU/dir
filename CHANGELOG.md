# Changelog — Companies Contact Directory
## v3.2 — 2026-12-22
- Help video: metadata preload, error fallback with open-in-new-tab link

## v3.1 — 2026-12-22
- Help menu in header with how-to video (assets/help/v1.0)

## v3.0 — 2026-12-22
- Import from file inside add-contact dialog (Admin)

## v2.9 — 2026-12-22
- Hide city/status filters and card/QR/import toolbar buttons

## v2.8 — 2026-12-22
- Key person star, key-persons tile, clickable dashboard tiles

## v2.7 — 2026-12-22
- Search: field selector (company default, name, mobile, other)

## v2.6 — 2026-12-22
- fix: QR decoding for light-on-dark / gradient codes via adaptive threshold (verified on real WiSys card)

## v2.5 — 2026-12-22
- fix: more robust QR image decoding (native BarcodeDetector, multi-scale, tiles, threshold)

## v2.4 — 2026-12-22
- feat: read contact data from QR codes (vCard/MECARD/url/mailto/tel), camera or image upload

## v2.3 — 2026-12-22
- feat: automatic sign-in from landing page (redirect after 1.2s; ?noauto=1 to stay)

## v2.2 — 2026-12-21
- fix: users and import modals were nested inside the hidden add-contact modal, so they never displayed

## v2.1 — 2026-12-21
- feat: users & roles (Admin/Editor/Viewer) with Users tab, access list seeded from ITOC team directory, user management UI; run as owner so listed users need no sheet access

## v2.0 — 2026-12-21
- feat: merge contacts sharing the same email domain (or company name) into one card

## v1.9 — 2026-12-21
- feat: scan business card photo (client-side OCR ara+eng), review before save

## v1.8 — 2026-12-21
- feat: add-contact button on each company card (prefilled company data)

## v1.7 — 2026-12-21
- Fix: auto-widen sheet to the new ImportBatch column (import/load failure); show load errors on the page

## v1.6 — 2026-12-21
- Add bulk import with preview, automatic backup tab and per-batch undo (admins only)

## v1.5 — 2026-12-21
- Link footer ITOC logo to the ITOC forms hub (landing page and platform)

## v1.4 — 2026-12-21
- Add branded ITOC landing page linking to the web app; fix README table

## v1.3 — 2026-12-21
- Add files via upload

## v1.2 — 2026-12-21
- Typography: Cairo (Google Fonts) for the whole UI; Cairo Bold (700) for titles, card headers, table headers, numbers and contact names. Fallback: Segoe UI / Tahoma.

## v1.1 — 2026-12-21
- Added official logos: SRU (right) and ICTD (left) in the white brand bar at 40px; ITOC at bottom-left of the footer. Logos are embedded (base64) so the Apps Script page needs no external files; PNG copies in assets/logos/.
- Footer now uses the animated network pattern. Version bumped in page badge, Code.gs, README, package name.

## v1.0 — 2026-12-21
- First release: company/contact directory (cards + table), search across all fields, filters (category/city/status), add/edit, admin-only delete, CSV export, print.
- Backend: Google Sheet (tabs Companies, AccessLog, Lists); sign-in restricted to @sr.edu.sa, every sign-in logged (email, date, time).
